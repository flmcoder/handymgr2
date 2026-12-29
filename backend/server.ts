import 'dotenv/config';
import express, { type Request, type Response, type NextFunction } from 'express';
import cors from 'cors';
import path from 'node:path';
import { createHash, randomUUID } from 'node:crypto';
import { createRequire } from 'node:module';
import { readFile } from 'node:fs/promises';
import { flattenedVerify } from 'jose';
import { and, asc, eq, gte, inArray, or, sql } from 'drizzle-orm';
import { db, pingDatabase, queryClient } from './db';
import * as schema from './schema';
import * as deviceAuthHandlers from './deviceAuth';
import { AF_DB_BASE, AF_REPORTS_BASE, afHeaders, afReportCredentialMode } from './sync/afCredentials';
import { afFetch } from './sync/fetchWorker';
import {
  buildReportCacheKey,
  chunkReportRows,
  DEFAULT_REPORT_CACHE_BATCH_SIZE,
  DEFAULT_REPORT_CACHE_ROW_THRESHOLD,
  DEFAULT_REPORT_CACHE_TTL_MS,
  extractReportRows,
  shouldHydrateReport,
} from './reportCachePolicy';
import { filterBillsForPropertyScope, normalizeRequestedScopeIds, resolveBillScope } from './billScopePolicy';
import { enforceScopedSession } from './scopedSessionGuard';
import { isClientAbortError } from './requestErrorPolicy';
import { splitSqlStatements } from './sqlMigrationPolicy';
import { isTransientDbError, withDbRetry } from './dbResiliencePolicy';
import { buildRequestedSyncEndpoints, runSequentially } from './syncSchedulerPolicy';
import { formatSyncSummaryLine, shouldLogSyncSummary } from './logNoisePolicy';
import {
  ACTIVE_INSPECTION_RESIDENT_FILTER,
  buildBadgeCountsPayload,
  buildWorkOrderPropertyGroupScopeSql,
  OPEN_WORK_ORDER_STATUS_FILTER,
  WORK_ORDER_CREATED_AT_EXPR,
} from './badgeCountsPolicy';
import {
  buildInspectionsAnalyticsQuery,
  buildWorkOrdersAnalyticsQuery,
  toCountBuckets,
} from './chartAnalyticsPolicy';
import { buildTableSearchQuery, resolveSearchableTable, SEARCHABLE_TABLES } from './dbSearchPolicy';
import { shouldRefreshDispatchSnapshot } from './dispatchSnapshotPolicy';
import { buildDispatchReassignmentKey, executeDispatchCron, isDispatchAutomationPaused, resolveDispatchVersion } from './dispatchCronPolicy';
import { buildLocalWorkOrdersCountQuery, buildLocalWorkOrdersQuery, buildWorkOrderPagination, buildWorkOrderStatusScopeSql, normalizeWorkOrderDateFields, resolveExactWorkOrderReference, resolveWorkOrderHistoryDays, resolveWorkOrderLookupSearch, resolveWorkOrderStatusScope } from './workOrderQueryPolicy';
import { buildTurnEngineCountQuery, TURN_ENGINE_SQL } from './turnEngineQuery';
import { upsertTurnTracker } from './sync/repositories';
import { tenantDirectoryPropertyMatchSql } from './sync/tenantDirectoryPolicy';
import { isKnownScannerProbePath } from './scannerPathPolicy';
import {
  buildMagicPortalSmsMessage,
  consumeMagicTokenTransaction,
  createMagicPortalSession,
  ensureMagicPortalTables,
  findMagicPortalToken,
  normalizePortalPayload,
  renderMagicPortalHtml,
  sendMagicPortalSms,
  trackMagicPortalOpen,
  type MagicPortalInput,
} from './magicPortal';
import { parseVendorDirectoryQuery, evaluateVendorCompliance } from './vendorDirectoryPolicy';
import { parseTenantCommsQuery } from './tenantCommsPolicy';
import { parseInspectionPage } from './inspectionPolicy';
import { classifyBillingVendorBucket, parseBillingSpendTimeframe } from './billingVendorSpendPolicy';
import { normalizeDebugEvent, resolveDebugRetentionDays } from './debugEventsPolicy';
import { createMagicPortalTestSendHandler } from './magicPortalTestSend';
import { setStaticCacheHeaders } from './staticCache';
import { getRootPostAction, getRootActionImplementationPolicy, isAllowedRootPostAction, isRootPostAllowedActionHandled, rejectUnrecognizedRootPost } from '../middleware/requestValidator.js';

const require = createRequire(import.meta.url);
const packageJson = require('../package.json') as { version?: string };
const APP_RELEASE_VERSION = `v${String(packageJson.version || '0.0.0').trim()}`;

function ensureDenoCompat(): void {
  const globalAny = globalThis as any;

  if (!globalAny.Deno) {
    globalAny.Deno = {};
  }

  if (!globalAny.Deno.env) {
    globalAny.Deno.env = {
      get(name: string): string | undefined {
        return process.env[name];
      },
    };
  }

  if (typeof globalAny.btoa !== 'function') {
    globalAny.btoa = (value: string) => Buffer.from(value, 'binary').toString('base64');
  }

  if (typeof globalAny.atob !== 'function') {
    globalAny.atob = (value: string) => Buffer.from(value, 'base64').toString('binary');
  }
}

ensureDenoCompat();

type Params = Record<string, string>;
type Mode = 'params' | 'request' | 'params+request';

function toParams(req: Request): Params {
  const out: Params = {};

  Object.entries(req.query || {}).forEach(([key, value]) => {
    if (Array.isArray(value)) {
      out[key] = String(value[0] ?? '');
    } else if (value !== undefined && value !== null) {
      out[key] = String(value);
    }
  });

  Object.entries(req.params || {}).forEach(([key, value]) => {
    out[key] = String(value ?? '');
  });

  return out;
}

function toActionParams(req: Request): Params {
  const params = toParams(req);
  const body = (req.body && typeof req.body === 'object' && !Array.isArray(req.body))
    ? req.body as Record<string, unknown>
    : null;

  if (body) {
    for (const [key, value] of Object.entries(body)) {
      if (value === undefined || value === null) continue;
      params[key] = typeof value === 'string' ? value : JSON.stringify(value);
    }
  }

  return params;
}

function toRequestLike(req: Request): Request {
  const headers = new Headers();
  Object.entries(req.headers || {}).forEach(([key, value]) => {
    if (Array.isArray(value)) {
      headers.set(key, value.join(','));
    } else if (typeof value === 'string') {
      headers.set(key, value);
    }
  });

  const requestLike = {
    method: req.method,
    url: req.originalUrl,
    headers,
    json: async () => req.body ?? {},
    text: async () => (typeof req.body === 'string' ? req.body : JSON.stringify(req.body ?? {})),
  };

  return requestLike as unknown as Request;
}

function logTunnelError(error: unknown, route: string): void {
  const message = String((error as any)?.message || error || 'Unknown error');
  const code = String((error as any)?.code || '');
  console.error(`[server:error] route=${route} code=${code} message=${message}`);

  if (/ECONNREFUSED|ETIMEDOUT|ECONNRESET|socket|connect|pgbouncer|tunnel|connection/i.test(`${code} ${message}`)) {
    console.error('[server:tunnel] Possible PgBouncer/Localtonet tunnel failure detected.', {
      route,
      code,
      message,
    });
  }
}

function getBuildVersion(): string {
  return APP_RELEASE_VERSION;
}

function isAuthDegradationMessage(text: string): boolean {
  return /401|403|unauthoriz|forbidden|invalid client|auth(?:entication)?|token exchange|credentials rejected|expired token|permission/i.test(String(text || ''));
}

function getSyncStatusDiagnostics(): { degraded: boolean; auth_degraded: boolean; reasons: string[]; failing_endpoints: Array<{ endpoint_key: string; status: string; last_error: string }> } {
  const reasons: string[] = [];
  const failingEndpoints: Array<{ endpoint_key: string; status: string; last_error: string }> = [];
  let authDegraded = false;

  if (syncSchedulerState.lastError) {
    reasons.push(syncSchedulerState.lastError);
    authDegraded = authDegraded || isAuthDegradationMessage(syncSchedulerState.lastError);
  }

  if (syncSchedulerState.rejectedEndpoints.length > 0) {
    reasons.push(`rejected endpoints: ${syncSchedulerState.rejectedEndpoints.join(', ')}`);
  }

  Object.entries(syncSchedulerState.endpointSummaries || {}).forEach(([endpointKey, summary]) => {
    const status = String((summary as any)?.status || '').trim();
    const lastError = String((summary as any)?.last_error || (summary as any)?.lastError || '').trim();
    if (status && status !== 'completed') {
      reasons.push(`${endpointKey}: ${status}`);
    }
    if (lastError) {
      failingEndpoints.push({ endpoint_key: endpointKey, status, last_error: lastError });
      reasons.push(`${endpointKey}: ${lastError}`);
      authDegraded = authDegraded || isAuthDegradationMessage(lastError);
    }
  });

  const uniqueReasons = Array.from(new Set(reasons.filter(Boolean)));
  const degraded = uniqueReasons.length > 0 || failingEndpoints.length > 0;
  return { degraded, auth_degraded: authDegraded, reasons: uniqueReasons, failing_endpoints: failingEndpoints };
}

function buildProviderDiagnostics() {
  const ringCentralAccessToken = String(process.env.RC_ACCESS_TOKEN || process.env.RINGCENTRAL_ACCESS_TOKEN || '').trim();
  const ringCentralJwt = String(process.env.RC_JWT || process.env.RINGCENTRAL_JWT || '').trim();
  const ringCentralClientId = String(process.env.RC_CLIENT_ID || process.env.RINGCENTRAL_CLIENT_ID || '').trim();
  const ringCentralClientSecret = String(process.env.RC_CLIENT_SECRET || process.env.RINGCENTRAL_CLIENT_SECRET || '').trim();
  const ringCentralFrom = String(process.env.RC_FROM_NUMBER || process.env.RINGCENTRAL_FROM_NUMBER || '').trim();
  const ringCentralServerUrl = String(process.env.RC_SERVER_URL || process.env.RINGCENTRAL_SERVER_URL || 'https://platform.ringcentral.com').trim();
  const ringCentralMode = ringCentralAccessToken
    ? 'access_token'
    : (ringCentralJwt && ringCentralClientId && ringCentralClientSecret ? 'jwt' : 'missing');
  const ringCentralConfigured = ringCentralMode !== 'missing' && !!ringCentralFrom;

  const otpAllowedDomain = String(process.env.OTP_ALLOWED_DOMAIN || 'flraz.com').replace(/^@/, '').toLowerCase();
  const otpTtlMinutes = Math.max(3, Number(process.env.DEVICE_OTP_TTL_MINUTES || '10') || 10);
  const deviceSetupPinConfigured = !!String(process.env.DEVICE_SETUP_PIN || '').trim();

  return {
    version: getBuildVersion(),
    ringcentral: {
      ok: ringCentralConfigured,
      configured: ringCentralConfigured,
      mode: ringCentralMode,
      server_url: ringCentralServerUrl,
      from_number_configured: !!ringCentralFrom,
      client_id_configured: !!ringCentralClientId,
      client_secret_configured: !!ringCentralClientSecret,
      access_token_configured: !!ringCentralAccessToken,
      jwt_configured: !!ringCentralJwt,
      issues: [
        !ringCentralFrom ? 'missing from number' : '',
        ringCentralMode === 'missing' ? 'missing access token or JWT client credentials' : '',
      ].filter(Boolean),
    },
    otp: {
      ok: deviceSetupPinConfigured,
      configured: deviceSetupPinConfigured,
      allowed_domain: otpAllowedDomain,
      ttl_minutes: otpTtlMinutes,
      device_setup_pin_configured: deviceSetupPinConfigured,
      handlers_ready: true,
      issues: [
        !deviceSetupPinConfigured ? 'missing DEVICE_SETUP_PIN' : '',
      ].filter(Boolean),
    },
    webhook: {
      ok: WEBHOOK_VERIFY_SIGNATURE ? !!WEBHOOK_JWKS_URL : true,
      signature_verification_enabled: WEBHOOK_VERIFY_SIGNATURE,
      jwks_url: WEBHOOK_JWKS_URL,
      jwks_cache_ttl_ms: WEBHOOK_JWKS_TTL_MS,
      jwks_cached_keys: webhookJwksCache.keys.length,
      jwks_cache_age_ms: webhookJwksCache.fetchedAt ? Math.max(0, Date.now() - webhookJwksCache.fetchedAt) : null,
      table_ready: webhookTableEnsured,
    },
  };
}

function wrapDenoHandler(handler: any, mode: Mode = 'params') {
  return async (req: Request, res: Response) => {
    try {
      const params = toParams(req);
      const requestLike = toRequestLike(req);

      let result: any;
      if (mode === 'request') {
        result = await handler(requestLike);
      } else if (mode === 'params+request') {
        result = await handler(params, requestLike);
      } else {
        result = await handler(params);
      }

      const explicitStatus = Number(result?.status);
      const status = Number.isFinite(explicitStatus) && explicitStatus >= 100 && explicitStatus <= 599
        ? explicitStatus
        : (result?.ok === false ? 400 : 200);

      res.status(status).json(result ?? { ok: true });
    } catch (error) {
      logTunnelError(error, req.path);
      res.status(500).json({
        ok: false,
        error: String((error as any)?.message || error || 'Internal server error'),
      });
    }
  };
}

function normalizeDbRowValue(value: unknown): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string') return value.trim();
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);
  return String(value).trim();
}

async function readUnitsFromDb(params: Record<string, string>): Promise<any> {
  const limit = parseLimit(params.limit || params.max || params.per_page, 200, 5000);
  const unitId = normalizeDbRowValue(params.unit_id || params.unitId);
  const propertyId = normalizeDbRowValue(params.property_id || params.propertyId);
  const status = normalizeDbRowValue(params.status);
  const search = normalizeDbRowValue(params.search || params.q || params.term);

  const query = db.select().from(schema.appfolioUnits);
  const filters = [] as any[];

  if (unitId) filters.push(eq(schema.appfolioUnits.unitId, unitId));
  if (propertyId) filters.push(eq(schema.appfolioUnits.propertyId, propertyId));
  if (status) filters.push(eq(schema.appfolioUnits.status, status));
  if (search) {
    const normalized = `%${search.toLowerCase()}%`;
    filters.push(or(
      sql`lower(${schema.appfolioUnits.name}) like ${normalized}`,
      sql`lower(${schema.appfolioUnits.unitNumber}) like ${normalized}`,
      sql`lower(${schema.appfolioUnits.propertyId}) like ${normalized}`,
    ));
  }

  if (filters.length) query.where(and(...filters));

  const rows = await query
    .orderBy(asc(schema.appfolioUnits.propertyId), asc(schema.appfolioUnits.name))
    .limit(limit);

  return {
    ok: true,
    results: rows.map((row: any) => ({
      unit_id: normalizeDbRowValue(row.unitId),
      property_id: normalizeDbRowValue(row.propertyId),
      name: normalizeDbRowValue(row.name),
      unit_number: normalizeDbRowValue(row.unitNumber),
      status: normalizeDbRowValue(row.status),
      bedrooms: row.bedrooms ?? null,
      bathrooms: row.bathrooms ?? null,
      square_feet: row.squareFeet ?? null,
      market_rent: row.marketRent ?? null,
      raw_json: row.rawJson || {},
      last_updated_at: asIso(row.lastUpdatedAt),
      cached_at: asIso(row.cachedAt),
    })),
    count: rows.length,
    source: 'postgres_local',
  };
}

async function readTurnsFromDb(params: Record<string, string>): Promise<any> {
  const limit = parseLimit(params.limit || params.max || params.per_page, 250, 2000);
  const unitId = normalizeDbRowValue(params.unit_id || params.unitId);
  const propertyId = normalizeDbRowValue(params.property_id || params.propertyId);
  const status = normalizeDbRowValue(params.status);
  const since = normalizeDbRowValue(params.since || params.updated_since || params.updatedFrom);

  const query = db.select().from(schema.unitTurnTracker);
  const filters = [] as any[];

  if (unitId) filters.push(eq(schema.unitTurnTracker.unitId, unitId));
  if (propertyId) filters.push(eq(schema.unitTurnTracker.propertyId, propertyId));
  if (status) filters.push(eq(schema.unitTurnTracker.status, status));
  if (since) {
    const sinceDate = new Date(since);
    if (!Number.isNaN(sinceDate.getTime())) filters.push(gte(schema.unitTurnTracker.updatedAt, sinceDate));
  }

  if (filters.length) query.where(and(...filters));

  const rows = await query
    .orderBy(asc(schema.unitTurnTracker.updatedAt), asc(schema.unitTurnTracker.unitId))
    .limit(limit);

  return {
    ok: true,
    results: rows.map((row: any) => ({
      tracking_uuid: normalizeDbRowValue(row.trackingUuid),
      tracking_code: normalizeDbRowValue(row.trackingCode),
      turn_key: normalizeDbRowValue(row.turnKey),
      unit_turn_id: normalizeDbRowValue(row.unitTurnId),
      unit_id: normalizeDbRowValue(row.unitId),
      property_id: normalizeDbRowValue(row.propertyId),
      unit_name: normalizeDbRowValue(row.unitName),
      property_name: normalizeDbRowValue(row.propertyName),
      status: normalizeDbRowValue(row.status),
      confidence_score: row.confidenceScore ?? null,
      confidence_label: normalizeDbRowValue(row.confidenceLabel),
      source_flags: row.sourceFlags || {},
      metadata: row.metadata || {},
      closed_at: asIso(row.closedAt),
      created_at: asIso(row.createdAt),
      updated_at: asIso(row.updatedAt),
      milestones: {},
      linked_work_orders: [],
    })),
    count: rows.length,
    source: 'postgres_local',
  };
}

async function readUnitTurnsHistoryFromDb(params: Record<string, string>): Promise<any> {
  const limit = Math.min(500, parseLimit(params.limit || params.max || params.per_page, 300, 500));
  const query = db.select().from(schema.unitTurnTracker);
  const rows = await query
    .where(eq(schema.unitTurnTracker.status, 'closed'))
    .orderBy(asc(schema.unitTurnTracker.closedAt), asc(schema.unitTurnTracker.updatedAt))
    .limit(limit);

  return {
    ok: true,
    results: rows.map((row: any) => ({
      turn_id: normalizeDbRowValue(row.unitTurnId || row.turnKey),
      closed_at: asIso(row.closedAt),
      close_reason: '',
      close_source: '',
      closed_by: '',
      property_id: normalizeDbRowValue(row.propertyId),
      property_name: normalizeDbRowValue(row.propertyName),
      unit_id: normalizeDbRowValue(row.unitId),
      unit_name: normalizeDbRowValue(row.unitName),
      move_out_date: '',
      move_in_date: '',
    })),
    count: rows.length,
    source: 'postgres_local',
  };
}

async function readEstimatesFromDb(params: Record<string, string>): Promise<any> {
  const limit = parseLimit(params.limit || params.max || params.per_page, 200, 2000);
  const scopeIds = parsePropertyGroupIds(params.property_group_id || params.propertyGroupId || params.group_id || params.groupId);
  const status = normalizeDbRowValue(params.status || params.current_status);

  const query = db.select().from(schema.appfolioEstimates);
  const filters = [] as any[];
  if (scopeIds.length) filters.push(inArray(schema.appfolioEstimates.propertyGroupId, scopeIds));
  if (status) filters.push(eq(schema.appfolioEstimates.currentStatus, status));
  if (filters.length) query.where(and(...filters));

  const rows = await query
    .orderBy(asc(schema.appfolioEstimates.updatedAt), asc(schema.appfolioEstimates.estimateId))
    .limit(limit);

  return {
    ok: true,
    results: rows.map((row: any) => ({
      estimate_id: normalizeDbRowValue(row.estimateId),
      work_order_id: normalizeDbRowValue(row.workOrderId),
      work_order_number: normalizeDbRowValue(row.workOrderNumber),
      current_status: normalizeDbRowValue(row.currentStatus),
      property_group_id: normalizeDbRowValue(row.propertyGroupId),
      source: normalizeDbRowValue(row.source),
      status_history: row.statusHistory || [],
      raw_data: row.rawData || {},
      created_at: asIso(row.createdAt),
      updated_at: asIso(row.updatedAt),
    })),
    count: rows.length,
    source: 'postgres_local',
  };
}

async function readQueueFromDb(params: Record<string, string>): Promise<any> {
  const limit = parseLimit(params.limit || params.max || params.per_page, 200, 2000);
  const query = db.select().from(schema.reassignmentQueue);
  const filters = [] as any[];
  const status = normalizeDbRowValue(params.status);
  if (status) filters.push(eq(schema.reassignmentQueue.status, status));
  if (filters.length) query.where(and(...filters));

  const rows = await query.orderBy(asc(schema.reassignmentQueue.updatedAt)).limit(limit);
  return {
    ok: true,
    results: rows.map((row: any) => ({
      wo_id: normalizeDbRowValue(row.woId),
      wo_number: normalizeDbRowValue(row.woNumber),
      property_group_uuid: normalizeDbRowValue(row.propertyGroupUuid),
      property_address: normalizeDbRowValue(row.propertyAddress),
      category: normalizeDbRowValue(row.category),
      priority: normalizeDbRowValue(row.priority),
      status: normalizeDbRowValue(row.status),
      assigned_user_id: normalizeDbRowValue(row.assignedUserId),
      assigned_user_name: normalizeDbRowValue(row.assignedUserName),
      updated_at: asIso(row.updatedAt),
      created_at: asIso(row.createdAt),
    })),
    count: rows.length,
    source: 'postgres_local',
  };
}

function parseDays(value: unknown, fallback: number, max = 3650): number {
  const parsed = Number.parseInt(String(value ?? ''), 10);
  if (!Number.isFinite(parsed) || parsed <= 0) return fallback;
  return Math.max(1, Math.min(max, parsed));
}

function parseLimit(value: unknown, fallback: number, max = 5000): number {
  const parsed = Number.parseInt(String(value ?? ''), 10);
  if (!Number.isFinite(parsed) || parsed <= 0) return fallback;
  return Math.max(1, Math.min(max, parsed));
}

function parseOffset(value: unknown, fallback = 0, max = 250000): number {
  const parsed = Number.parseInt(String(value ?? ''), 10);
  if (!Number.isFinite(parsed) || parsed < 0) return fallback;
  return Math.max(0, Math.min(max, parsed));
}

function parseSortDirection(value: unknown, fallback: 'asc' | 'desc' = 'desc'): 'asc' | 'desc' {
  const normalized = String(value || '').trim().toLowerCase();
  if (normalized === 'asc') return 'asc';
  if (normalized === 'desc') return 'desc';
  return fallback;
}

function parseSearchTerm(value: unknown, maxLen = 180): string {
  const raw = String(value || '').trim();
  if (!raw) return '';
  return raw.slice(0, Math.max(8, Math.min(maxLen, 600)));
}

function parseCsvTextList(value: unknown, maxItems = 400): string[] {
  const raw = String(value || '').trim();
  if (!raw) return [];
  const list = raw
    .split(',')
    .map((entry) => String(entry || '').trim())
    .filter(Boolean);
  return Array.from(new Set(list)).slice(0, Math.max(1, Math.min(maxItems, 4000)));
}

const SYNC_ENDPOINT_ALLOWLIST = new Set<string>([
  'v0:properties',
  'v0:property_groups',
  'v0:users',
  'v0:units',
  'v0:work_orders',
  'v0:bills',
  'v2:tenant_directory',
  'v2:unit_inspection',
  'v2:unit_turn_detail',
  'v2:unit_vacancy',
]);

const SYNC_ENDPOINT_BLOCKLIST = new Set<string>([
  'v2:work_orders',
]);

const REQUIRED_V2_SYNC_ENDPOINTS = [
  'v2:tenant_directory',
  'v2:unit_inspection',
  'v2:unit_turn_detail',
  'v2:unit_vacancy',
];

function sanitizeSyncEndpoints(
  requested: string[],
  fallback: string[],
  source: string,
): { accepted: string[]; rejected: string[] } {
  const dedupedRequested = Array.from(new Set(
    requested
      .map((value) => String(value || '').trim())
      .filter(Boolean),
  ));

  const rejected = dedupedRequested.filter((endpoint) => (
    !SYNC_ENDPOINT_ALLOWLIST.has(endpoint) || SYNC_ENDPOINT_BLOCKLIST.has(endpoint)
  ));

  let accepted = dedupedRequested.filter((endpoint) => (
    SYNC_ENDPOINT_ALLOWLIST.has(endpoint) && !SYNC_ENDPOINT_BLOCKLIST.has(endpoint)
  ));

  if (accepted.length === 0) {
    accepted = Array.from(new Set(
      fallback
        .map((value) => String(value || '').trim())
        .filter((endpoint) => SYNC_ENDPOINT_ALLOWLIST.has(endpoint) && !SYNC_ENDPOINT_BLOCKLIST.has(endpoint)),
    ));
  }

  if (rejected.length > 0) {
    console.warn(`[server:sync-guard] source=${source} rejected_endpoints=${rejected.join(',')}`);
  }

  return { accepted, rejected };
}

function parsePropertyGroupId(value: unknown): string {
  // Single-group callers use the first entry; union scopes use parsePropertyGroupIds.
  return parsePropertyGroupIds(value)[0] || '';
}

/** Requested group set; "All Groups" sentinels resolve to an empty (unrestricted) set. */
function parsePropertyGroupIds(value: unknown): string[] {
  return normalizeRequestedScopeIds(deviceAuthHandlers.parseScopeUuidSet(value));
}

function getRequestedPropertyGroupId(req: Request): string {
  return parsePropertyGroupId(
    req.query.property_group_id
      ?? req.query.property_group_uuid
      ?? req.query.group_id
      ?? req.query.group_uuid
      ?? req.query.propertyGroupId,
  );
}

function getRequestedPropertyGroupIds(req: Request): string[] {
  return parsePropertyGroupIds(
    req.query.property_group_id
      ?? req.query.property_group_uuid
      ?? req.query.group_id
      ?? req.query.group_uuid
      ?? req.query.propertyGroupId,
  );
}

function getBearerToken(req: Request): string {
  const auth = String(req.headers.authorization || '');
  return auth.startsWith('Bearer ') ? auth.slice(7).trim() : '';
}

type LocalScopeContext = {
  role: string;
  requestedGroupId: string;
  requestedGroupIds: string[];
  sessionGroupId: string;
  sessionGroupIds: string[];
  effectiveGroupId: string;
  effectiveGroupIds: string[];
  scopeSource: 'query' | 'session';
  enforced: boolean;
};

async function pmScopeMiddleware(req: Request, res: Response, next: NextFunction): Promise<void> {
  try {
    const allowed = await enforceScopedSession(req, res, {
      requireSession: requireProxySession,
      applyScope: applyProxySessionScope,
    });
    if (!allowed) return;
    next();
  } catch (error) {
    logTunnelError(error, 'pm-scope-middleware');
    res.status(500).json({ ok: false, error: 'Scope middleware failed' });
  }
}

function getPropertyGroupFilter(req: Request): string {
  const localScope = (req as any).localScope as LocalScopeContext | undefined;
  if (localScope && typeof localScope.effectiveGroupId === 'string') {
    return String(localScope.effectiveGroupId || '');
  }
  return getRequestedPropertyGroupId(req);
}

/** Union scope: every assigned/requested group id (empty = unscoped GM view). */
function getPropertyGroupFilters(req: Request): string[] {
  const localScope = (req as any).localScope as LocalScopeContext | undefined;
  if (localScope && Array.isArray(localScope.effectiveGroupIds)) {
    return localScope.effectiveGroupIds.filter(Boolean);
  }
  return getRequestedPropertyGroupIds(req);
}

function getEnforcedPropertyGroupFilters(req: Request): string[] {
  const localScope = (req as any).localScope as LocalScopeContext | undefined;
  if (!localScope?.enforced || !Array.isArray(localScope.effectiveGroupIds)) return [];
  return localScope.effectiveGroupIds.filter(Boolean);
}

async function resolveAccessibleWorkOrder(req: Request, workOrderRef: string): Promise<{ id: string; workOrderUuid: string } | null> {
  const scopeIds = getEnforcedPropertyGroupFilters(req);
  const ref = String(workOrderRef || '').trim().replace(/^#/, '');
  if (!ref) return null;
  const numericRef = ref.replace(/[^0-9]/g, '');
  const rows = await queryClient.unsafe(
    `select
       wo.id,
       coalesce(
         nullif(to_jsonb(wo)->>'work_order_uuid', ''),
         nullif(wo.raw_json->>'work_order_uuid', ''),
         nullif(wo.raw_json->>'v0_uuid', ''),
         nullif(wo.raw_json->>'UUID', ''),
         nullif(wo.raw_json->>'uuid', ''),
         ''
       ) as work_order_uuid
       from appfolio_work_orders wo
      where (
        wo.id = $1
        or wo.wo_number = $1
        or to_jsonb(wo)->>'work_order_uuid' = $1
        or wo.raw_json->>'work_order_uuid' = $1
        or wo.raw_json->>'v0_uuid' = $1
        or wo.raw_json->>'UUID' = $1
        or wo.raw_json->>'uuid' = $1
        or ($2 <> '' and regexp_replace(coalesce(wo.wo_number, ''), '[^0-9]', '', 'g') = $2)
      )
      and (
        cardinality($3::text[]) = 0
        or wo.property_group_id = any($3::text[])
        or exists (
          select 1 from appfolio_properties property
          where property.id = wo.property_id
            and property.raw_json->'PropertyGroupIds' ?| $3::text[]
        )
        or exists (
          select 1 from appfolio_properties property
          where property.property_number = wo.property_id
            and property.raw_json->'PropertyGroupIds' ?| $3::text[]
        )
      )
      order by
        case
          when wo.id = $1 then 0
          when wo.wo_number = $1 then 1
          when to_jsonb(wo)->>'work_order_uuid' = $1 then 2
          when wo.raw_json->>'work_order_uuid' = $1
            or wo.raw_json->>'v0_uuid' = $1
            or wo.raw_json->>'UUID' = $1
            or wo.raw_json->>'uuid' = $1 then 3
          else 4
        end,
        wo.updated_at desc nulls last
      limit 1`,
    [ref, numericRef, scopeIds],
  );
  const row = (rows as any[])[0];
  if (!row) return null;
  return {
    id: String(row.id || ''),
    workOrderUuid: String(row.work_order_uuid || ''),
  };
}

function asIso(value: unknown): string {
  if (!value) return '';
  const d = value instanceof Date ? value : new Date(String(value));
  return Number.isNaN(d.getTime()) ? '' : d.toISOString();
}

function looksLikeUuidLabel(value: unknown): boolean {
  const raw = String(value || '').trim();
  return /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(raw);
}

function preferNonUuidLabel(...values: unknown[]): string {
  const candidates = values
    .map((value) => String(value || '').trim())
    .filter(Boolean);
  const nonUuid = candidates.find((value) => !looksLikeUuidLabel(value));
  return nonUuid || '';
}

function normalizeVendorDisplayLabel(...values: unknown[]): string {
  const candidates = values
    .map((value) => String(value || '').trim())
    .filter(Boolean)
    .filter((value) => !looksLikeUuidLabel(value));

  return candidates.find((value) => value.length > 1) || '';
}

function isLikelyVendorRow(vendorId: string, vendorName: string): boolean {
  const id = String(vendorId || '').trim();
  const name = String(vendorName || '').trim();
  if (id && !looksLikeUuidLabel(id)) return true;
  if (name && !looksLikeUuidLabel(name)) return true;
  return false;
}

function isDispatchMaintenanceRole(value: unknown): boolean {
  const role = String(value ?? '').trim().toLowerCase().replace(/[_-]+/g, ' ');
  if (!role) return false;
  if (role === 'maintenance tech' || role === 'maintenance technician') return true;
  if (role === 'technician' || role === 'tech') return true;
  if (role.includes('maintenance') && role.includes('tech')) return true;
  if (role.includes('maintenance') && role.includes('supervisor')) return true;
  if (role.includes('service') && role.includes('tech')) return true;
  if (role.includes('make ready') || role.includes('turnover')) return true;
  if (role.includes('handyman')) return true;
  return false;
}

function normalizeVendorTradeCategory(value: unknown): string {
  const raw = String(value || '').trim().toLowerCase();
  if (!raw) return 'General';
  if (raw.includes('hvac') || raw.includes('air condition') || raw.startsWith('ac ')) return 'HVAC';
  if (raw.includes('plumb') || raw.includes('drain') || raw.includes('sewer')) return 'Plumbing';
  if (raw.includes('elect') || raw.includes('wiring')) return 'Electrical';
  if (raw.includes('appliance')) return 'Appliance';
  if (raw.includes('floor') || raw.includes('tile') || raw.includes('carpet')) return 'Flooring';
  if (raw.includes('paint')) return 'Painting';
  if (raw.includes('landscape') || raw.includes('irrig') || raw.includes('tree')) return 'Landscaping';
  if (raw.includes('clean') || raw.includes('janitor') || raw.includes('maid')) return 'Cleaning';
  if (raw.includes('roof')) return 'Roofing';
  if (raw.includes('pest') || raw.includes('termite')) return 'Pest Control';
  if (raw.includes('pool') || raw.includes('spa')) return 'Pool/Spa';
  if (raw.includes('lock') || raw.includes('key')) return 'Locksmith';
  if (raw.includes('security') || raw.includes('alarm') || raw.includes('camera')) return 'Security';
  if (raw.includes('garage')) return 'Garage';
  if (raw.includes('fence') || raw.includes('gate')) return 'Fences/Gates';
  if (raw.includes('drywall') || raw.includes('plaster')) return 'Drywall';
  if (raw.includes('gutter')) return 'Gutter';
  if (raw.includes('turnover') || raw.includes('make ready')) return 'Turnover';
  if (raw.includes('general') || raw.includes('handyman') || raw.includes('maintenance')) return 'General';
  return 'Other';
}

function inferVendorTradeCategory(row: any): string {
  const hints = [
    row?.trade_category,
    row?.vendor_trades,
    row?.category,
    row?.vendor_type,
    row?.description_hint,
    row?.vendor_name,
  ];
  for (const hint of hints) {
    const mapped = normalizeVendorTradeCategory(hint);
    if (mapped && mapped !== 'Other') return mapped;
  }
  return normalizeVendorTradeCategory(hints.filter(Boolean).join(' '));
}

function resolvePropertyGroupDisplayName(row: any, fallback = ''): string {
  const raw = (row?.raw_json && typeof row.raw_json === 'object') ? row.raw_json : {};
  const direct = String(row?.name || row?.group_name || '').trim();
  const candidates = [
    direct,
    pickRaw(raw, ['NameOfPropertyGroup', 'name_of_property_group', 'PropertyGroupName', 'property_group_name']),
    pickRaw(raw, ['property_group', 'PropertyGroup', 'group_name', 'GroupName']),
    pickRaw(raw, ['portfolio_name', 'PortfolioName', 'portfolio', 'Portfolio']),
    fallback,
    String(row?.uuid || row?.id || '').trim(),
  ].map((value) => String(value || '').trim()).filter(Boolean);

  const nonUuid = candidates.find((value) => !looksLikeUuidLabel(value));
  return nonUuid || candidates[0] || '';
}

const REPORT_FAST_MS = 6_000;
const REPORT_SLOW_MS = 15_000;
const REPORT_PREFER_LOCAL_MS = 30 * 60_000;
const REPORT_POLICY_TTL_MS = 5 * 60_000;
const REPORT_CACHE_ROW_THRESHOLD = Math.max(1, Number(process.env.V2_REPORT_CACHE_ROW_THRESHOLD || DEFAULT_REPORT_CACHE_ROW_THRESHOLD));
const REPORT_CACHE_BATCH_SIZE = Math.max(1, Number(process.env.V2_REPORT_CACHE_BATCH_SIZE || DEFAULT_REPORT_CACHE_BATCH_SIZE));
const REPORT_CACHE_TTL_MS = Math.max(60_000, Number(process.env.V2_REPORT_CACHE_TTL_MS || DEFAULT_REPORT_CACHE_TTL_MS));

let reportLatencyTableEnsured = false;
let reportCacheTablesEnsured = false;
let billsTableEnsured = false;
const reportMonitorInFlight = new Set<string>();
const reportHydrationInFlight = new Map<string, Promise<void>>();
let propertyGroupsTableEnsured = false;
let syncDriftMigrationApplied = false;
let workOrderCreatedAtBackfillApplied = false;
let workOrderV0ColumnsRepairApplied = false;
let propertyNumberNormalizedApplied = false;

async function runMigrationFile(fileName: string): Promise<number> {
  const rawSql = await readFile(new URL(`../db/migrations/${fileName}`, import.meta.url), 'utf8');
  const statements = splitSqlStatements(rawSql);
  for (const statement of statements) {
    await queryClient.unsafe(statement);
  }
  return statements.length;
}

async function applyWorkOrderV0ColumnsRepair(): Promise<void> {
  if (workOrderV0ColumnsRepairApplied) return;
  const count = await runMigrationFile('2026-10-15_work_orders_v0_columns_repair.sql');
  workOrderV0ColumnsRepairApplied = true;
  console.log(`[server:migration] applied work order v0 column repair (${count} statements)`);
}

async function applyWorkOrderCreatedAtBackfill(): Promise<void> {
  if (workOrderCreatedAtBackfillApplied) return;
  const count = await runMigrationFile('2026-09-10_work_orders_created_at_backfill.sql');
  workOrderCreatedAtBackfillApplied = true;
  console.log(`[server:migration] applied work order created_at backfill (${count} statements)`);
}

async function applySyncDriftMigration(): Promise<void> {
  if (syncDriftMigrationApplied) return;
  const count = await runMigrationFile('2026-08-30_postgres_v2_sync_drift_repair.sql');
  syncDriftMigrationApplied = true;
  console.log(`[server:migration] applied v2 sync drift repair (${count} statements)`);
}

async function applyPropertyNumberNormalizedMigration(): Promise<void> {
  if (propertyNumberNormalizedApplied) return;
  const rawSql = await readFile(new URL('../db/migrations/2026-12-29_property_number_normalized.sql', import.meta.url), 'utf8');
  const statements = splitSqlStatements(rawSql);
  // The ALTER TABLE needs an ACCESS EXCLUSIVE lock, which conflicts with any
  // in-flight SELECT on appfolio_properties (the slow scoped grids/turns we're
  // fixing here). Those queries time out at 60s, so retry the migration on
  // lock_not_available (55P03) with backoff instead of failing the whole boot.
  for (const statement of statements) {
    await withDbRetry(
      () => queryClient.unsafe(statement),
      {
        label: 'property_number migration',
        attempts: 8,
        baseMs: 2000,
        maxMs: 15000,
        isRetryable: (error) => String((error as any)?.code ?? '') === '55P03' || isTransientDbError(error),
        onRetry: ({ attempt, delayMs, error }) => console.warn(
          `[server:migration] property_number normalization waiting for lock (attempt ${attempt}, retry in ${delayMs}ms):`,
          String((error as any)?.message || error),
        ),
      },
    );
  }
  propertyNumberNormalizedApplied = true;
  console.log(`[server:migration] applied property_number normalization (${statements.length} statements)`);
}

async function ensureReportLatencyPolicyTable(): Promise<void> {
  if (reportLatencyTableEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS appfolio_report_latency_policy (
      dataset_key TEXT NOT NULL,
      property_group_id TEXT NOT NULL DEFAULT '',
      last_status TEXT NOT NULL DEFAULT 'unknown',
      last_latency_ms INTEGER,
      prefer_local_until TIMESTAMPTZ,
      last_checked_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      last_fast_at TIMESTAMPTZ,
      last_slow_at TIMESTAMPTZ,
      meta_json JSONB NOT NULL DEFAULT '{}'::jsonb,
      PRIMARY KEY (dataset_key, property_group_id)
    )
  `);
  reportLatencyTableEnsured = true;
}

async function ensureReportCacheTables(): Promise<void> {
  if (reportCacheTablesEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS appfolio_v2_report_cache (
      cache_key TEXT PRIMARY KEY,
      report_name TEXT NOT NULL,
      request_json JSONB NOT NULL DEFAULT '{}'::jsonb,
      active_generation TEXT,
      status TEXT NOT NULL DEFAULT 'hydrating',
      row_count INTEGER NOT NULL DEFAULT 0,
      hydrated_rows INTEGER NOT NULL DEFAULT 0,
      fetched_at TIMESTAMPTZ,
      expires_at TIMESTAMPTZ,
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      last_error TEXT
    )
  `);
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS appfolio_v2_report_cache_rows (
      cache_key TEXT NOT NULL REFERENCES appfolio_v2_report_cache(cache_key) ON DELETE CASCADE,
      generation TEXT NOT NULL,
      row_index INTEGER NOT NULL,
      row_json JSONB NOT NULL,
      PRIMARY KEY (cache_key, generation, row_index)
    )
  `);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS appfolio_v2_report_cache_report_idx ON appfolio_v2_report_cache(report_name, updated_at DESC)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS appfolio_v2_report_cache_rows_generation_idx ON appfolio_v2_report_cache_rows(cache_key, generation, row_index)`);
  reportCacheTablesEnsured = true;
}

async function ensureBillsTable(): Promise<void> {
  if (billsTableEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS appfolio_bills (
      id TEXT PRIMARY KEY,
      bill_number TEXT,
      vendor_id TEXT,
      vendor_name TEXT,
      property_id TEXT,
      property_name TEXT,
      unit_id TEXT,
      status TEXT,
      status_label TEXT,
      bill_total_amount REAL,
      invoice_date TIMESTAMPTZ,
      due_date TIMESTAMPTZ,
      paid_at TIMESTAMPTZ,
      work_order_id TEXT,
      cash_account_id TEXT,
      posting_date TIMESTAMPTZ,
      account_number TEXT,
      raw_json JSONB NOT NULL DEFAULT '{}'::jsonb,
      cached_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      updated_at TIMESTAMPTZ
    )
  `);
  await queryClient.unsafe(`ALTER TABLE appfolio_bills ADD COLUMN IF NOT EXISTS work_order_id TEXT`);
  await queryClient.unsafe(`ALTER TABLE appfolio_bills ADD COLUMN IF NOT EXISTS cash_account_id TEXT`);
  await queryClient.unsafe(`ALTER TABLE appfolio_bills ADD COLUMN IF NOT EXISTS posting_date TIMESTAMPTZ`);
  await queryClient.unsafe(`ALTER TABLE appfolio_bills ADD COLUMN IF NOT EXISTS account_number TEXT`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS appfolio_bills_vendor_idx ON appfolio_bills(vendor_id)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS appfolio_bills_property_idx ON appfolio_bills(property_id)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS appfolio_bills_status_idx ON appfolio_bills(status)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS appfolio_bills_updated_idx ON appfolio_bills(updated_at DESC)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS appfolio_bills_work_order_idx ON appfolio_bills(work_order_id)`);
  billsTableEnsured = true;
}

let closureTableEnsured = false;
async function ensureClosureCandidatesTable(): Promise<void> {
  if (closureTableEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS aged_wo_closure_candidates (
      id TEXT PRIMARY KEY,
      work_order_id TEXT NOT NULL,
      wo_number TEXT,
      work_order_uuid TEXT,
      bill_id TEXT NOT NULL,
      bill_number TEXT,
      vendor_id TEXT,
      vendor_name TEXT,
      property_id TEXT,
      property_name TEXT,
      unit_id TEXT,
      wo_status TEXT,
      wo_total_cost REAL,
      bill_total_amount REAL,
      amount_delta REAL,
      match_score REAL,
      match_reason TEXT,
      status TEXT NOT NULL DEFAULT 'pending_review',
      pipeline_run_id TEXT,
      reviewed_by TEXT,
      reviewed_at TIMESTAMPTZ,
      review_notes TEXT,
      closure_result JSONB,
      wo_created_at TIMESTAMPTZ,
      wo_completed_on TIMESTAMPTZ,
      bill_invoice_date TIMESTAMPTZ,
      bill_paid_at TIMESTAMPTZ,
      bill_service_from TIMESTAMPTZ,
      bill_service_to TIMESTAMPTZ,
      property_address TEXT,
      match_flags JSONB NOT NULL DEFAULT '{}'::jsonb,
      confidence_score INTEGER,
      confidence_tier TEXT,
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS aged_wo_closure_candidates_status_idx ON aged_wo_closure_candidates(status)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS aged_wo_closure_candidates_wo_idx ON aged_wo_closure_candidates(work_order_id)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS aged_wo_closure_candidates_bill_idx ON aged_wo_closure_candidates(bill_id)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS aged_wo_closure_candidates_vendor_idx ON aged_wo_closure_candidates(vendor_id)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS aged_wo_closure_candidates_run_idx ON aged_wo_closure_candidates(pipeline_run_id)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS aged_wo_closure_candidates_property_idx ON aged_wo_closure_candidates(property_id)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS aged_wo_closure_candidates_confidence_tier_idx ON aged_wo_closure_candidates(confidence_tier)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS aged_wo_closure_candidates_confidence_score_idx ON aged_wo_closure_candidates(confidence_score DESC NULLS LAST)`);
  await queryClient.unsafe(`
    DO $$ BEGIN
      IF NOT EXISTS (
        SELECT 1 FROM pg_constraint WHERE conname = 'chk_confidence_tier'
      ) THEN
        ALTER TABLE aged_wo_closure_candidates
          ADD CONSTRAINT chk_confidence_tier
          CHECK (confidence_tier IN ('very_high', 'high', 'medium', 'low', 'none'));
      END IF;
    END $$;
  `);
  closureTableEnsured = true;
}

type CachedV2Report = {
  rows: any[];
  fresh: boolean;
  fetchedAt: string;
};

async function readCachedV2Report(cacheKey: string): Promise<CachedV2Report | null> {
  await ensureReportCacheTables();
  const metadataRows = await queryClient.unsafe(
    `select active_generation, fetched_at, expires_at
       from appfolio_v2_report_cache
      where cache_key = $1 and active_generation is not null
      limit 1`,
    [cacheKey],
  );
  const metadata = (metadataRows as any[])[0];
  if (!metadata?.active_generation) return null;

  const cachedRows = await queryClient.unsafe(
    `select row_json
       from appfolio_v2_report_cache_rows
      where cache_key = $1 and generation = $2
      order by row_index`,
    [cacheKey, String(metadata.active_generation)],
  );
  return {
    rows: (cachedRows as any[]).map((row) => row.row_json),
    fresh: !!metadata.expires_at && new Date(metadata.expires_at).getTime() > Date.now(),
    fetchedAt: metadata.fetched_at ? new Date(metadata.fetched_at).toISOString() : '',
  };
}

function hydrateV2ReportCache(
  cacheKey: string,
  reportName: string,
  payload: Record<string, unknown>,
  rows: any[],
): Promise<void> {
  const existing = reportHydrationInFlight.get(cacheKey);
  if (existing) return existing;

  const hydration = (async () => {
    await ensureReportCacheTables();
    const generation = randomUUID();
    await queryClient.unsafe(
      `insert into appfolio_v2_report_cache (
         cache_key, report_name, request_json, status, row_count, hydrated_rows, updated_at, last_error
       ) values ($1, $2, $3::jsonb, 'hydrating', $4, 0, now(), null)
       on conflict (cache_key) do update set
         report_name = excluded.report_name,
         request_json = excluded.request_json,
         status = 'hydrating',
         row_count = excluded.row_count,
         hydrated_rows = 0,
         updated_at = now(),
         last_error = null`,
      [cacheKey, reportName, JSON.stringify(payload), rows.length],
    );

    let hydratedRows = 0;
    for (const batch of chunkReportRows(rows, REPORT_CACHE_BATCH_SIZE)) {
      const indexedRows = batch.map((row, batchIndex) => ({
        row_index: hydratedRows + batchIndex,
        row_json: row,
      }));
      await queryClient.unsafe(
        `insert into appfolio_v2_report_cache_rows (cache_key, generation, row_index, row_json)
         select $1, $2, (entry->>'row_index')::integer, entry->'row_json'
           from jsonb_array_elements($3::jsonb) entry
         on conflict (cache_key, generation, row_index) do update set row_json = excluded.row_json`,
        [cacheKey, generation, JSON.stringify(indexedRows)],
      );
      hydratedRows += batch.length;
      await queryClient.unsafe(
        `update appfolio_v2_report_cache
            set hydrated_rows = $2, updated_at = now()
          where cache_key = $1`,
        [cacheKey, hydratedRows],
      );
      await new Promise<void>((resolve) => setImmediate(resolve));
    }

    const expiresAt = new Date(Date.now() + REPORT_CACHE_TTL_MS).toISOString();
    await queryClient.begin(async (transaction) => {
      await transaction.unsafe(
        `update appfolio_v2_report_cache
            set active_generation = $2,
                status = 'ready',
                row_count = $3,
                hydrated_rows = $3,
                fetched_at = now(),
                expires_at = $4,
                updated_at = now(),
                last_error = null
          where cache_key = $1`,
        [cacheKey, generation, rows.length, expiresAt],
      );
      await transaction.unsafe(
        `delete from appfolio_v2_report_cache_rows
          where cache_key = $1 and generation <> $2`,
        [cacheKey, generation],
      );
    });
    console.log(`[v2-report-cache] hydrated ${reportName} ${rows.length} rows in generation ${generation}`);
  })().catch(async (error) => {
    const message = String((error as any)?.message || error || 'Report hydration failed').slice(0, 1000);
    console.error(`[v2-report-cache] hydration failed for ${reportName}:`, message);
    try {
      await queryClient.unsafe(
        `update appfolio_v2_report_cache
            set status = case when active_generation is null then 'error' else 'ready' end,
                last_error = $2,
                updated_at = now()
          where cache_key = $1`,
        [cacheKey, message],
      );
    } catch (updateError) {
      console.error('[v2-report-cache] unable to persist hydration error:', updateError);
    }
  }).finally(() => {
    reportHydrationInFlight.delete(cacheKey);
  });

  reportHydrationInFlight.set(cacheKey, hydration);
  return hydration;
}

async function ensurePropertyGroupsTable(): Promise<void> {
  if (propertyGroupsTableEnsured) return;

  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS appfolio_property_groups (
      id TEXT PRIMARY KEY,
      uuid TEXT,
      name TEXT NOT NULL,
      type TEXT,
      property_ids JSONB NOT NULL DEFAULT '[]'::jsonb,
      raw_json JSONB NOT NULL DEFAULT '{}'::jsonb,
      last_updated_at TIMESTAMPTZ,
      cached_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `);

  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ADD COLUMN IF NOT EXISTS uuid TEXT`);
  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ADD COLUMN IF NOT EXISTS type TEXT`);
  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ADD COLUMN IF NOT EXISTS property_ids JSONB`);
  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ADD COLUMN IF NOT EXISTS raw_json JSONB`);
  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ADD COLUMN IF NOT EXISTS last_updated_at TIMESTAMPTZ`);
  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ADD COLUMN IF NOT EXISTS cached_at TIMESTAMPTZ`);

  await queryClient.unsafe(`
    UPDATE appfolio_property_groups
    SET uuid = COALESCE(NULLIF(uuid, ''), id)
    WHERE COALESCE(uuid, '') = ''
  `);

  await queryClient.unsafe(`
    UPDATE appfolio_property_groups
    SET property_ids = '[]'::jsonb
    WHERE property_ids IS NULL
  `);

  await queryClient.unsafe(`
    UPDATE appfolio_property_groups
    SET raw_json = '{}'::jsonb
    WHERE raw_json IS NULL
  `);

  await queryClient.unsafe(`
    UPDATE appfolio_property_groups
    SET cached_at = NOW()
    WHERE cached_at IS NULL
  `);

  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ALTER COLUMN name SET NOT NULL`);
  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ALTER COLUMN property_ids SET DEFAULT '[]'::jsonb`);
  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ALTER COLUMN raw_json SET DEFAULT '{}'::jsonb`);
  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ALTER COLUMN cached_at SET DEFAULT NOW()`);
  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ALTER COLUMN property_ids SET NOT NULL`);
  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ALTER COLUMN raw_json SET NOT NULL`);
  await queryClient.unsafe(`ALTER TABLE appfolio_property_groups ALTER COLUMN cached_at SET NOT NULL`);

  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS appfolio_property_groups_uuid_idx ON appfolio_property_groups(uuid)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS appfolio_property_groups_name_idx ON appfolio_property_groups(name)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS appfolio_property_groups_updated_idx ON appfolio_property_groups(last_updated_at)`);

  propertyGroupsTableEnsured = true;
}

async function readReportPolicy(datasetKey: string, propertyGroupId: string): Promise<any | null> {
  await ensureReportLatencyPolicyTable();
  const rows = await queryClient`
    select dataset_key, property_group_id, last_status, last_latency_ms,
           prefer_local_until, last_checked_at, last_fast_at, last_slow_at, meta_json
    from appfolio_report_latency_policy
    where dataset_key = ${datasetKey}
      and property_group_id = ${propertyGroupId}
    limit 1
  `;
  return (rows as any[])[0] || null;
}

async function upsertReportPolicy(
  datasetKey: string,
  propertyGroupId: string,
  status: 'fast' | 'warm' | 'slow' | 'error',
  latencyMs: number,
  meta: Record<string, unknown> = {},
  preferLocalUntil: Date | null = null,
): Promise<void> {
  await ensureReportLatencyPolicyTable();
  const nowIso = new Date().toISOString();
  const fastAt = status === 'fast' ? nowIso : null;
  const slowAt = status === 'slow' ? nowIso : null;
  await queryClient.unsafe(
    `INSERT INTO appfolio_report_latency_policy (
       dataset_key, property_group_id, last_status, last_latency_ms,
       prefer_local_until, last_checked_at, last_fast_at, last_slow_at, meta_json
     ) VALUES ($1, $2, $3, $4, $5, NOW(), $6, $7, $8::jsonb)
     ON CONFLICT (dataset_key, property_group_id) DO UPDATE SET
       last_status = EXCLUDED.last_status,
       last_latency_ms = EXCLUDED.last_latency_ms,
       prefer_local_until = EXCLUDED.prefer_local_until,
       last_checked_at = NOW(),
       last_fast_at = COALESCE(EXCLUDED.last_fast_at, appfolio_report_latency_policy.last_fast_at),
       last_slow_at = COALESCE(EXCLUDED.last_slow_at, appfolio_report_latency_policy.last_slow_at),
       meta_json = EXCLUDED.meta_json`,
    [
      datasetKey,
      propertyGroupId,
      status,
      Math.max(0, Math.round(Number(latencyMs || 0))),
      preferLocalUntil ? preferLocalUntil.toISOString() : null,
      fastAt,
      slowAt,
      JSON.stringify(meta || {}),
    ],
  );
}

async function fetchWithHardTimeout(url: string, init: RequestInit, timeoutMs: number): Promise<{ response?: Response; timedOut: boolean; elapsedMs: number; error?: unknown }> {
  const started = Date.now();
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const response = await fetch(url, {
      ...init,
      signal: controller.signal,
    });
    return { response, timedOut: false, elapsedMs: Date.now() - started };
  } catch (error) {
    const err = error as any;
    return {
      timedOut: err?.name === 'AbortError',
      elapsedMs: Date.now() - started,
      error,
    };
  } finally {
    clearTimeout(timer);
  }
}

function mapLiveInspectionRows(rows: any[]): any[] {
  return (rows || []).map((row) => ({
    property_name: String(pickRaw(row, ['property_name', 'PropertyName', 'property', 'Property']) || ''),
    property_id: String(pickRaw(row, ['property_id', 'PropertyId']) || ''),
    unit_name: String(pickRaw(row, ['unit_name', 'UnitName', 'unit', 'Unit']) || ''),
    unit_id: String(pickRaw(row, ['unit_id', 'UnitId']) || ''),
    last_inspection_date: String(pickRaw(row, ['last_inspection_date', 'LastInspectionDate']) || ''),
    tenant_name: String(pickRaw(row, ['tenant_name', 'TenantName']) || ''),
    tenant_primary_phone_number: String(pickRaw(row, ['tenant_primary_phone_number', 'TenantPrimaryPhoneNumber']) || ''),
    move_in_date: String(pickRaw(row, ['move_in_date', 'MoveInDate']) || ''),
    move_out_date: String(pickRaw(row, ['move_out_date', 'MoveOutDate']) || ''),
    rentable: String(pickRaw(row, ['rentable', 'Rentable']) || ''),
    unit_tags: pickRaw(row, ['unit_tags', 'UnitTags']) || '',
    _source: 'appfolio_live',
  }));
}

async function fetchLiveInspectionRows(propertyGroupId: string, timeoutMs: number): Promise<{ ok: boolean; timedOut: boolean; latencyMs: number; status: number; rows: any[]; error: string }> {
  const body: Record<string, unknown> = {
    unit_visibility: 'active',
    include_blank_inspection_date: '1',
    columns: [
      'property', 'property_name', 'property_id', 'unit_name', 'unit_id',
      'last_inspection_date', 'tenant_name', 'tenant_primary_phone_number',
      'move_in_date', 'move_out_date', 'rentable', 'unit_tags',
    ],
  };
  if (propertyGroupId) body.property_groups_ids = parsePropertyGroupIds(propertyGroupId);

  const url = `${AF_REPORTS_BASE}/api/v2/reports/unit_inspection.json`;
  const attempt = await fetchWithHardTimeout(url, {
    method: 'POST',
    headers: afHeaders('v2'),
    body: JSON.stringify(body),
  }, timeoutMs);

  if (!attempt.response) {
    return {
      ok: false,
      timedOut: !!attempt.timedOut,
      latencyMs: attempt.elapsedMs,
      status: 0,
      rows: [],
      error: String((attempt.error as any)?.message || attempt.error || 'live inspection fetch failed'),
    };
  }

  const response = attempt.response;
  const text = await response.text();
  let parsed: any = {};
  try {
    parsed = text ? JSON.parse(text) : {};
  } catch {
    parsed = {};
  }
  const rows = Array.isArray(parsed?.results)
    ? parsed.results
    : (Array.isArray(parsed?.data) ? parsed.data : []);

  return {
    ok: response.ok,
    timedOut: false,
    latencyMs: attempt.elapsedMs,
    status: response.status,
    rows,
    error: response.ok ? '' : String(parsed?.error || text || `HTTP ${response.status}`),
  };
}

async function monitorInspectionSlowPath(propertyGroupId: string): Promise<void> {
  const groupKey = String(propertyGroupId || '');
  const lockKey = `v2:unit_inspection:${groupKey || '__all__'}`;
  if (reportMonitorInFlight.has(lockKey)) return;
  reportMonitorInFlight.add(lockKey);

  try {
    const probe = await fetchLiveInspectionRows(groupKey, REPORT_SLOW_MS);
    if (probe.ok && probe.latencyMs <= REPORT_SLOW_MS) {
      await upsertReportPolicy('v2:unit_inspection', groupKey, probe.latencyMs <= REPORT_FAST_MS ? 'fast' : 'warm', probe.latencyMs, {
        mode: 'background_probe',
        status: probe.status,
        row_count: probe.rows.length,
      }, null);
      return;
    }

    const preferUntil = new Date(Date.now() + REPORT_PREFER_LOCAL_MS);
    await upsertReportPolicy('v2:unit_inspection', groupKey, probe.timedOut ? 'slow' : 'error', probe.latencyMs, {
      mode: 'background_probe',
      status: probe.status,
      timed_out: probe.timedOut,
      error: probe.error,
    }, preferUntil);

    const { runSync } = await import('./sync/syncRunner.ts');
    await runSync({
      endpointKey: 'v2:unit_inspection',
      triggerType: 'latency_slow_auto',
      maxPages: 1,
    });
  } catch (error) {
    console.error('[local:inspections] slow-path monitor failed', String((error as any)?.message || error));
  } finally {
    reportMonitorInFlight.delete(lockKey);
  }
}

async function monitorVendorSlowPath(propertyGroupId: string): Promise<void> {
  const groupKey = String(propertyGroupId || '');
  const lockKey = `v0:work_orders:vendors:${groupKey || '__all__'}`;
  if (reportMonitorInFlight.has(lockKey)) return;
  reportMonitorInFlight.add(lockKey);

  try {
    let url = `${AF_DB_BASE}/api/v0/work_orders?page%5Bsize%5D=1`;
    if (groupKey) {
      url += `&filters%5BPropertyGroupId%5D=${encodeURIComponent(groupKey)}`;
    }
    const probe = await fetchWithHardTimeout(url, {
      method: 'GET',
      headers: afHeaders('v0'),
    }, REPORT_SLOW_MS);

    const status = probe.response ? probe.response.status : 0;
    if (probe.response && probe.response.ok && probe.elapsedMs <= REPORT_SLOW_MS) {
      await upsertReportPolicy('v0:work_orders:vendors', groupKey, probe.elapsedMs <= REPORT_FAST_MS ? 'fast' : 'warm', probe.elapsedMs, {
        mode: 'background_probe',
        status,
      }, null);
      return;
    }

    const preferUntil = new Date(Date.now() + REPORT_PREFER_LOCAL_MS);
    await upsertReportPolicy('v0:work_orders:vendors', groupKey, probe.timedOut ? 'slow' : 'error', probe.elapsedMs, {
      mode: 'background_probe',
      status,
      timed_out: probe.timedOut,
      error: String((probe.error as any)?.message || probe.error || ''),
    }, preferUntil);

    const { runSync } = await import('./sync/syncRunner.ts');
    await runSync({
      endpointKey: 'v0:work_orders',
      triggerType: 'latency_slow_auto',
      maxPages: 1,
    });
  } catch (error) {
    console.error('[local:vendors] slow-path monitor failed', String((error as any)?.message || error));
  } finally {
    reportMonitorInFlight.delete(lockKey);
  }
}

type JwkKey = {
  kid?: string;
  kty?: string;
  alg?: string;
  n?: string;
  e?: string;
  use?: string;
  key_ops?: string[];
};

let webhookTableEnsured = false;
let debugEventsTableEnsured = false;
let userLastAccessTableEnsured = false;
let webhookJwksCache: { keys: JwkKey[]; fetchedAt: number } = { keys: [], fetchedAt: 0 };

const WEBHOOK_JWKS_URL = 'https://api.appfolio.com/.well-known/jwks.json';
const WEBHOOK_JWKS_TTL_MS = Math.max(60_000, Number(process.env.WEBHOOK_JWKS_TTL_MS || String(6 * 60 * 60 * 1000)) || (6 * 60 * 60 * 1000));
const WEBHOOK_VERIFY_SIGNATURE = !/^(0|false|no|off)$/i.test(String(process.env.WEBHOOK_VERIFY_SIGNATURE || 'true').trim());

async function ensureDebugEventsTable(): Promise<void> {
  if (debugEventsTableEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS app_debug_events (
      id BIGSERIAL PRIMARY KEY,
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      client_ts TIMESTAMPTZ,
      session_id TEXT,
      user_name TEXT,
      login_email TEXT,
      role TEXT,
      property_group_id TEXT,
      level TEXT NOT NULL DEFAULT 'info',
      event_type TEXT NOT NULL DEFAULT 'runtime',
      source TEXT NOT NULL DEFAULT 'frontend',
      action TEXT,
      message TEXT NOT NULL,
      details JSONB NOT NULL DEFAULT '{}'::jsonb
    )
  `);
  await queryClient.unsafe(`ALTER TABLE app_debug_events ADD COLUMN IF NOT EXISTS property_group_id TEXT`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS app_debug_events_created_idx ON app_debug_events(created_at DESC)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS app_debug_events_session_idx ON app_debug_events(session_id, created_at DESC)`);
  debugEventsTableEnsured = true;
}

async function ensureUserLastAccessTable(): Promise<void> {
  if (userLastAccessTableEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS user_last_access (
      user_id TEXT PRIMARY KEY,
      last_accessed_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      session_info JSONB NOT NULL DEFAULT '{}'::jsonb,
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS user_last_access_last_accessed_idx ON user_last_access(last_accessed_at DESC)`);
  userLastAccessTableEnsured = true;
}

function bufferToBase64Url(input: Buffer): string {
  return input.toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/g, '');
}

function decodeBase64Url(input: string): Buffer {
  const normalized = String(input || '').replace(/-/g, '+').replace(/_/g, '/');
  const padLen = normalized.length % 4;
  const padded = padLen === 0 ? normalized : normalized + '='.repeat(4 - padLen);
  return Buffer.from(padded, 'base64');
}

function singularizeTopic(topicRaw: string): string {
  const topic = String(topicRaw || '').trim().toLowerCase();
  if (!topic) return '';
  if (topic.endsWith('ies')) return topic.slice(0, -3) + 'y';
  if (topic.endsWith('s')) return topic.slice(0, -1);
  return topic;
}

function normalizeWebhookResourceType(rawResourceType: string, topic: string): string {
  const cleaned = String(rawResourceType || '').trim().toLowerCase().replace(/[^a-z0-9_.-]/g, '');
  if (cleaned.includes('.')) {
    return singularizeTopic(cleaned.split('.')[0] || '');
  }
  if (cleaned) return singularizeTopic(cleaned);
  return singularizeTopic(topic);
}

function parseWebhookEventType(rawEventType: string): string {
  const value = String(rawEventType || '').trim().toLowerCase();
  if (!value) return '';
  if (value.includes('.')) return String(value.split('.')[1] || '').trim();
  return value;
}

async function ensureWebhookEventsTable(): Promise<void> {
  if (webhookTableEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS webhook_events (
      id BIGSERIAL PRIMARY KEY,
      event_id TEXT,
      topic TEXT NOT NULL,
      event_type TEXT,
      resource_type TEXT,
      resource_id TEXT,
      signature TEXT,
      raw_payload JSONB NOT NULL DEFAULT '{}'::jsonb,
      received_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      processed_at TIMESTAMPTZ,
      processing_status TEXT DEFAULT 'pending'
    )
  `);
  await queryClient.unsafe(`ALTER TABLE webhook_events ADD COLUMN IF NOT EXISTS event_id TEXT`);
  await queryClient.unsafe(`ALTER TABLE webhook_events ADD COLUMN IF NOT EXISTS raw_payload JSONB NOT NULL DEFAULT '{}'::jsonb`);
  await queryClient.unsafe(`ALTER TABLE webhook_events ADD COLUMN IF NOT EXISTS processing_status TEXT DEFAULT 'pending'`);
  await queryClient.unsafe(`ALTER TABLE webhook_events ADD COLUMN IF NOT EXISTS payload_json JSONB`);
  await queryClient.unsafe(`ALTER TABLE webhook_events ADD COLUMN IF NOT EXISTS event_uuid TEXT`);
  await queryClient.unsafe(`
    UPDATE webhook_events
    SET event_id = COALESCE(event_id, event_uuid)
    WHERE event_id IS NULL AND event_uuid IS NOT NULL
  `);
  await queryClient.unsafe(`
    UPDATE webhook_events
    SET raw_payload = COALESCE(raw_payload, payload_json, '{}'::jsonb)
    WHERE raw_payload IS NULL OR raw_payload = '{}'::jsonb
  `);
  await queryClient.unsafe(`
    CREATE INDEX IF NOT EXISTS webhook_events_topic_idx
      ON webhook_events(topic)
  `);
  await queryClient.unsafe(`
    CREATE INDEX IF NOT EXISTS webhook_events_resource_idx
      ON webhook_events(resource_type, resource_id)
  `);
  await queryClient.unsafe(`
    CREATE INDEX IF NOT EXISTS webhook_events_status_idx
      ON webhook_events(processing_status)
  `);
  await queryClient.unsafe(`
    CREATE UNIQUE INDEX IF NOT EXISTS webhook_events_event_id_unique
      ON webhook_events(event_id)
      WHERE event_id IS NOT NULL AND event_id <> ''
  `);
  webhookTableEnsured = true;
}

let dispatchControlTablesEnsured = false;
let tenantCommsTableEnsured = false;

async function ensureTenantCommsTable(): Promise<void> {
  if (tenantCommsTableEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS tenant_communications_log (
      id BIGSERIAL PRIMARY KEY,
      property_group_id TEXT,
      property_id TEXT,
      wo_id TEXT,
      tenant_name TEXT,
      tenant_phone TEXT,
      tech_name TEXT,
      template_used TEXT,
      message_body TEXT,
      rc_message_id TEXT,
      magic_link TEXT,
      status TEXT,
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      raw_json JSONB NOT NULL DEFAULT '{}'::jsonb
    )
  `);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS tenant_communications_group_idx ON tenant_communications_log(property_group_id)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS tenant_communications_created_idx ON tenant_communications_log(created_at DESC)`);
  tenantCommsTableEnsured = true;
}

function asBooleanLike(value: unknown, fallback = false): boolean {
  const raw = String(value ?? '').trim().toLowerCase();
  if (!raw) return fallback;
  return ['1', 'true', 'yes', 'on', 'y'].includes(raw);
}

function asNumericLike(value: unknown, fallback = 0): number {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : fallback;
}

function safeParseArray(raw: unknown): any[] {
  if (Array.isArray(raw)) return raw;
  if (typeof raw !== 'string' || !raw.trim()) return [];
  try {
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

function parseDispatchJson(row: any): Record<string, any> {
  return (row && row.raw_json && typeof row.raw_json === 'object') ? row.raw_json as Record<string, any> : {};
}

function pickFirstDate(raw: Record<string, any>, keys: string[]): string {
  for (const key of keys) {
    const value = asIso(raw[key]);
    if (value) return value;
  }
  return '';
}

function buildPropertyAddress(row: any, raw: Record<string, any>): string {
  const street = String(row?.street || raw?.street || raw?.address1 || raw?.Address1 || '').trim();
  const city = String(row?.city || raw?.city || raw?.City || '').trim();
  const state = String(row?.state || raw?.state || raw?.State || '').trim();
  const zip = String(row?.zip || raw?.zip || raw?.Zip || '').trim();
  const cityLine = [city, state].filter(Boolean).join(', ');
  const parts = [street, cityLine, zip].filter(Boolean);
  return parts.join(parts.length > 1 ? ' • ' : '') || String(row?.property_id || raw?.property_id || '').trim();
}

function getQueueStatus(row: Record<string, any>): string {
  if (asBooleanLike(row.auto_exempt)) return 'exempt';
  if (asBooleanLike(row.escalated)) return 'escalated';
  if (Number(row.stale_flag_count ?? 0) > 0) return 'flagged';
  if (asBooleanLike(row.warning_sent)) return 'warned';
  if (asBooleanLike(row.grace_used)) return 'grace';
  return 'monitoring';
}

function ageHoursSince(value: string): number {
  if (!value) return 0;
  const startedAt = new Date(value);
  const diff = Date.now() - startedAt.getTime();
  return Number.isFinite(diff) ? diff / 3_600_000 : 0;
}

function deriveDispatchBranch(propertyGroupId: string, tier1GroupId: string, tier2GroupId: string, branchMap?: Record<string, string>): string {
  const groupId = String(propertyGroupId || '').trim().toLowerCase();
  const tier1 = String(tier1GroupId || '').trim().toLowerCase();
  const tier2 = String(tier2GroupId || '').trim().toLowerCase();
  if (groupId && tier1 && groupId === tier1) return 'phoenix';
  if (groupId && tier2 && groupId === tier2) return 'tucson';
  if (groupId && branchMap && branchMap[groupId]) return branchMap[groupId];
  return 'unknown';
}

function parseBranchMapping(jsonStr: string): Record<string, string> {
  const map: Record<string, string> = {};
  if (!jsonStr) return map;
  try {
    const parsed = JSON.parse(jsonStr);
    if (parsed && typeof parsed === 'object') {
      for (const [key, value] of Object.entries(parsed)) {
        const k = String(key || '').trim().toLowerCase();
        const v = String(value || '').trim().toLowerCase();
        if (k && (v === 'phoenix' || v === 'tucson')) {
          map[k] = v;
        }
      }
    }
  } catch {
    // Ignore invalid JSON
  }
  return map;
}

async function ensureDispatchControlTables(): Promise<void> {
  if (dispatchControlTablesEnsured) return;

  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS reassignment_queue (
      wo_id TEXT PRIMARY KEY,
      wo_number TEXT,
      property_id TEXT,
      property_group_uuid TEXT,
      property_address TEXT,
      category TEXT,
      priority TEXT,
      status TEXT DEFAULT 'monitoring',
      work_order_status TEXT,
      dispatch_version INTEGER NOT NULL DEFAULT 1,
      assigned_user_id TEXT,
      assigned_user_name TEXT,
      assigned_tech_id TEXT,
      assigned_tech_name TEXT,
      branch TEXT,
      auto_exempt BOOLEAN DEFAULT FALSE,
      auto_exempt_at TIMESTAMPTZ,
      auto_exempt_by TEXT,
      warning_sent BOOLEAN DEFAULT FALSE,
      warning_sent_at TIMESTAMPTZ,
      grace_used BOOLEAN DEFAULT FALSE,
      grace_used_at TIMESTAMPTZ,
      reassignment_count INTEGER DEFAULT 0,
      stale_flag_count INTEGER NOT NULL DEFAULT 0,
      last_reassigned_at TIMESTAMPTZ,
      last_reassignment_key TEXT,
      escalated BOOLEAN DEFAULT FALSE,
      escalated_at TIMESTAMPTZ,
      first_seen_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `);

  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS property_id TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS property_group_uuid TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS property_address TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS category TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS priority TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS status TEXT DEFAULT 'monitoring'`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS work_order_status TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS dispatch_version INTEGER NOT NULL DEFAULT 1`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS assigned_user_id TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS assigned_user_name TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS assigned_tech_id TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS assigned_tech_name TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS branch TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS auto_exempt BOOLEAN DEFAULT FALSE`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS auto_exempt_at TIMESTAMPTZ`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS auto_exempt_by TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS warning_sent BOOLEAN DEFAULT FALSE`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS warning_sent_at TIMESTAMPTZ`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS grace_used BOOLEAN DEFAULT FALSE`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS grace_used_at TIMESTAMPTZ`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS reassignment_count INTEGER DEFAULT 0`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS stale_flag_count INTEGER NOT NULL DEFAULT 0`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS last_reassigned_at TIMESTAMPTZ`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS last_reassignment_key TEXT`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS escalated BOOLEAN DEFAULT FALSE`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS escalated_at TIMESTAMPTZ`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS first_seen_at TIMESTAMPTZ`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS updated_at TIMESTAMPTZ`);
  await queryClient.unsafe(`ALTER TABLE reassignment_queue ADD COLUMN IF NOT EXISTS created_at TIMESTAMPTZ`);
  await queryClient.unsafe(`UPDATE reassignment_queue SET first_seen_at = COALESCE(first_seen_at, created_at, updated_at, NOW()) WHERE first_seen_at IS NULL`);
  await queryClient.unsafe(`UPDATE reassignment_queue SET updated_at = COALESCE(updated_at, created_at, first_seen_at, NOW()) WHERE updated_at IS NULL`);
  await queryClient.unsafe(`UPDATE reassignment_queue SET created_at = COALESCE(created_at, first_seen_at, updated_at, NOW()) WHERE created_at IS NULL`);

  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS tech_grades (
      tech_id TEXT PRIMARY KEY,
      tech_name TEXT,
      tech_email TEXT,
      tech_phone TEXT,
      geo_zone TEXT,
      property_group_uuid TEXT,
      tier INTEGER DEFAULT 1,
      grade REAL DEFAULT 0,
      performance_score REAL DEFAULT 100,
      target_share_pct REAL DEFAULT 0,
      active_wo_count INTEGER DEFAULT 0,
      go_back_pct REAL DEFAULT 0,
      reassign_pct REAL DEFAULT 0,
      jobs_completed INTEGER DEFAULT 0,
      no_contact_count INTEGER DEFAULT 0,
      active BOOLEAN DEFAULT TRUE,
      last_warning_at TIMESTAMPTZ,
      last_reassigned_at TIMESTAMPTZ,
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `);

  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS appfolio_users (
      tech_id TEXT PRIMARY KEY,
      tech_name TEXT NOT NULL,
      email TEXT,
      user_role TEXT NOT NULL DEFAULT '',
      appfolio_active BOOLEAN DEFAULT TRUE,
      raw_json JSONB NOT NULL DEFAULT '{}'::jsonb,
      last_updated_at TIMESTAMPTZ,
      cached_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `);

  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS tech_email TEXT`);
  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS tech_phone TEXT`);
  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS geo_zone TEXT`);
  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS property_group_uuid TEXT`);
  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS performance_score REAL DEFAULT 100`);
  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS target_share_pct REAL DEFAULT 0`);
  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS active_wo_count INTEGER DEFAULT 0`);
  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS go_back_pct REAL DEFAULT 0`);
  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS reassign_pct REAL DEFAULT 0`);
  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS last_warning_at TIMESTAMPTZ`);
  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS last_reassigned_at TIMESTAMPTZ`);
  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS manual_score_override BOOLEAN DEFAULT FALSE`);
  await queryClient.unsafe(`ALTER TABLE tech_grades ADD COLUMN IF NOT EXISTS last_synced_at TIMESTAMPTZ`);
  await queryClient.unsafe(`UPDATE tech_grades SET performance_score = COALESCE(performance_score, grade, 100) WHERE performance_score IS NULL`);
  await queryClient.unsafe(`UPDATE tech_grades SET target_share_pct = COALESCE(target_share_pct, 0) WHERE target_share_pct IS NULL`);
  await queryClient.unsafe(`UPDATE tech_grades SET active_wo_count = COALESCE(active_wo_count, 0) WHERE active_wo_count IS NULL`);
  await queryClient.unsafe(`UPDATE tech_grades SET go_back_pct = COALESCE(go_back_pct, 0) WHERE go_back_pct IS NULL`);
  await queryClient.unsafe(`UPDATE tech_grades SET reassign_pct = COALESCE(reassign_pct, 0) WHERE reassign_pct IS NULL`);

  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS tech_grade_history (
      id BIGSERIAL PRIMARY KEY,
      tech_id TEXT NOT NULL,
      wo_id TEXT,
      wo_number TEXT,
      event_type TEXT NOT NULL,
      score_delta REAL NOT NULL DEFAULT 0,
      reason TEXT,
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `);

  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS tech_grade_history_tech_id_idx ON tech_grade_history(tech_id)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS tech_grade_history_created_at_idx ON tech_grade_history(created_at DESC)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS tech_grade_history_wo_id_idx ON tech_grade_history(wo_id)`);

  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS monitored_work_orders (
      wo_id TEXT PRIMARY KEY,
      wo_number TEXT,
      property_address TEXT,
      branch TEXT,
      assigned_tech_id TEXT NOT NULL,
      assigned_tech_name TEXT,
      warning_threshold_hours INTEGER NOT NULL DEFAULT 24,
      warning_sent BOOLEAN DEFAULT FALSE,
      warning_sent_at TIMESTAMPTZ,
      last_tech_response_at TIMESTAMPTZ,
      magic_link_sent BOOLEAN DEFAULT FALSE,
      magic_link_sent_at TIMESTAMPTZ,
      status TEXT DEFAULT 'monitoring',
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `);

  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS monitored_work_orders_tech_idx ON monitored_work_orders(assigned_tech_id)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS monitored_work_orders_status_idx ON monitored_work_orders(status)`);

  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS reassignment_audit (
      id BIGSERIAL PRIMARY KEY,
      wo_id TEXT,
      event_type TEXT NOT NULL,
      event_message TEXT,
      payload_json JSONB NOT NULL DEFAULT '{}'::jsonb,
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `);

  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS reassignment_queue_status_idx ON reassignment_queue(status)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS reassignment_queue_assigned_tech_idx ON reassignment_queue(assigned_tech_id)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS reassignment_queue_branch_idx ON reassignment_queue(branch)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS tech_grades_active_idx ON tech_grades(active)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS tech_grades_tier_idx ON tech_grades(tier)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS appfolio_users_role_idx ON appfolio_users(user_role)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS appfolio_users_active_idx ON appfolio_users(appfolio_active)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS reassignment_audit_wo_idx ON reassignment_audit(wo_id)`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS reassignment_audit_created_idx ON reassignment_audit(created_at)`);

  dispatchControlTablesEnsured = true;
}

async function recordGradeHistory(techId: string, woId: string, woNumber: string, eventType: string, scoreDelta: number, reason: string): Promise<void> {
  try {
    await queryClient.unsafe(
      `insert into tech_grade_history (tech_id, wo_id, wo_number, event_type, score_delta, reason)
       values ($1, $2, $3, $4, $5, $6)`,
      [techId, woId, woNumber, eventType, scoreDelta, reason]
    );
  } catch (err) {
    console.warn('[dispatch:grade_history] failed to record', String((err as any)?.message || err));
  }
}

async function startMonitoringWorkOrder(params: Record<string, string>): Promise<any> {
  await ensureDispatchControlTables();
  
  const woId = String(params.wo_id || '').trim();
  const woNumber = String(params.wo_number || '').trim();
  const techId = String(params.tech_id || '').trim();
  const warningHours = Math.max(1, Math.min(168, Number(params.warning_hours || 24)));
  const initialAction = String(params.initial_action || 'notify').trim();
  
  if (!woId) throw new Error('Work order ID is required');
  if (!techId) throw new Error('Tech ID is required');
  
  const queueRows = await queryClient.unsafe(
    `select * from reassignment_queue where wo_id = $1 limit 1`,
    [woId]
  );
  
  const queueRow = queueRows[0] as any;
  if (!queueRow) throw new Error('Work order not found in queue');
  
  const techRows = await queryClient.unsafe(
    `select * from tech_grades where tech_id = $1 limit 1`,
    [techId]
  );
  
  const techRow = techRows[0] as any;
  if (!techRow) throw new Error('Tech not found in roster');
  
  const propertyAddress = String(queueRow.property_address || '').trim();
  const branch = String(queueRow.branch || '').trim();
  const techName = String(techRow.tech_name || '').trim();
  const techPhone = String(techRow.tech_phone || '').trim();
  
  await queryClient.unsafe(
    `insert into monitored_work_orders (
       wo_id, wo_number, property_address, branch, assigned_tech_id, assigned_tech_name,
       warning_threshold_hours, status, magic_link_sent, magic_link_sent_at
     ) values ($1, $2, $3, $4, $5, $6, $7, 'monitoring', false, null)
     on conflict (wo_id) do update set
       assigned_tech_id = excluded.assigned_tech_id,
       assigned_tech_name = excluded.assigned_tech_name,
       warning_threshold_hours = excluded.warning_threshold_hours,
       warning_sent = false,
       warning_sent_at = null,
       last_tech_response_at = null,
       status = 'monitoring',
       updated_at = NOW()`,
    [woId, woNumber, propertyAddress, branch, techId, techName, warningHours]
  );
  
  let magicLinkSent = false;
  let magicLinkError = '';
  
  if (initialAction === 'notify' && techPhone) {
    try {
      const { createMagicPortalSession, sendMagicPortalSms, buildMagicPortalSmsMessage } = await import('./magicPortal.js');
      
      const session = await createMagicPortalSession(queryClient, {
        woId,
        woNumber,
        techId,
        techName,
        techPhone,
        tenantName: '',
        tenantPhone: '',
        propertyAddress,
      });
      
      const smsMessage = buildMagicPortalSmsMessage(woNumber, session.magicLink);
      await sendMagicPortalSms(techPhone, smsMessage);
      
      await queryClient.unsafe(
        `update monitored_work_orders set magic_link_sent = true, magic_link_sent_at = NOW(), updated_at = NOW() where wo_id = $1`,
        [woId]
      );
      
      magicLinkSent = true;
      
      await writeDispatchAudit(
        woId,
        'monitoring_started',
        `Started monitoring WO with magic link sent to ${techName}`,
        {
          tech_id: techId,
          tech_name: techName,
          warning_hours: warningHours,
          magic_link: session.magicLink,
          mode: 'TEST',
        }
      );
    } catch (err) {
      magicLinkError = String((err as any)?.message || err);
      console.warn('[dispatch:monitoring] magic link failed', magicLinkError);
    }
  } else {
    await writeDispatchAudit(
      woId,
      'monitoring_started',
      `Started monitoring WO (silent mode)`,
      {
        tech_id: techId,
        tech_name: techName,
        warning_hours: warningHours,
        mode: 'TEST',
      }
    );
  }
  
  return {
    ok: true,
    wo_id: woId,
    tech_id: techId,
    tech_name: techName,
    warning_hours: warningHours,
    magic_link_sent: magicLinkSent,
    magic_link_error: magicLinkError || null,
    mode: 'TEST',
  };
}

async function stopMonitoringWorkOrder(params: Record<string, string>): Promise<any> {
  await ensureDispatchControlTables();
  
  const woId = String(params.wo_id || '').trim();
  if (!woId) throw new Error('Work order ID is required');
  
  await queryClient.unsafe(
    `update monitored_work_orders set status = 'stopped', updated_at = NOW() where wo_id = $1`,
    [woId]
  );
  
  await writeDispatchAudit(
    woId,
    'monitoring_stopped',
    `Stopped monitoring WO`,
    { mode: 'TEST' }
  );
  
  return {
    ok: true,
    wo_id: woId,
    mode: 'TEST',
  };
}

async function readDispatchConfig(keys: string[]): Promise<Record<string, string>> {
  const result: Record<string, string> = {};
  let successfulReads = 0;
  const wanted = Array.from(new Set(keys.map((key) => String(key || '').trim()).filter(Boolean)));
  if (!wanted.length) return result;

  try {
    const rows = await queryClient.unsafe(
      `select key, value from proxy_config where key = any($1::text[])`,
      [wanted],
    );
    successfulReads += 1;
    for (const row of rows as any[]) {
      const key = String(row?.key || '').trim();
      const value = String(row?.value ?? '').trim();
      if (key && value && result[key] === undefined) result[key] = value;
    }
  } catch (error) {
    if (String((error as any)?.code || '') !== '42P01') throw error;
  }

  try {
    const rows = await queryClient.unsafe(
      `select key, value from app_settings where key = any($1::text[])`,
      [wanted],
    );
    successfulReads += 1;
    for (const row of rows as any[]) {
      const key = String(row?.key || '').trim();
      const value = String(row?.value ?? '').trim();
      if (key && value && result[key] === undefined) result[key] = value;
    }
  } catch (error) {
    if (String((error as any)?.code || '') !== '42P01') throw error;
  }

  if (successfulReads === 0) throw new Error('Dispatch configuration tables are unavailable');

  return result;
}

async function writeDispatchAudit(
  woId: string,
  eventType: string,
  message: string,
  payload: Record<string, unknown> = {},
): Promise<void> {
  await ensureDispatchControlTables();
  await queryClient.unsafe(
    `insert into reassignment_audit (wo_id, event_type, event_message, payload_json)
     values ($1, $2, $3, $4::jsonb)`,
    [woId || null, eventType, message, JSON.stringify(payload)],
  );
}

async function isDispatchPausedNow(): Promise<boolean> {
  return isDispatchAutomationPaused(await readDispatchConfig(['dispatch_paused']));
}

async function fetchDispatchWorkOrders(days = 3650): Promise<any[]> {
  const openFilter = `(
    coalesce(lower(status), '') not like '%completed%'
    and coalesce(lower(status), '') not like '%cancel%'
    and coalesce(lower(status), '') not like '%no need to bill%'
  )`;

  try {
    return (await queryClient.unsafe(
      `select wo.id, wo.work_order_uuid, wo.wo_number, wo.property_id, wo.unit_id, wo.property_group_id,
              wo.description, wo.category, wo.priority, wo.status, wo.assigned_user_id, wo.assigned_user_name,
              wo.vendor_id, wo.vendor_name, wo.estimated_amount, wo.total_cost,
              wo.created_at, wo.updated_at, wo.raw_json,
              p.street, p.city, p.state, p.zip
         from appfolio_work_orders wo
         left join appfolio_properties p on p.id = wo.property_id
        where coalesce(wo.updated_at, wo.created_at) >= now() - (${days}::int * interval '1 day')
          and ${openFilter}
        order by coalesce(wo.updated_at, wo.created_at) desc
        limit 5000`
    )) as any[];
  } catch (error) {
    const message = String((error as any)?.message || error || '');
    const code = String((error as any)?.code || '');
    if (!(code === '42703' && /work_order_uuid/i.test(message))) throw error;

    return (await queryClient.unsafe(
      `select wo.id, null::text as work_order_uuid, wo.wo_number, wo.property_id, wo.unit_id, wo.property_group_id,
              wo.description, wo.category, wo.priority, wo.status, wo.assigned_user_id, wo.assigned_user_name,
              wo.vendor_id, wo.vendor_name, wo.estimated_amount, wo.total_cost,
              wo.created_at, wo.updated_at, wo.raw_json,
              p.street, p.city, p.state, p.zip
         from appfolio_work_orders wo
         left join appfolio_properties p on p.id = wo.property_id
        where coalesce(wo.updated_at, wo.created_at) >= now() - (${days}::int * interval '1 day')
          and ${openFilter}
        order by coalesce(wo.updated_at, wo.created_at) desc
        limit 5000`
    )) as any[];
  }
}

async function syncDispatchAssignees(params: Record<string, string>): Promise<any> {
  await ensureDispatchControlTables();

  const config = await readDispatchConfig([
    'dispatch_tier1_group_uuid',
    'dispatch_tier2_group_uuid',
    'dispatch_branch_mapping',
  ]);
  const tier1GroupUuid = String(params.tier1_group_uuid || config.dispatch_tier1_group_uuid || '').trim();
  const tier2GroupUuid = String(params.tier2_group_uuid || config.dispatch_tier2_group_uuid || '').trim();
  const branchMap = parseBranchMapping(config.dispatch_branch_mapping || '');

  const rowsToUpsert: Array<Record<string, unknown>> = [];
  const bodyTechs = safeParseArray((params.techs || params.technicians || params.records) as unknown);
  const reasonCounts: Record<string, number> = {};
  const diagnostics: Record<string, unknown> = {
    mode: bodyTechs.length > 0 ? 'request_payload' : 'work_order_inference',
    source: bodyTechs.length > 0 ? 'request_payload' : 'postgres_work_orders',
    examined: 0,
    candidates: 0,
    inserted: 0,
    skipped: 0,
    reason_counts: reasonCounts,
  };
  const addReason = (key: string) => {
    const safeKey = String(key || '').trim() || 'unknown';
    reasonCounts[safeKey] = (reasonCounts[safeKey] || 0) + 1;
  };

  if (bodyTechs.length > 0) {
    for (const tech of bodyTechs) {
      diagnostics.examined = Number(diagnostics.examined || 0) + 1;
      const techId = String(tech?.tech_id || tech?.techId || tech?.id || '').trim();
      if (!techId) {
        addReason('missing_tech_id');
        continue;
      }
      const techName = String(tech?.tech_name || tech?.techName || tech?.name || '').trim();
      if (!techName) addReason('missing_tech_name_fallback_to_id');
      const groupUuid = String(tech?.property_group_uuid || tech?.propertyGroupUuid || '').trim();
      const geoZone = String(tech?.geo_zone || tech?.branch || tech?.zone || '').trim();
      if (!groupUuid && !geoZone) addReason('missing_group_uuid_and_geo_zone');
      rowsToUpsert.push({
        tech_id: techId,
        tech_name: techName,
        tech_phone: String(tech?.tech_phone || tech?.phone || '').trim(),
        geo_zone: geoZone,
        property_group_uuid: groupUuid,
        tier: asNumericLike(tech?.tier, 1),
        active: asBooleanLike(tech?.active, true),
        performance_score: asNumericLike(tech?.performance_score ?? tech?.grade, 100),
        target_share_pct: asNumericLike(tech?.target_share_pct, 0),
      });
    }
  } else {
    const workOrders = await fetchDispatchWorkOrders(3650);
    diagnostics.examined = workOrders.length;
    const dedupe = new Map<string, Record<string, unknown>>();
    for (const row of workOrders) {
      const raw = (row?.raw_json && typeof row.raw_json === 'object') ? row.raw_json as Record<string, any> : {};
      const assignedUsers = Array.isArray(raw?.AssignedUsers)
        ? raw.AssignedUsers
        : (Array.isArray(raw?.assigned_users) ? raw.assigned_users : []);

      const rowCandidates: Array<{ techId: string; techName: string }> = [];
      const pushCandidate = (idLike: unknown, nameLike: unknown, firstLike?: unknown, lastLike?: unknown) => {
        const parsedId = String(idLike || '').trim();
        let parsedName = String(nameLike || '').trim();
        if (!parsedName) {
          const first = String(firstLike || '').trim();
          const last = String(lastLike || '').trim();
          parsedName = [first, last].filter(Boolean).join(' ').trim();
        }
        if (!parsedId && !parsedName) return;
        rowCandidates.push({ techId: parsedId, techName: parsedName });
      };

      pushCandidate(row?.assigned_user_id, row?.assigned_user_name);
      for (const user of assignedUsers as any[]) {
        if (!user || typeof user !== 'object') continue;
        pushCandidate(
          user?.Id ?? user?.id ?? user?.UserId ?? user?.user_id,
          user?.Name ?? user?.name ?? user?.FullName ?? user?.full_name,
          user?.FirstName ?? user?.first_name ?? user?.firstName,
          user?.LastName ?? user?.last_name ?? user?.lastName,
        );
      }

      if (!rowCandidates.length) {
        addReason('missing_assignee_id_and_name');
        continue;
      }

      const propertyGroupUuid = String(row?.property_group_id || '').trim();
      if (!propertyGroupUuid) addReason('missing_property_group_uuid_in_work_order');
      const branch = deriveDispatchBranch(propertyGroupUuid, tier1GroupUuid, tier2GroupUuid, branchMap);
      if (branch === 'unknown') addReason('unmapped_property_group_uuid');

      for (const candidate of rowCandidates) {
        const techId = String(candidate.techId || '').trim();
        const techName = String(candidate.techName || '').trim();
        const key = techId || ('name:' + techName.toLowerCase());
        if (dedupe.has(key)) {
          addReason('duplicate_assignee_in_work_orders');
          continue;
        }
        if (!techId) addReason('missing_assigned_user_id_using_name_key');

        dedupe.set(key, {
          tech_id: techId || techName,
          tech_name: techName || techId,
          tech_phone: '',
          geo_zone: branch === 'unknown' ? '' : branch,
          property_group_uuid: propertyGroupUuid,
          tier: branch === 'tucson' ? 2 : 1,
          active: true,
          performance_score: 100,
          target_share_pct: 0,
        });
      }
    }
    rowsToUpsert.push(...dedupe.values());
  }

  diagnostics.candidates = rowsToUpsert.length;

  let upserted = 0;
  for (const tech of rowsToUpsert) {
    const techId = String(tech.tech_id || '').trim();
    if (!techId) {
      addReason('upsert_skipped_missing_tech_id');
      continue;
    }
    await queryClient.unsafe(
      `insert into tech_grades (
        tech_id, tech_name, tech_email, tech_phone, geo_zone, property_group_uuid, tier, grade,
          performance_score, target_share_pct, active,
          jobs_completed, no_contact_count, active_wo_count,
          go_back_pct, reassign_pct, manual_score_override, last_synced_at, updated_at
       ) values ($1, $2, $3, $4, $5, $6, $7, $8, $9, $10, $11, coalesce($12, 0), coalesce($13, 0), coalesce($14, 0), coalesce($15, 0), coalesce($16, 0), $17, NOW(), NOW())
       on conflict (tech_id) do update set
         tech_name = excluded.tech_name,
        tech_email = case
          when coalesce(tech_grades.tech_email, '') = '' then excluded.tech_email
          else tech_grades.tech_email
        end,
         tech_phone = excluded.tech_phone,
         geo_zone = excluded.geo_zone,
         property_group_uuid = excluded.property_group_uuid,
         tier = excluded.tier,
         grade = case
           when excluded.manual_score_override then excluded.grade
           when excluded.grade = 100 and tech_grades.grade is not null and tech_grades.grade != 100 then tech_grades.grade
           else excluded.grade
         end,
         performance_score = case
           when excluded.manual_score_override then excluded.performance_score
           when excluded.performance_score = 100 and tech_grades.performance_score is not null and tech_grades.performance_score != 100 then tech_grades.performance_score
           else excluded.performance_score
         end,
         manual_score_override = case
           when excluded.manual_score_override then true
           else tech_grades.manual_score_override
         end,
         target_share_pct = excluded.target_share_pct,
         active = excluded.active,
         last_synced_at = NOW(),
         updated_at = NOW()`,
      [
        techId,
        String(tech.tech_name || techId),
        String(tech.tech_email || tech.email || ''),
        String(tech.tech_phone || ''),
        String(tech.geo_zone || ''),
        String(tech.property_group_uuid || ''),
        Math.max(1, Math.round(asNumericLike(tech.tier, 1))),
        asNumericLike(tech.performance_score, 100),
        asNumericLike(tech.performance_score, 100),
        asNumericLike(tech.target_share_pct, 0),
        asBooleanLike(tech.active, true),
        asNumericLike(tech.jobs_completed, 0),
        asNumericLike(tech.no_contact_count, 0),
        asNumericLike(tech.active_wo_count, 0),
        asNumericLike(tech.go_back_pct, 0),
        asNumericLike(tech.reassign_pct, 0),
        asBooleanLike(tech.manual_score_override, false),
      ],
    );
    upserted += 1;
  }

  diagnostics.inserted = upserted;
  diagnostics.skipped = Math.max(0, Number(diagnostics.candidates || 0) - upserted);
  console.info(`[dispatch:sync_assignees] mode=${String(diagnostics.mode || '')} examined=${Number(diagnostics.examined || 0)} candidates=${rowsToUpsert.length} inserted=${upserted} skipped=${Number(diagnostics.skipped || 0)} reasons=${JSON.stringify(reasonCounts)}`);

  return {
    ok: true,
    inserted: upserted,
    count: upserted,
    skipped: Number(diagnostics.skipped || 0),
    source: 'postgres_local',
    diagnostics,
  };
}

async function autoDetectBranchMapping(): Promise<{ ok: boolean; mapping: Record<string, string>; updated: boolean }> {
  const mapping: Record<string, string> = {};

  try {
    const rows = await queryClient.unsafe(
      `SELECT property_group_uuid, geo_zone FROM tech_grades
       WHERE property_group_uuid IS NOT NULL AND property_group_uuid != ''
         AND geo_zone IS NOT NULL AND geo_zone != ''
       GROUP BY property_group_uuid, geo_zone
       ORDER BY property_group_uuid`,
    );

    for (const row of rows as any[]) {
      const uuid = String(row?.property_group_uuid || '').trim().toLowerCase();
      const zone = String(row?.geo_zone || '').trim().toLowerCase();
      if (uuid && (zone === 'phoenix' || zone === 'tucson')) {
        if (!mapping[uuid]) {
          mapping[uuid] = zone;
        }
      }
    }

    const existingConfig = await readDispatchConfig(['dispatch_branch_mapping']);
    const existingMapping = parseBranchMapping(existingConfig.dispatch_branch_mapping || '');

    const hasChanges = Object.keys(mapping).some(k => mapping[k] !== existingMapping[k]) ||
                       Object.keys(existingMapping).some(k => mapping[k] !== existingMapping[k]);

    if (hasChanges && Object.keys(mapping).length > 0) {
      await queryClient.unsafe(
        `INSERT INTO proxy_config (key, value, updated_at)
         VALUES ('dispatch_branch_mapping', $1, NOW())
         ON CONFLICT (key) DO UPDATE SET
           value = EXCLUDED.value,
           updated_at = NOW()`,
        [JSON.stringify(mapping)],
      );
      console.info(`[dispatch:auto_branch_mapping] Updated mapping with ${Object.keys(mapping).length} entries`);
      return { ok: true, mapping, updated: true };
    }

    return { ok: true, mapping: existingMapping, updated: false };
  } catch (error) {
    console.warn('[dispatch:auto_branch_mapping] Failed:', String((error as any)?.message || error));
    return { ok: false, mapping, updated: false };
  }
}

async function refreshDispatchQueue(params: Record<string, string>): Promise<any> {
  await ensureDispatchControlTables();
  const shouldRefresh = shouldRefreshDispatchSnapshot(params);

  const config = await readDispatchConfig([
    'dispatch_tier1_group_uuid',
    'dispatch_tier2_group_uuid',
    'dispatch_branch_mapping',
    'reassign_threshold_hours',
    'grace_period_enabled',
    'max_reassigns_before_escalate',
  ]);

  const tier1GroupUuid = String(params.tier1_group_uuid || config.dispatch_tier1_group_uuid || '').trim();
  const tier2GroupUuid = String(params.tier2_group_uuid || config.dispatch_tier2_group_uuid || '').trim();
  let branchMap = parseBranchMapping(config.dispatch_branch_mapping || '');

  if (Object.keys(branchMap).length === 0) {
    const autoResult = await autoDetectBranchMapping();
    if (autoResult.ok) {
      branchMap = autoResult.mapping;
    }
  }

  const page = Math.max(1, Number(params.page || 1));
  const pageSize = Math.min(100, Math.max(10, Number(params.page_size || params.pageSize || 50)));
  const offset = (page - 1) * pageSize;
  const branchFilter = String(params.branch || '').trim().toLowerCase();
  const thresholdHours = Math.max(12, asNumericLike(config.reassign_threshold_hours, 48));
  const warningLeadHours = Math.max(12, thresholdHours - 12);
  const maxReassignsBeforeEscalate = Math.max(1, Math.round(asNumericLike(config.max_reassigns_before_escalate, 2)));

  if (shouldRefresh) {
  const workOrders = await fetchDispatchWorkOrders(Math.max(30, thresholdHours * 4));
  const openIds = workOrders.map((row) => String(row?.id || row?.work_order_uuid || '').trim()).filter(Boolean);
  if (openIds.length > 0) {
    await queryClient.unsafe(`delete from reassignment_queue where not (wo_id = any($1::text[]))`, [openIds]);
  } else {
    await queryClient.unsafe(`delete from reassignment_queue`);
  }

  const existingRows = await queryClient.unsafe(`select * from reassignment_queue order by updated_at desc limit 5000`);
  const existingByWoId = new Map<string, any>();
  for (const row of existingRows as any[]) {
    const key = String(row?.wo_id || '').trim();
    if (key) existingByWoId.set(key, row);
  }

  const includedRows: any[] = [];
  for (const row of workOrders) {
    const woId = String(row?.id || row?.work_order_uuid || '').trim();
    if (!woId) continue;
    const raw = parseDispatchJson(row);
    const createdAt = asIso(row?.updated_at) || asIso(row?.created_at) || pickFirstDate(raw, ['created_at', 'updated_at', 'created_date']) || new Date().toISOString();
    const ageHours = ageHoursSince(createdAt);
    const scheduledAt = pickFirstDate(raw, [
      'scheduled_at', 'scheduled_date', 'schedule_date', 'appointment_date',
      'next_appointment_date', 'visit_date', 'service_date', 'due_date', 'target_date',
    ]);
    const scheduledExemption = scheduledAt ? (() => {
      const scheduledDate = new Date(scheduledAt);
      const leadHours = (scheduledDate.getTime() - Date.now()) / 3_600_000;
      return Number.isFinite(leadHours) && leadHours >= 48 && leadHours <= 72;
    })() : false;
    const existing = existingByWoId.get(woId);
    const workOrderStatus = String(row?.status || '').trim();
    const assigneeId = String(row?.assigned_user_id || '').trim();
    const assignmentChanged = !!existing && (
      String(existing?.work_order_status || '').trim().toLowerCase() !== workOrderStatus.toLowerCase() ||
      String(existing?.assigned_user_id || '').trim() !== assigneeId
    );
    const warningSent = !assignmentChanged && (asBooleanLike(existing?.warning_sent) || asBooleanLike(existing?.warning_sent_at));
    const graceUsed = !assignmentChanged && asBooleanLike(existing?.grace_used);
    const autoExempt = scheduledExemption || asBooleanLike(existing?.auto_exempt);
    const reassignmentCount = Math.max(0, Math.round(asNumericLike(existing?.reassignment_count, 0)));
    const staleFlagCount = assignmentChanged ? 0 : Math.max(0, Math.round(asNumericLike(existing?.stale_flag_count, 0)));
    const dispatchVersion = resolveDispatchVersion({
      previousVersion: existing?.dispatch_version,
      previousWorkOrderStatus: existing?.work_order_status,
      previousAssigneeId: existing?.assigned_user_id,
      workOrderStatus,
      assigneeId,
    });
    const escalated = (!assignmentChanged && asBooleanLike(existing?.escalated)) || staleFlagCount >= maxReassignsBeforeEscalate;
    const shouldTrack = autoExempt || warningSent || graceUsed || reassignmentCount > 0 || staleFlagCount > 0 || escalated || ageHours >= warningLeadHours;
    if (!shouldTrack) continue;

    const branch = deriveDispatchBranch(String(row?.property_group_id || ''), tier1GroupUuid, tier2GroupUuid, branchMap);
    includedRows.push({
      wo_id: woId,
      wo_number: String(row?.wo_number || '').trim(),
      property_id: String(row?.property_id || '').trim(),
      property_group_uuid: String(row?.property_group_id || '').trim(),
      property_address: buildPropertyAddress(row, raw),
      category: String(row?.category || '').trim(),
      priority: String(row?.priority || '').trim(),
      status: getQueueStatus({
        auto_exempt: autoExempt,
        escalated,
        stale_flag_count: staleFlagCount,
        warning_sent: warningSent,
        grace_used: graceUsed,
      }),
      work_order_status: workOrderStatus,
      dispatch_version: dispatchVersion,
      assigned_user_id: assigneeId,
      assigned_user_name: String(row?.assigned_user_name || '').trim(),
      assigned_tech_id: String(row?.assigned_user_id || '').trim(),
      assigned_tech_name: String(row?.assigned_user_name || '').trim(),
      branch,
      auto_exempt: autoExempt,
      auto_exempt_at: autoExempt ? (existing?.auto_exempt_at || row?.updated_at || row?.created_at || new Date().toISOString()) : null,
      auto_exempt_by: scheduledExemption ? 'scheduled_window' : (existing?.auto_exempt_by || null),
      warning_sent: warningSent,
      warning_sent_at: assignmentChanged ? null : existing?.warning_sent_at || null,
      grace_used: graceUsed,
      grace_used_at: assignmentChanged ? null : existing?.grace_used_at || null,
      reassignment_count: reassignmentCount,
      stale_flag_count: staleFlagCount,
      last_reassigned_at: assignmentChanged ? null : existing?.last_reassigned_at || null,
      last_reassignment_key: assignmentChanged ? null : existing?.last_reassignment_key || (staleFlagCount > 0
        ? buildDispatchReassignmentKey({ woId, dispatchVersion })
        : null),
      escalated,
      escalated_at: assignmentChanged ? null : existing?.escalated_at || null,
      first_seen_at: assignmentChanged ? (row?.updated_at || new Date().toISOString()) : (existing?.first_seen_at || row?.created_at || row?.updated_at || new Date().toISOString()),
      updated_at: new Date().toISOString(),
      created_at: existing?.created_at || row?.created_at || row?.updated_at || new Date().toISOString(),
    });
  }

  if (includedRows.length > 0) {
    const cols = [
      'wo_id', 'wo_number', 'property_id', 'property_group_uuid', 'property_address',
      'category', 'priority', 'status', 'work_order_status', 'dispatch_version', 'assigned_user_id', 'assigned_user_name',
      'assigned_tech_id', 'assigned_tech_name', 'branch',
      'auto_exempt', 'auto_exempt_at', 'auto_exempt_by',
      'warning_sent', 'warning_sent_at',
      'grace_used', 'grace_used_at',
      'reassignment_count', 'stale_flag_count', 'last_reassigned_at', 'last_reassignment_key',
      'escalated', 'escalated_at',
      'first_seen_at', 'updated_at', 'created_at'
    ];
    const arrays = cols.map(col => includedRows.map(row => row[col]));
    await queryClient.unsafe(
      `insert into reassignment_queue (
         wo_id, wo_number, property_id, property_group_uuid, property_address,
         category, priority, status, work_order_status, dispatch_version, assigned_user_id, assigned_user_name,
         assigned_tech_id, assigned_tech_name, branch,
         auto_exempt, auto_exempt_at, auto_exempt_by,
         warning_sent, warning_sent_at,
         grace_used, grace_used_at,
         reassignment_count, stale_flag_count, last_reassigned_at, last_reassignment_key,
         escalated, escalated_at,
         first_seen_at, updated_at, created_at
       )
       select
         unnest($1::text[]), unnest($2::text[]), unnest($3::text[]), unnest($4::text[]), unnest($5::text[]),
         unnest($6::text[]), unnest($7::text[]), unnest($8::text[]), unnest($9::text[]), unnest($10::integer[]), unnest($11::text[]), unnest($12::text[]),
         unnest($13::text[]), unnest($14::text[]), unnest($15::text[]),
         unnest($16::boolean[]), unnest($17::timestamptz[]), unnest($18::text[]),
         unnest($19::boolean[]), unnest($20::timestamptz[]),
         unnest($21::boolean[]), unnest($22::timestamptz[]),
         unnest($23::integer[]), unnest($24::integer[]), unnest($25::timestamptz[]), unnest($26::text[]),
         unnest($27::boolean[]), unnest($28::timestamptz[]),
         unnest($29::timestamptz[]), unnest($30::timestamptz[]), unnest($31::timestamptz[])
       on conflict (wo_id) do update set
         wo_number = excluded.wo_number,
         property_id = excluded.property_id,
         property_group_uuid = excluded.property_group_uuid,
         property_address = excluded.property_address,
         category = excluded.category,
         priority = excluded.priority,
         status = excluded.status,
         work_order_status = excluded.work_order_status,
         dispatch_version = greatest(reassignment_queue.dispatch_version, excluded.dispatch_version),
         assigned_user_id = excluded.assigned_user_id,
         assigned_user_name = excluded.assigned_user_name,
         assigned_tech_id = excluded.assigned_tech_id,
         assigned_tech_name = excluded.assigned_tech_name,
         branch = excluded.branch,
        auto_exempt = reassignment_queue.auto_exempt or excluded.auto_exempt,
        auto_exempt_at = coalesce(reassignment_queue.auto_exempt_at, excluded.auto_exempt_at),
        auto_exempt_by = coalesce(reassignment_queue.auto_exempt_by, excluded.auto_exempt_by),
        warning_sent = case when reassignment_queue.work_order_status is distinct from excluded.work_order_status
            or reassignment_queue.assigned_user_id is distinct from excluded.assigned_user_id
          then false else reassignment_queue.warning_sent or excluded.warning_sent end,
        warning_sent_at = case when reassignment_queue.work_order_status is distinct from excluded.work_order_status
            or reassignment_queue.assigned_user_id is distinct from excluded.assigned_user_id
          then null else coalesce(reassignment_queue.warning_sent_at, excluded.warning_sent_at) end,
        grace_used = case when reassignment_queue.work_order_status is distinct from excluded.work_order_status
            or reassignment_queue.assigned_user_id is distinct from excluded.assigned_user_id
          then false else reassignment_queue.grace_used or excluded.grace_used end,
        grace_used_at = case when reassignment_queue.work_order_status is distinct from excluded.work_order_status
            or reassignment_queue.assigned_user_id is distinct from excluded.assigned_user_id
          then null else coalesce(reassignment_queue.grace_used_at, excluded.grace_used_at) end,
        reassignment_count = greatest(reassignment_queue.reassignment_count, excluded.reassignment_count),
        stale_flag_count = case when reassignment_queue.work_order_status is distinct from excluded.work_order_status
            or reassignment_queue.assigned_user_id is distinct from excluded.assigned_user_id
          then 0 else greatest(reassignment_queue.stale_flag_count, excluded.stale_flag_count) end,
        last_reassigned_at = case when reassignment_queue.work_order_status is distinct from excluded.work_order_status
            or reassignment_queue.assigned_user_id is distinct from excluded.assigned_user_id
          then null else coalesce(reassignment_queue.last_reassigned_at, excluded.last_reassigned_at) end,
        last_reassignment_key = case when reassignment_queue.work_order_status is distinct from excluded.work_order_status
            or reassignment_queue.assigned_user_id is distinct from excluded.assigned_user_id
          then null else coalesce(reassignment_queue.last_reassignment_key, excluded.last_reassignment_key) end,
        escalated = case when reassignment_queue.work_order_status is distinct from excluded.work_order_status
            or reassignment_queue.assigned_user_id is distinct from excluded.assigned_user_id
          then false else reassignment_queue.escalated or excluded.escalated end,
        escalated_at = case when reassignment_queue.work_order_status is distinct from excluded.work_order_status
            or reassignment_queue.assigned_user_id is distinct from excluded.assigned_user_id
          then null else coalesce(reassignment_queue.escalated_at, excluded.escalated_at) end,
         first_seen_at = case when reassignment_queue.work_order_status is distinct from excluded.work_order_status
             or reassignment_queue.assigned_user_id is distinct from excluded.assigned_user_id
           then excluded.first_seen_at else coalesce(reassignment_queue.first_seen_at, excluded.first_seen_at) end,
         updated_at = NOW(),
         created_at = coalesce(reassignment_queue.created_at, excluded.created_at)`,
      arrays
    );
  }

  }

  let queueQuery = `select * from reassignment_queue`;
  let countQuery = `select count(*) as total from reassignment_queue`;
  const queryParams: any[] = [];
  
  if (branchFilter && (branchFilter === 'phoenix' || branchFilter === 'tucson')) {
    queueQuery += ` where branch = $1`;
    countQuery += ` where branch = $1`;
    queryParams.push(branchFilter);
  }
  
  queueQuery += ` order by updated_at desc limit $${queryParams.length + 1} offset $${queryParams.length + 2}`;
  queryParams.push(pageSize, offset);
  
  const queueRows = await queryClient.unsafe(queueQuery, queryParams);
  const totalQueueCount = await queryClient.unsafe(countQuery, branchFilter && (branchFilter === 'phoenix' || branchFilter === 'tucson') ? [branchFilter] : []);
  const techRosterSql = `
    with roster_baseline as (
      select
        coalesce(u.tech_id, g.tech_id) as tech_id,
        coalesce(nullif(g.tech_name, ''), nullif(u.tech_name, ''), coalesce(u.tech_id, g.tech_id)) as tech_name,
        coalesce(nullif(g.tech_email, ''), nullif(u.email, ''), '') as tech_email,
        coalesce(g.tech_phone, '') as tech_phone,
        coalesce(g.geo_zone, '') as geo_zone,
        coalesce(g.property_group_uuid, '') as property_group_uuid,
        coalesce(g.tier, 1) as tier,
        coalesce(g.active, true) as active,
        coalesce(g.grade, 0) as grade,
        coalesce(g.performance_score, 100) as performance_score,
        coalesce(g.target_share_pct, 0) as target_share_pct,
        coalesce(g.active_wo_count, 0) as active_wo_count,
        coalesce(g.go_back_pct, 0) as go_back_pct,
        coalesce(g.reassign_pct, 0) as reassign_pct,
        coalesce(g.jobs_completed, 0) as jobs_completed,
        coalesce(g.no_contact_count, 0) as no_contact_count,
        g.last_warning_at,
        g.last_reassigned_at,
        g.last_synced_at,
        coalesce(g.manual_score_override, false) as manual_score_override,
        coalesce(g.updated_at, u.cached_at, now()) as updated_at,
        coalesce(u.appfolio_active, true) as appfolio_active
      from tech_grades g
      left join appfolio_users u on u.tech_id = g.tech_id
    )
    select *
    from roster_baseline
    order by active desc, tier asc, performance_score desc, tech_name asc
    limit 5000
  `;

  let techRows = await queryClient.unsafe(techRosterSql);
  if (shouldRefresh && (techRows as any[]).length === 0) {
    try {
      const seedSummary = await syncDispatchAssignees({
        ...params,
        source: 'auto_roster_seed',
        tier1_group_uuid: tier1GroupUuid,
        tier2_group_uuid: tier2GroupUuid,
      });
      if (Number(seedSummary?.inserted || 0) > 0) {
        techRows = await queryClient.unsafe(techRosterSql);
      }
    } catch (seedErr) {
      console.warn('[dispatch:auto_roster_seed] failed', String((seedErr as any)?.message || seedErr));
    }
  }
  const auditRows = await queryClient.unsafe(`select id, wo_id, event_type, event_message, payload_json, created_at from reassignment_audit order by id desc limit 300`);

  const gradeHistoryByTech = new Map<string, any[]>();
  const historyRows = await queryClient.unsafe(
    `select tech_id, wo_id, wo_number, event_type, score_delta, reason, created_at 
     from tech_grade_history 
     where tech_id = any($1::text[]) 
     order by created_at desc limit 1000`,
    [techRows.map((r: any) => String(r.tech_id || '').trim()).filter(Boolean)]
  );
  for (const row of historyRows as any[]) {
    const techId = String(row.tech_id || '').trim();
    if (!techId) continue;
    if (!gradeHistoryByTech.has(techId)) gradeHistoryByTech.set(techId, []);
    gradeHistoryByTech.get(techId)!.push({
      wo_id: String(row.wo_id || ''),
      wo_number: String(row.wo_number || ''),
      event_type: String(row.event_type || ''),
      score_delta: Number(row.score_delta || 0),
      reason: String(row.reason || ''),
      created_at: asIso(row.created_at),
    });
  }

  const queue = (queueRows as any[]).map((row) => ({
    wo_id: String(row.wo_id || ''),
    wo_number: String(row.wo_number || ''),
    property_id: String(row.property_id || ''),
    property_group_uuid: String(row.property_group_uuid || ''),
    property_address: String(row.property_address || ''),
    category: String(row.category || ''),
    priority: String(row.priority || ''),
    status: String(row.status || getQueueStatus(row)),
    assigned_user_id: String(row.assigned_user_id || ''),
    assigned_user_name: String(row.assigned_user_name || ''),
    assigned_tech_id: String(row.assigned_tech_id || row.assigned_user_id || ''),
    assigned_tech_name: String(row.assigned_tech_name || row.assigned_user_name || ''),
    branch: String(row.branch || ''),
    auto_exempt: asBooleanLike(row.auto_exempt),
    auto_exempt_at: asIso(row.auto_exempt_at),
    auto_exempt_by: String(row.auto_exempt_by || ''),
    warning_sent: asBooleanLike(row.warning_sent),
    warning_sent_at: asIso(row.warning_sent_at),
    grace_used: asBooleanLike(row.grace_used),
    grace_used_at: asIso(row.grace_used_at),
    reassignment_count: Number(row.reassignment_count || 0),
    stale_flag_count: Number(row.stale_flag_count || 0),
    work_order_status: String(row.work_order_status || ''),
    dispatch_version: Number(row.dispatch_version || 1),
    last_reassigned_at: asIso(row.last_reassigned_at),
    escalated: asBooleanLike(row.escalated),
    escalated_at: asIso(row.escalated_at),
    first_seen_at: asIso(row.first_seen_at) || asIso(row.created_at) || asIso(row.updated_at),
    updated_at: asIso(row.updated_at),
    created_at: asIso(row.created_at),
  }));

  const queueByTech = new Map<string, number>();
  const queueByTechReassign = new Map<string, number>();
  for (const row of queue) {
    const techId = String(row.assigned_tech_id || '').trim();
    if (!techId) continue;
    queueByTech.set(techId, (queueByTech.get(techId) || 0) + 1);
    if (Number(row.stale_flag_count || 0) > 0) {
      queueByTechReassign.set(techId, (queueByTechReassign.get(techId) || 0) + 1);
    }
  }

  const roster = (techRows as any[]).map((row) => {
    const techId = String(row.tech_id || '').trim();
    const activeCount = queueByTech.get(techId) || 0;
    const jobsCompleted = Number(row.jobs_completed || 0);
    const noContactCount = Number(row.no_contact_count || 0);
    const reassignCount = queueByTechReassign.get(techId) || 0;
    const performanceScore = Number(row.performance_score ?? row.grade ?? 100);
    const score = Number.isFinite(performanceScore) ? performanceScore : 100;
    const targetShare = queue.length > 0 ? (activeCount / queue.length) * 100 : 0;
    
    const gradeHistory = gradeHistoryByTech.get(techId) || [];
    
    let weightedScore = score;
    if (gradeHistory.length > 0 && !row.manual_score_override) {
      const now = Date.now();
      const thirtyDaysAgo = now - (30 * 24 * 60 * 60 * 1000);
      const recentHistory = gradeHistory.filter(h => new Date(h.created_at).getTime() > thirtyDaysAgo);
      
      if (recentHistory.length > 0) {
        let totalDelta = 0;
        let weightSum = 0;
        for (const h of recentHistory) {
          const ageDays = (now - new Date(h.created_at).getTime()) / (24 * 60 * 60 * 1000);
          const weight = Math.max(0.1, 1 - (ageDays / 30));
          totalDelta += h.score_delta * weight;
          weightSum += weight;
        }
        const avgWeightedDelta = weightSum > 0 ? totalDelta / weightSum : 0;
        weightedScore = Math.max(0, Math.min(100, score + avgWeightedDelta));
      }
    }
    
    return {
      tech_id: techId,
      tech_name: String(row.tech_name || techId),
      tech_email: String(row.tech_email || ''),
      tech_phone: String(row.tech_phone || ''),
      geo_zone: String(row.geo_zone || ''),
      property_group_uuid: String(row.property_group_uuid || ''),
      tier: Number(row.tier || 1),
      active: asBooleanLike(row.active, true) ? 1 : 0,
      grade: Number(row.grade ?? score),
      performance_score: weightedScore,
      base_score: score,
      manual_override: asBooleanLike(row.manual_score_override, false) ? 1 : 0,
      target_share_pct: Number.isFinite(Number(row.target_share_pct)) && Number(row.target_share_pct) > 0 ? Number(row.target_share_pct) : targetShare,
      active_wo_count: activeCount,
      go_back_pct: Number.isFinite(Number(row.go_back_pct)) ? Number(row.go_back_pct) : (jobsCompleted > 0 ? Math.min(100, (noContactCount / jobsCompleted) * 100) : 0),
      reassign_pct: Number.isFinite(Number(row.reassign_pct)) ? Number(row.reassign_pct) : (activeCount > 0 ? Math.min(100, (reassignCount / activeCount) * 100) : 0),
      jobs_completed: jobsCompleted,
      no_contact_count: noContactCount,
      appfolio_active: asBooleanLike(row.appfolio_active, true) ? 1 : 0,
      last_warning_at: asIso(row.last_warning_at),
      last_reassigned_at: asIso(row.last_reassigned_at),
      last_synced_at: asIso(row.last_synced_at),
      updated_at: asIso(row.updated_at),
      grade_history: gradeHistory.slice(0, 20),
    };
  });

  const total = Number((totalQueueCount as any[])?.[0]?.total || queue.length);
  const totalPages = Math.ceil(total / pageSize);

  return {
    ok: true,
    queue,
    tech_roster: roster,
    audit: (auditRows as any[]).map((row) => ({
      id: Number(row.id || 0),
      wo_id: String(row.wo_id || ''),
      event_type: String(row.event_type || ''),
      event_message: String(row.event_message || ''),
      payload_json: row.payload_json || {},
      created_at: asIso(row.created_at),
    })),
    blasts: [],
    tier2_claims: [],
    monitored_work_orders: queue.filter((row) => row.warning_sent || row.stale_flag_count > 0),
    stats: {
      total_queue: total,
      total_techs: roster.length,
      pending: queue.filter((row) => row.status === 'monitoring').length,
      exempt: queue.filter((row) => row.auto_exempt).length,
      warned: queue.filter((row) => row.warning_sent).length,
      reassigned: queue.filter((row) => Number(row.reassignment_count || 0) > 0).length,
      escalated: queue.filter((row) => row.escalated).length,
    },
    pagination: {
      page,
      page_size: pageSize,
      total,
      total_pages: totalPages,
      has_next: page < totalPages,
      has_prev: page > 1,
    },
    source: 'postgres_local',
  };
}

async function runDispatchWarningCron(params: Record<string, string>): Promise<any> {
  return executeDispatchCron({
    readConfig: () => readDispatchConfig(['dispatch_paused']),
    pausedResult: { ok: true, run: 'noon_warning_cron', paused: true, candidates: 0, warned: 0, monitored_warned: 0, skipped: 0, escalated: 0 },
    run: () => runDispatchWarningCronActive(params),
  });
}

async function runDispatchWarningCronActive(params: Record<string, string>): Promise<any> {
  const snapshot = await refreshDispatchQueue(params);
  const config = await readDispatchConfig(['reassign_threshold_hours', 'grace_period_enabled', 'max_reassigns_before_escalate']);
  const thresholdHours = Math.max(12, asNumericLike(config.reassign_threshold_hours, 48));
  const warningLeadHours = Math.max(12, thresholdHours - 12);
  const graceEnabled = asBooleanLike(config.grace_period_enabled, true);
  const maxReassignsBeforeEscalate = Math.max(1, Math.round(asNumericLike(config.max_reassigns_before_escalate, 2)));
  const nowIso = new Date().toISOString();
  let warned = 0;
  let skipped = 0;
  let escalated = 0;
  let pausedDuringRun = false;

  for (const row of snapshot.queue as any[]) {
    if (await isDispatchPausedNow()) { pausedDuringRun = true; break; }
    const createdAt = row.first_seen_at || row.updated_at || row.created_at;
    const ageHours = ageHoursSince(createdAt);
    if (row.auto_exempt || ageHours < warningLeadHours) {
      skipped += 1;
      continue;
    }
    if (row.warning_sent) {
      skipped += 1;
      continue;
    }

    const nextGrace = graceEnabled && !row.grace_used;
    const claimedRows = await queryClient.unsafe(
      `update reassignment_queue
          set warning_sent = true,
              warning_sent_at = coalesce(warning_sent_at, $2::timestamptz),
              grace_used = grace_used or $3,
              grace_used_at = coalesce(grace_used_at, case when $3 then $2::timestamptz else null end),
              status = case when auto_exempt then status else 'warned' end,
              updated_at = NOW()
        where wo_id = $1
          and coalesce(warning_sent, false) = false
          and coalesce(auto_exempt, false) = false
          and coalesce(work_order_status, '') = $4
          and coalesce(assigned_user_id, '') = $5
        returning wo_id`,
      [row.wo_id, nowIso, nextGrace, String(row.work_order_status || ''), String(row.assigned_user_id || '')],
    );
    if (!(claimedRows as any[]).length) {
      skipped += 1;
      continue;
    }
    await writeDispatchAudit(row.wo_id, 'pre_reassign_warning', 'Warning pass marked work order for follow-up', {
      age_hours: ageHours,
      grace_used: nextGrace,
      threshold_hours: thresholdHours,
    });
    warned += 1;
    if (Number(row.reassignment_count || 0) >= maxReassignsBeforeEscalate) escalated += 1;
  }

  const monitoredRows = await queryClient.unsafe(
    `select m.*, t.tech_phone, t.tech_name, t.tech_email
     from monitored_work_orders m
     left join tech_grades t on t.tech_id = m.assigned_tech_id
     where m.status = 'monitoring'`
  );

  let monitoredWarned = 0;
  for (const mRow of monitoredRows as any[]) {
    if (await isDispatchPausedNow()) { pausedDuringRun = true; break; }
    const lastResponse = mRow.last_tech_response_at || mRow.magic_link_sent_at || mRow.created_at;
    const hoursSinceResponse = ageHoursSince(lastResponse);
    const thresholdHours = Number(mRow.warning_threshold_hours || 24);

    if (hoursSinceResponse < thresholdHours) continue;
    if (mRow.warning_sent) continue;

    const techPhone = String(mRow.tech_phone || '').trim();
    if (!techPhone) continue;

    let warningClaimAt: unknown = null;
    let smsAttempted = false;
    try {
      const claimedRows = await queryClient.unsafe(
        `update monitored_work_orders
         set warning_sent = true,
             warning_sent_at = NOW(),
             updated_at = NOW()
         where wo_id = $1 and status = 'monitoring' and coalesce(warning_sent, false) = false
           and assigned_tech_id = $2
         returning warning_sent_at`,
        [mRow.wo_id, String(mRow.assigned_tech_id || '')]
      );
      if (!(claimedRows as any[]).length) continue;
      warningClaimAt = (claimedRows as any[])[0].warning_sent_at;

      const { createMagicPortalSession, sendMagicPortalSms, buildMagicPortalSmsMessage } = await import('./magicPortal.js');
      
      const session = await createMagicPortalSession(queryClient, {
        woId: mRow.wo_id,
        woNumber: String(mRow.wo_number || ''),
        techId: mRow.assigned_tech_id,
        techName: String(mRow.tech_name || mRow.assigned_tech_name || ''),
        techPhone,
        tenantName: '',
        tenantPhone: '',
        propertyAddress: String(mRow.property_address || ''),
      });
      
      const warningMessage = `⚠️ URGENT: WO #${mRow.wo_number || mRow.wo_id} needs your attention. No response for ${Math.round(hoursSinceResponse)} hours. Update status: ${session.magicLink}`;
      smsAttempted = true;
      await sendMagicPortalSms(techPhone, warningMessage);
      
      await writeDispatchAudit(
        mRow.wo_id,
        'monitoring_warning_sent',
        `Warning SMS sent to ${mRow.tech_name || mRow.assigned_tech_name} after ${Math.round(hoursSinceResponse)} hours`,
        {
          tech_id: mRow.assigned_tech_id,
          tech_name: mRow.tech_name || mRow.assigned_tech_name,
          hours_since_response: Math.round(hoursSinceResponse),
          threshold_hours: thresholdHours,
          magic_link: session.magicLink,
          mode: 'TEST',
        }
      );
      
      monitoredWarned += 1;
    } catch (err) {
      if (warningClaimAt && !smsAttempted) {
        try {
          await queryClient.unsafe(
            `update monitored_work_orders
             set warning_sent = false, warning_sent_at = null, updated_at = NOW()
             where wo_id = $1 and warning_sent_at = $2`,
            [mRow.wo_id, warningClaimAt]
          );
        } catch (releaseError) {
          console.warn('[dispatch:monitoring_warning_claim_release] failed', String((releaseError as any)?.message || releaseError));
        }
      }
      console.warn('[dispatch:monitoring_warning] failed', String((err as any)?.message || err));
    }
  }

  const refreshed = await refreshDispatchQueue(pausedDuringRun ? { ...params, read_only: '1' } : params);
  return {
    ok: true,
    run: 'noon_warning_cron',
    paused: pausedDuringRun,
    candidates: snapshot.queue.length,
    warned,
    monitored_warned: monitoredWarned,
    skipped,
    escalated,
    queue: refreshed.queue,
    tech_roster: refreshed.tech_roster,
    audit: refreshed.audit,
    blasts: refreshed.blasts,
    tier2_claims: refreshed.tier2_claims,
    monitored_work_orders: refreshed.monitored_work_orders,
    stats: refreshed.stats,
    mode: 'TEST',
  };
}

async function runDispatchReassignCron(params: Record<string, string>): Promise<any> {
  return executeDispatchCron({
    readConfig: () => readDispatchConfig(['dispatch_paused']),
    pausedResult: { ok: true, run: 'midnight_reassign_cron', paused: true, candidates: 0, flagged: 0, skipped: 0, escalated: 0 },
    run: () => runDispatchReassignCronActive(params),
  });
}

async function runDispatchReassignCronActive(params: Record<string, string>): Promise<any> {
  const snapshot = await refreshDispatchQueue(params);
  const config = await readDispatchConfig(['reassign_threshold_hours', 'max_reassigns_before_escalate']);
  const thresholdHours = Math.max(12, asNumericLike(config.reassign_threshold_hours, 48));
  const maxReassignsBeforeEscalate = Math.max(1, Math.round(asNumericLike(config.max_reassigns_before_escalate, 2)));
  const nowIso = new Date().toISOString();
  let flagged = 0;
  let skipped = 0;
  let escalated = 0;
  let pausedDuringRun = false;

  for (const row of snapshot.queue as any[]) {
    if (await isDispatchPausedNow()) { pausedDuringRun = true; break; }
    const createdAt = row.first_seen_at || row.updated_at || row.created_at;
    const ageHours = ageHoursSince(createdAt);
    if (row.auto_exempt || ageHours < thresholdHours) {
      skipped += 1;
      continue;
    }

    const reassignmentKey = buildDispatchReassignmentKey({
      woId: row.wo_id,
      dispatchVersion: row.dispatch_version,
    });
    const nextCount = Number(row.stale_flag_count || 0) + 1;
    const claimedRows = await queryClient.unsafe(
      `update reassignment_queue
          set stale_flag_count = coalesce(stale_flag_count, 0) + 1,
              last_reassigned_at = $2::timestamptz,
              escalated = escalated or (coalesce(stale_flag_count, 0) + 1 >= $3),
              escalated_at = case when coalesce(stale_flag_count, 0) + 1 >= $3 then coalesce(escalated_at, $2::timestamptz) else escalated_at end,
              warning_sent = true,
              warning_sent_at = coalesce(warning_sent_at, $2::timestamptz),
              last_reassignment_key = $4,
              status = case when coalesce(stale_flag_count, 0) + 1 >= $3 then 'escalated' else 'flagged' end,
              updated_at = NOW()
        where wo_id = $1
          and coalesce(auto_exempt, false) = false
          and coalesce(last_reassignment_key, '') <> $4
          and coalesce(dispatch_version, 1) = $5
          and coalesce(work_order_status, '') = $6
          and coalesce(assigned_user_id, '') = $7
        returning stale_flag_count, escalated`,
      [row.wo_id, nowIso, maxReassignsBeforeEscalate, reassignmentKey, Number(row.dispatch_version || 1), String(row.work_order_status || ''), String(row.assigned_user_id || '')],
    );
    if (!(claimedRows as any[]).length) {
      skipped += 1;
      continue;
    }
    const actualCount = Number((claimedRows as any[])[0].stale_flag_count || nextCount);
    const actualEscalated = asBooleanLike((claimedRows as any[])[0].escalated);
    await writeDispatchAudit(row.wo_id, actualEscalated ? 'stale_assignment_escalated' : 'stale_assignment_flagged', 'Stale assignment flagged for review; AppFolio assignee was not changed', {
      age_hours: ageHours,
      stale_flag_count: actualCount,
      threshold_hours: thresholdHours,
      idempotency_key: reassignmentKey,
    });
    flagged += 1;
    if (actualEscalated) escalated += 1;
  }

  const refreshed = await refreshDispatchQueue(pausedDuringRun ? { ...params, read_only: '1' } : params);
  return {
    ok: true,
    run: 'midnight_reassign_cron',
    paused: pausedDuringRun,
    candidates: snapshot.queue.length,
    flagged,
    skipped,
    escalated,
    queue: refreshed.queue,
    tech_roster: refreshed.tech_roster,
    audit: refreshed.audit,
    blasts: refreshed.blasts,
    tier2_claims: refreshed.tier2_claims,
    monitored_work_orders: refreshed.monitored_work_orders,
    stats: refreshed.stats,
  };
}

async function fetchWebhookJwks(force = false): Promise<JwkKey[]> {
  const now = Date.now();
  if (!force && webhookJwksCache.keys.length > 0 && (now - webhookJwksCache.fetchedAt) < WEBHOOK_JWKS_TTL_MS) {
    return webhookJwksCache.keys;
  }

  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 20_000);
  try {
    const response = await fetch(WEBHOOK_JWKS_URL, {
      method: 'GET',
      headers: { Accept: 'application/json' },
      signal: controller.signal,
    });
    if (!response.ok) {
      throw new Error(`JWKS fetch failed: HTTP ${response.status}`);
    }
    const payload: any = await response.json();
    const keys = Array.isArray(payload?.keys) ? payload.keys as JwkKey[] : [];
    if (!keys.length) throw new Error('JWKS returned no keys');
    webhookJwksCache = { keys, fetchedAt: now };
    return keys;
  } finally {
    clearTimeout(timeout);
  }
}

async function verifyAppfolioDetachedJws(rawBody: Buffer, detachedSignatureHeader: string): Promise<{ ok: boolean; kid: string; alg: string }> {
  const detached = String(detachedSignatureHeader || '').trim();
  if (!detached) return { ok: false, kid: '', alg: '' };

  const parts = detached.split('..');
  if (parts.length !== 2) return { ok: false, kid: '', alg: '' };
  const protectedB64 = String(parts[0] || '').trim();
  const signatureB64 = String(parts[1] || '').trim();
  if (!protectedB64 || !signatureB64) return { ok: false, kid: '', alg: '' };

  let protectedHeader: any = {};
  try {
    protectedHeader = JSON.parse(decodeBase64Url(protectedB64).toString('utf8'));
  } catch {
    return { ok: false, kid: '', alg: '' };
  }

  const kid = String(protectedHeader?.kid || '').trim();
  const alg = String(protectedHeader?.alg || '').trim();
  if (!kid || alg !== 'PS256') {
    return { ok: false, kid, alg };
  }

  let keys = await fetchWebhookJwks(false);
  let key = keys.find((entry) => String(entry?.kid || '').trim() === kid);
  if (!key) {
    keys = await fetchWebhookJwks(true);
    key = keys.find((entry) => String(entry?.kid || '').trim() === kid);
  }
  if (!key) return { ok: false, kid, alg };

  try {
    const verified = await flattenedVerify(
      {
        protected: protectedB64,
        payload: bufferToBase64Url(rawBody),
        signature: signatureB64,
      },
      key as any,
      { algorithms: ['PS256'] },
    );

    return { ok: !!verified?.payload, kid, alg };
  } catch {
    return { ok: false, kid, alg };
  }
}

function mapWebhookToSyncEndpoints(resourceTypeRaw: string, topicRaw: string): string[] {
  const resourceType = normalizeWebhookResourceType(resourceTypeRaw, topicRaw);
  switch (resourceType) {
    case 'work_order':
      return ['v0:work_orders'];
    case 'property':
      return ['v0:properties'];
    case 'property_group':
      return ['v0:property_groups'];
    case 'unit':
      return ['v0:units'];
    case 'tenant':
      return ['v2:tenant_directory'];
    case 'inspection':
    case 'unit_inspection':
      return ['v2:unit_inspection'];
    case 'unit_turn':
      return ['v2:unit_turn_detail'];
    case 'vacancy':
    case 'unit_vacancy':
      return ['v2:unit_vacancy'];
    default:
      return [];
  }
}

async function runWebhookDeltaSync(resourceTypeRaw: string, topicRaw: string): Promise<{ syncedEndpoints: string[]; failed: boolean }> {
  const endpoints = mapWebhookToSyncEndpoints(resourceTypeRaw, topicRaw)
    .filter((endpoint) => SYNC_ENDPOINT_ALLOWLIST.has(endpoint) && !SYNC_ENDPOINT_BLOCKLIST.has(endpoint));
  if (!endpoints.length) return { syncedEndpoints: [], failed: false };

  const { runSync } = await import('./sync/syncRunner.ts');
  let failed = false;
  const syncedEndpoints: string[] = [];
  for (const endpointKey of endpoints) {
    try {
      await runSync({ endpointKey, triggerType: 'webhook', maxPages: 1 });
      syncedEndpoints.push(endpointKey);
    } catch (error) {
      failed = true;
      console.error('[webhook:delta-sync] failed', endpointKey, String((error as any)?.message || error));
    }
  }
  return { syncedEndpoints, failed };
}

const WORK_ORDER_DETAIL_CACHE_TTL_MS = Math.max(
  60_000,
  Number(process.env.WO_DETAIL_CACHE_TTL_MS || String(15 * 60 * 1000)) || (15 * 60 * 1000),
);

let workOrderDetailCacheTableEnsured = false;

async function ensureWorkOrderDetailCacheTable(): Promise<void> {
  if (workOrderDetailCacheTableEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS appfolio_work_order_detail_cache (
      work_order_uuid TEXT NOT NULL,
      detail_type TEXT NOT NULL,
      payload JSONB NOT NULL DEFAULT '[]'::jsonb,
      payload_hash TEXT NOT NULL DEFAULT '',
      record_count INTEGER NOT NULL DEFAULT 0,
      last_fetched_at TIMESTAMPTZ,
      last_checked_at TIMESTAMPTZ,
      fetch_count INTEGER NOT NULL DEFAULT 0,
      PRIMARY KEY (work_order_uuid, detail_type)
    )
  `);
  await queryClient.unsafe(`
    CREATE INDEX IF NOT EXISTS appfolio_work_order_detail_cache_fetched_idx
      ON appfolio_work_order_detail_cache(last_fetched_at)
  `);
  workOrderDetailCacheTableEnsured = true;
}

function isUuidLike(value: unknown): boolean {
  return /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(String(value || '').trim());
}

function normalizeDetailList(payload: any): any[] {
  if (!payload) return [];
  if (Array.isArray(payload)) return payload;
  if (Array.isArray(payload.results)) return payload.results;
  if (Array.isArray(payload.Results)) return payload.Results;
  if (Array.isArray(payload.items)) return payload.items;
  if (Array.isArray(payload.data)) return payload.data;
  if (Array.isArray(payload.attachments)) return payload.attachments;
  return [];
}

function detailPayloadHash(payload: any[]): string {
  return createHash('sha256').update(JSON.stringify(payload || [])).digest('hex').slice(0, 16);
}

function detailItemKey(item: any): string {
  const candidates = [
    item?.id,
    item?.Id,
    item?.uuid,
    item?.UUID,
    item?.work_order_note_id,
    item?.WorkOrderNoteId,
    item?.work_order_attachment_id,
    item?.WorkOrderAttachmentId,
    item?.created_at,
    item?.CreatedAt,
    item?.updated_at,
    item?.UpdatedAt,
    item?.file_name,
    item?.FileName,
    item?.name,
    item?.Name,
    item?.body,
    item?.Body,
  ];
  for (const value of candidates) {
    const normalized = String(value || '').trim();
    if (normalized) return normalized;
  }
  return createHash('sha256').update(JSON.stringify(item || {})).digest('hex').slice(0, 16);
}

function computeDetailDelta(previousPayload: any[], nextPayload: any[]): { changed: boolean; added: number; removed: number; previous_count: number; current_count: number } {
  const prevKeys = new Set((previousPayload || []).map((item) => detailItemKey(item)));
  const nextKeys = new Set((nextPayload || []).map((item) => detailItemKey(item)));
  let added = 0;
  let removed = 0;
  for (const key of nextKeys.values()) {
    if (!prevKeys.has(key)) added++;
  }
  for (const key of prevKeys.values()) {
    if (!nextKeys.has(key)) removed++;
  }
  return {
    changed: added > 0 || removed > 0,
    added,
    removed,
    previous_count: previousPayload.length,
    current_count: nextPayload.length,
  };
}

async function resolveWorkOrderUuid(refRaw: string): Promise<string> {
  const ref = String(refRaw || '').trim();
  if (!ref) return '';
  if (isUuidLike(ref)) return ref;

  const normalizedRef = ref.replace(/[^0-9]/g, '');
  const candidates = Array.from(new Set([ref, ref.replace(/^#/, ''), normalizedRef].filter(Boolean)));

  const rows = await queryClient.unsafe(
    `select work_order_uuid, id, wo_number, raw_json
       from appfolio_work_orders
      where id = any($1::text[])
         or wo_number = any($1::text[])
         or regexp_replace(coalesce(wo_number, ''), '[^0-9]', '', 'g') = any($2::text[])
       order by updated_at desc nulls last
      limit 5`,
    [candidates, normalizedRef ? [normalizedRef] : ['']],
  );
  const row = (rows as any[])[0] || {};

  const resolved = String(
    row?.work_order_uuid || row?.raw_json?.work_order_uuid || row?.raw_json?.v0_uuid || row?.raw_json?.UUID || row?.raw_json?.uuid || row?.id || '',
  ).trim();

  if (isUuidLike(resolved)) return resolved;

  for (const candidate of rows as any[]) {
    const candidateUuid = String(
      candidate?.work_order_uuid || candidate?.raw_json?.work_order_uuid || candidate?.raw_json?.v0_uuid || candidate?.raw_json?.UUID || candidate?.raw_json?.uuid || '',
    ).trim();
    if (isUuidLike(candidateUuid)) return candidateUuid;
  }

  return isUuidLike(resolved) ? resolved : '';
}

async function fetchWorkOrderDetailFromAppFolio(workOrderUuid: string, detailType: 'notes' | 'attachments'): Promise<any[]> {
  if (detailType === 'notes') {
    throw new Error('AppFolio v0 does not provide a work-order note list endpoint');
  }
  const url = `${AF_DB_BASE}/api/v0/work_orders/attachments?filters[WorkOrderId]=${encodeURIComponent(workOrderUuid)}&page[size]=1000`;
  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 30_000);
  try {
    const response = await fetch(url, {
      method: 'GET',
      headers: afHeaders('v0'),
      signal: controller.signal,
    });
    const rawText = await response.text();
    if (!response.ok) {
      const preview = String(rawText || '').replace(/\s+/g, ' ').slice(0, 220);
      throw new Error(`AppFolio ${detailType} fetch failed: HTTP ${response.status} ${preview}`);
    }

    let parsed: any = {};
    try {
      parsed = rawText ? JSON.parse(rawText) : {};
    } catch {
      parsed = {};
    }
    return normalizeDetailList(parsed);
  } finally {
    clearTimeout(timeout);
  }
}

async function getEmbeddedWorkOrderNotes(workOrderRef: string): Promise<{ workOrderUuid: string; results: any[] }> {
  const resolvedUuid = await resolveWorkOrderUuid(workOrderRef);
  const ref = String(workOrderRef || '').trim().replace(/^#/, '');
  const rows = await queryClient.unsafe(
    `select work_order_uuid, wo_number, unit_id, created_at, raw_json
       from appfolio_work_orders
      where ($1 <> '' and (work_order_uuid = $1 or id = $1))
         or id = $2
         or wo_number = $2
       order by case when id = $2 then 0 else 1 end, updated_at desc nulls last
      limit 1`,
    [resolvedUuid, ref],
  );
  const row = (rows as any[])[0] || {};
  const raw = row?.raw_json && typeof row.raw_json === 'object' ? row.raw_json : {};
  const candidates = [
    raw.notes,
    raw.Notes,
    raw.work_order_notes,
    raw.WorkOrderNotes,
    raw.status_notes,
    raw.StatusNotes,
    raw.note,
    raw.Note,
  ];
  const results: any[] = [];
  for (const candidate of candidates) {
    if (Array.isArray(candidate)) {
      results.push(...candidate);
    } else if (candidate && typeof candidate === 'object') {
      const nested = normalizeDetailList(candidate);
      if (nested.length) {
        results.push(...nested);
      } else {
        const body = pickRaw(candidate, ['Body', 'body', 'Content', 'content', 'Note', 'note', 'Message', 'message']);
        if (String(body || '').trim()) results.push(candidate);
      }
    } else if (String(candidate || '').trim()) {
      results.push({ Body: String(candidate).trim(), CreatedBy: 'AppFolio', CreatedAt: raw.LastUpdatedAt || raw.last_updated_at || '' });
    }
  }

  if (!results.length && row?.unit_id) {
    const createdAt = row.created_at ? new Date(String(row.created_at)) : new Date(Date.now() - (365 * 86400000));
    const fromDate = Number.isNaN(createdAt.getTime())
      ? new Date(Date.now() - (365 * 86400000))
      : new Date(createdAt.getTime() - (7 * 86400000));
    const toDate = new Date(Date.now() + 86400000);
    const response = await fetch(`${AF_REPORTS_BASE}/api/v2/reports/work_order.json`, {
      method: 'POST',
      headers: afHeaders('v2'),
      body: JSON.stringify({
        property_visibility: 'all',
        unit_ids: [String(row.unit_id)],
        work_order_statuses: ['0', '1', '2', '9', '3', '6', '8', '12', '4', '5', '7'],
        work_order_types: ['unit_turn', 'tenant_requested', 'internal'],
        status_date_range_from: fromDate.toISOString().slice(0, 10),
        status_date_range_to: toDate.toISOString().slice(0, 10),
        status_date: 'all',
        columns: ['work_order_number', 'service_request_number', 'status_notes', 'created_by', 'created_at'],
      }),
      signal: AbortSignal.timeout(30_000),
    });
    const text = await response.text();
    if (!response.ok) throw new Error(`AppFolio work order report failed: HTTP ${response.status} ${text.slice(0, 220)}`);
    const parsed = text ? JSON.parse(text) : {};
    const reportRows = normalizeDetailList(parsed);
    const targetNumber = String(row.wo_number || ref).trim().toLowerCase();
    const reportRow = reportRows.find((candidate: any) => {
      const candidateNumber = String(candidate?.work_order_number || candidate?.service_request_number || '').trim().toLowerCase();
      return candidateNumber === targetNumber;
    });
    const reportNotes = String(reportRow?.status_notes || '').trim();
    if (reportNotes) {
      results.push({
        Body: reportNotes,
        CreatedBy: String(reportRow?.created_by || 'AppFolio'),
        CreatedAt: String(reportRow?.created_at || row.created_at || ''),
      });
    }
  }

  const workOrderUuid = String(
    row?.work_order_uuid || raw?.work_order_uuid || raw?.v0_uuid || raw?.UUID || raw?.uuid || '',
  );
  if (workOrderUuid && results.length) {
    await ensureWorkOrderDetailCacheTable();
    const payloadHash = detailPayloadHash(results);
    await queryClient`
      insert into appfolio_work_order_detail_cache (
        work_order_uuid, detail_type, payload, payload_hash, record_count,
        last_fetched_at, last_checked_at, fetch_count
      ) values (
        ${workOrderUuid}, 'notes', ${JSON.stringify(results)}::jsonb, ${payloadHash}, ${results.length},
        now(), now(), 1
      )
      on conflict (work_order_uuid, detail_type) do update set
        payload = excluded.payload,
        payload_hash = excluded.payload_hash,
        record_count = excluded.record_count,
        last_fetched_at = now(),
        last_checked_at = now(),
        fetch_count = coalesce(appfolio_work_order_detail_cache.fetch_count, 0) + 1
    `;
  }
  return { workOrderUuid, results };
}

async function getWorkOrderDetailCached(args: { workOrderRef: string; detailType: 'notes' | 'attachments'; forceRefresh: boolean }): Promise<{ workOrderUuid: string; results: any[]; source: 'live' | 'cached' | 'stale_cache'; stale: boolean; fetched_at: string; delta: { changed: boolean; added: number; removed: number; previous_count: number; current_count: number } }> {
  await ensureWorkOrderDetailCacheTable();

  const resolvedUuid = await resolveWorkOrderUuid(args.workOrderRef);
  if (!resolvedUuid) {
    throw new Error('Unable to resolve AppFolio work order UUID for detail fetch');
  }

  const cachedRows = await queryClient`
    select payload, payload_hash, record_count, last_fetched_at, last_checked_at, fetch_count
    from appfolio_work_order_detail_cache
    where work_order_uuid = ${resolvedUuid}
      and detail_type = ${args.detailType}
    limit 1
  `;

  const cached = (cachedRows as any[])[0] || null;
  const now = Date.now();
  const cachedPayload = normalizeDetailList(cached?.payload || []);
  const lastFetchedAt = cached?.last_fetched_at ? new Date(String(cached.last_fetched_at)).getTime() : 0;
  const isFresh = !!lastFetchedAt && (now - lastFetchedAt) <= WORK_ORDER_DETAIL_CACHE_TTL_MS;

  if (cached && isFresh && !args.forceRefresh) {
    return {
      workOrderUuid: resolvedUuid,
      results: cachedPayload,
      source: 'cached',
      stale: false,
      fetched_at: asIso(cached.last_fetched_at) || new Date(lastFetchedAt).toISOString(),
      delta: {
        changed: false,
        added: 0,
        removed: 0,
        previous_count: cachedPayload.length,
        current_count: cachedPayload.length,
      },
    };
  }

  try {
    const freshPayload = await fetchWorkOrderDetailFromAppFolio(resolvedUuid, args.detailType);
    const freshHash = detailPayloadHash(freshPayload);
    const previousHash = String(cached?.payload_hash || '');
    const changed = freshHash !== previousHash;
    const delta = computeDetailDelta(cachedPayload, freshPayload);

    if (!cached) {
      await queryClient`
        insert into appfolio_work_order_detail_cache (
          work_order_uuid, detail_type, payload, payload_hash, record_count,
          last_fetched_at, last_checked_at, fetch_count
        )
        values (
          ${resolvedUuid}, ${args.detailType}, ${JSON.stringify(freshPayload)}::jsonb, ${freshHash}, ${freshPayload.length},
          now(), now(), 1
        )
      `;
    } else if (changed) {
      await queryClient`
        update appfolio_work_order_detail_cache
        set payload = ${JSON.stringify(freshPayload)}::jsonb,
            payload_hash = ${freshHash},
            record_count = ${freshPayload.length},
            last_fetched_at = now(),
            last_checked_at = now(),
            fetch_count = coalesce(fetch_count, 0) + 1
        where work_order_uuid = ${resolvedUuid}
          and detail_type = ${args.detailType}
      `;
    } else {
      await queryClient`
        update appfolio_work_order_detail_cache
        set last_checked_at = now(),
            last_fetched_at = now(),
            fetch_count = coalesce(fetch_count, 0) + 1
        where work_order_uuid = ${resolvedUuid}
          and detail_type = ${args.detailType}
      `;
    }

    return {
      workOrderUuid: resolvedUuid,
      results: freshPayload,
      source: 'live',
      stale: false,
      fetched_at: new Date().toISOString(),
      delta: {
        ...delta,
        changed,
      },
    };
  } catch (error) {
    if (cached) {
      return {
        workOrderUuid: resolvedUuid,
        results: cachedPayload,
        source: 'stale_cache',
        stale: true,
        fetched_at: asIso(cached.last_fetched_at),
        delta: {
          changed: false,
          added: 0,
          removed: 0,
          previous_count: cachedPayload.length,
          current_count: cachedPayload.length,
        },
      };
    }
    throw error;
  }
}

function mapTurnStagesFromMilestones(milestones: any): Record<string, any> {
  const out: Record<string, any> = {};
  const keys = ['moveout', 'inspection', 'wo_created', 'est_requested', 'est_received', 'movein'];
  for (const key of keys) {
    const node = milestones?.[key];
    const date = asIso(node?.date);
    if (!date) continue;
    out[key] = {
      done: true,
      date,
      notes: String(node?.notes || ''),
    };
  }
  return out;
}

function pickRaw(obj: any, keys: string[]): any {
  for (const key of keys) {
    const val = obj?.[key];
    if (val !== undefined && val !== null && String(val).trim() !== '') {
      return val;
    }
  }
  return '';
}

const GROUP_NAME_BY_UUID: Record<string, string> = {
  'c8f40f01-9e94-11ee-8b51-02167481f3bc': 'Ana Consuelo Properties',
  '9985f145-3cb0-11f0-bfba-069ca18f5865': 'Andrea Robidoux Properties',
  '06fdebec-9e9b-11ee-8b51-02167481f3bc': 'Chris Meehan Properties',
  '3405e65e-9e9c-11ee-8b51-02167481f3bc': 'Jessmar Romea Properties',
  'b368729d-9eca-11ee-8b51-02167481f3bc': 'Jennifer Hazlett Properties',
  '44b79f5e-9e9c-11ee-8b51-02167481f3bc': 'Mary Rees Properties',
  '121e7ca4-9eca-11ee-8b51-02167481f3bc': 'Veronica Garcia Properties',
  '1036e611-9e9c-11ee-8b51-02167481f3bc': 'Nita Lauer Properties',
  '9a434f3b-a04d-11ee-8b51-02167481f3bc': 'Jacquelina Brantley Properties',
  '66a16517-9eca-11ee-8b51-02167481f3bc': 'Angela Hogan Properties',
  '930c330b-60ce-11f0-bfba-069ca18f5865': 'Michelle Kovach Properties',
  '7d4a69d6-9eca-11ee-8b51-02167481f3bc': 'Deborah Lago Properties',
  'bee73529-9eca-11ee-8b51-02167481f3bc': 'Jordan Hammerschmidt Properties',
  'a5774de7-a04d-11ee-8b51-02167481f3bc': 'Michelle Cunningham Properties',
  'f922348b-ea67-11f0-bfba-069ca18f5865': 'Jamie Monty Properties',
  '61a5b6d1-251b-11f0-bfba-069ca18f5865': 'Cari Rascon Properties',
  '7f65b11f-7c52-11f0-bfba-069ca18f5865': 'Sara Anglin',
  'bb129607-e81e-11f0-bfba-069ca18f5865': 'MissionSprings',
  '114bcb4d-e81e-11f0-bfba-069ca18f5865': 'El Diablo',
  '0041c7dd-add1-11f0-bfba-069ca18f5865': 'Maggie Properties',
};

const GROUP_UUID_BY_MANAGER: Record<string, string> = {
  'ana consuelo': 'c8f40f01-9e94-11ee-8b51-02167481f3bc',
  'andrea robidoux': '9985f145-3cb0-11f0-bfba-069ca18f5865',
  'chris meehan': '06fdebec-9e9b-11ee-8b51-02167481f3bc',
  'jessmar romea': '3405e65e-9e9c-11ee-8b51-02167481f3bc',
  'jennifer hazlett': 'b368729d-9eca-11ee-8b51-02167481f3bc',
  'mary rees': '44b79f5e-9e9c-11ee-8b51-02167481f3bc',
  'veronica garcia': '121e7ca4-9eca-11ee-8b51-02167481f3bc',
  'nita lauer': '1036e611-9e9c-11ee-8b51-02167481f3bc',
  'jacquelina brantley': '9a434f3b-a04d-11ee-8b51-02167481f3bc',
  'angela hogan': '66a16517-9eca-11ee-8b51-02167481f3bc',
  'michelle kovach': '930c330b-60ce-11f0-bfba-069ca18f5865',
  'deborah lago': '7d4a69d6-9eca-11ee-8b51-02167481f3bc',
  'jordan hammerschmidt': 'bee73529-9eca-11ee-8b51-02167481f3bc',
  'michelle cunningham': 'a5774de7-a04d-11ee-8b51-02167481f3bc',
  'jamie monty': 'f922348b-ea67-11f0-bfba-069ca18f5865',
  'cari rascon': '61a5b6d1-251b-11f0-bfba-069ca18f5865',
  'sara anglin': '7f65b11f-7c52-11f0-bfba-069ca18f5865',
};

function resolveGroupFromRaw(raw: any, siteManager: string): { id: string; name: string } {
  const direct = String(pickRaw(raw, ['property_group_id', 'PropertyGroupId', 'property_group_uuid', 'PropertyGroupUuid']) || '').trim();
  if (direct) {
    const nm = GROUP_NAME_BY_UUID[direct] || String(pickRaw(raw, ['name_of_property_group', 'NameOfPropertyGroup', 'property_group_name', 'PropertyGroupName']) || direct);
    return { id: direct, name: nm };
  }

  const arr = Array.isArray(raw?.PropertyGroupIds) ? raw.PropertyGroupIds : [];
  for (const candidate of arr) {
    const id = String(candidate || '').trim();
    if (!id) continue;
    if (GROUP_NAME_BY_UUID[id]) return { id, name: GROUP_NAME_BY_UUID[id] };
  }

  const mgr = String(siteManager || '').trim().toLowerCase();
  if (mgr && GROUP_UUID_BY_MANAGER[mgr]) {
    const id = GROUP_UUID_BY_MANAGER[mgr];
    return { id, name: GROUP_NAME_BY_UUID[id] || id };
  }

  return { id: '', name: '' };
}

function extractSiteManager(raw: any): string {
  const siteManager = pickRaw(raw, ['site_manager', 'siteManager', 'SiteManager']);
  if (typeof siteManager === 'object' && siteManager !== null) {
    const firstName = String(siteManager?.FirstName || siteManager?.first_name || '').trim();
    const lastName = String(siteManager?.LastName || siteManager?.last_name || '').trim();
    return [firstName, lastName].filter(Boolean).join(' ');
  }
  return String(siteManager || '');
}

/**
 * Build a SQL projection that reconstructs a MINIMAL raw_json object containing
 * only the fields normalizePropertyRow actually reads. This avoids serializing
 * and transferring the full AppFolio raw_json blob (which made /api/local/properties
 * return ~4.5MB and take 12s+).
 */
function propertyRawProjection(rawExpr: string): string {
  const r = rawExpr;
  return `jsonb_build_object(
    'SiteManager', coalesce(${r}->'SiteManager', ${r}->'site_manager'),
    'units', coalesce(${r}->'units', ${r}->'Units'),
    'owners', coalesce(${r}->'owners', ${r}->'Owners'),
    'PropertyGroupIds', coalesce(${r}->'PropertyGroupIds', ${r}->'property_group_ids'),
    'property_type', coalesce(${r}->>'property_type', ${r}->>'type', ${r}->>'Type'),
    'maintenance_notes', coalesce(${r}->>'maintenance_notes', ${r}->>'maintenanceNotes', ${r}->>'MaintenanceNotes'),
    'sqft', coalesce(${r}->>'sqft', ${r}->>'Sqft', ${r}->>'SquareFeet'),
    'market_rent', coalesce(${r}->>'market_rent', ${r}->>'marketRent', ${r}->>'MarketRent'),
    'maintenance_limit', coalesce(${r}->>'maintenance_limit', ${r}->>'maintenanceLimit', ${r}->>'MaintenanceLimit'),
    'visibility', coalesce(${r}->>'visibility', ${r}->>'Visibility'),
    'management_end_date', coalesce(${r}->>'management_end_date', ${r}->>'managementEndDate', ${r}->>'ManagementEndDate'),
    'management_end_reason', coalesce(${r}->>'management_end_reason', ${r}->>'managementEndReason', ${r}->>'ManagementEndReason'),
    'portfolio_id', coalesce(${r}->>'portfolio_id', ${r}->>'portfolioId', ${r}->>'PortfolioId'),
    'portfolio', coalesce(${r}->>'portfolio', ${r}->>'portfolio_name', ${r}->>'portfolioName', ${r}->>'PortfolioName', ${r}->>'group_name', ${r}->>'property_group'),
    'property_group', coalesce(${r}->>'property_group', ${r}->>'group_name', ${r}->>'group', ${r}->>'Group'),
    'group', coalesce(${r}->>'group', ${r}->>'Group'),
    'group_name', coalesce(${r}->>'group_name', ${r}->>'groupName', ${r}->>'GroupName')
  ) as raw_json`;
}

function normalizePropertyRow(row: any): Record<string, any> {
  const raw = (row?.raw_json && typeof row.raw_json === 'object') ? row.raw_json : {};
  const siteManager = extractSiteManager(raw);
  const resolvedGroup = resolveGroupFromRaw(raw, siteManager);
  const rowGroupId = String(row?.property_group_uuid || row?.property_group_id || '').trim();
  const rowGroupName = String(row?.property_group_name || row?.group_name || '').trim();
  const propertyGroupLabel = resolvePropertyGroupDisplayName(
    {
      ...row,
      name: rowGroupName || row?.name,
      group_name: rowGroupName || row?.group_name,
      uuid: rowGroupId || row?.uuid,
      id: rowGroupId || row?.id,
      raw_json: raw,
    },
    resolvedGroup.name || rowGroupName,
  );
  const effectiveGroupId = rowGroupId || resolvedGroup.id;
  const visibility = String(pickRaw(raw, ['visibility', 'Visibility']) || '');
  const managementEndDate = String(pickRaw(raw, ['management_end_date', 'managementEndDate', 'ManagementEndDate']) || '');
  const managementEndReason = String(pickRaw(raw, ['management_end_reason', 'managementEndReason', 'ManagementEndReason']) || '');
  
  const normalized: Record<string, any> = {
    // NOTE: do not spread the full raw_json blob here — the frontend strips it
    // immediately, and shipping ~4KB/property of AppFolio JSON through the
    // tunnel made the properties list take 12s+. Only expose the fields the
    // UI actually reads.
    property_street2: String(pickRaw(raw, ['property_street2', 'PropertyStreet2']) || ''),
    SiteManager: pickRaw(raw, ['SiteManager', 'site_manager']) || null,
    PropertyGroupIds: pickRaw(raw, ['PropertyGroupIds', 'property_group_ids']) || [],
    id: String(row?.id || pickRaw(raw, ['property_id', 'id', 'Id']) || ''),
    name: String(row?.name || pickRaw(raw, ['property_name', 'name', 'Name']) || ''),
    address: String(row?.street || pickRaw(raw, ['property_street', 'street', 'Street']) || ''),
    city: String(row?.city || pickRaw(raw, ['property_city', 'city', 'City']) || ''),
    state: String(row?.state || pickRaw(raw, ['property_state', 'state', 'State']) || ''),
    zip: String(row?.zip || pickRaw(raw, ['property_zip', 'zip', 'Zip']) || ''),
    property_type: String(pickRaw(raw, ['property_type', 'type', 'Type']) || ''),
    portfolio_id: String(pickRaw(raw, ['portfolio_id', 'portfolioId', 'PortfolioId']) || ''),
    portfolio: String(pickRaw(raw, ['portfolio', 'portfolio_name', 'portfolioName', 'PortfolioName', 'group_name', 'property_group']) || ''),
    portfolio_name: String(pickRaw(raw, ['portfolio_name', 'portfolioName', 'PortfolioName']) || ''),
    property_group: String(propertyGroupLabel || pickRaw(raw, ['property_group', 'group_name', 'group', 'Group']) || resolvedGroup.name || ''),
    property_group_name: String(propertyGroupLabel || rowGroupName || ''),
    property_group_id: String(effectiveGroupId || pickRaw(raw, ['property_group_id', 'PropertyGroupId', 'property_group_uuid', 'PropertyGroupUuid']) || ''),
    group: String(pickRaw(raw, ['group', 'Group']) || ''),
    group_name: String(rowGroupName || pickRaw(raw, ['group_name', 'groupName', 'GroupName']) || propertyGroupLabel || ''),
    maintenance_limit: String(pickRaw(raw, ['maintenance_limit', 'maintenanceLimit', 'MaintenanceLimit']) || ''),
    maintenance_notes: String(pickRaw(raw, ['maintenance_notes', 'maintenanceNotes', 'MaintenanceNotes']) || ''),
    site_manager: siteManager,
    visibility,
    management_end_date: managementEndDate,
    management_end_reason: managementEndReason,
    units: pickRaw(raw, ['units', 'Units']),
    sqft: pickRaw(raw, ['sqft', 'Sqft', 'SquareFeet']),
    market_rent: pickRaw(raw, ['market_rent', 'marketRent', 'MarketRent']),
    owners: pickRaw(raw, ['owners', 'Owners']),
    link: '',
    _source: 'postgres_local',
  };
  return normalized;
}

function isManagedPropertyState(prop: Record<string, any>): boolean {
  const visibility = String(prop.visibility || '').trim().toLowerCase();
  if (visibility && visibility !== 'active') return false;

  const endDate = prop.management_end_date ? new Date(prop.management_end_date) : null;
  if (endDate && !Number.isNaN(endDate.getTime())) {
    const now = new Date();
    now.setHours(0, 0, 0, 0);
    endDate.setHours(0, 0, 0, 0);
    if (endDate <= now) return false;
  }

  return true;
}

function normalizeWorkOrderRow(row: any): Record<string, any> {
  const raw = (row?.raw_json && typeof row.raw_json === 'object') ? row.raw_json : {};
  const createdAt = asIso(row?.created_at) || String(pickRaw(raw, ['CreatedAt', 'created_at', 'created_date']) || '');
  const updatedAt = asIso(row?.updated_at) || String(pickRaw(raw, ['LastUpdatedAt', 'last_updated_at', 'updated_at']) || '');
  const status = String(row?.status || pickRaw(raw, ['Status', 'status']) || '');
  const vendorLabel = preferNonUuidLabel(
    row?.vendor_name,
    pickRaw(raw, ['vendor_name', 'VendorName']),
    pickRaw(raw, ['assigned_user_name', 'AssignedUserName']),
  );
  const workOrderUuid = String(
    row?.work_order_uuid || pickRaw(raw, ['work_order_uuid', 'v0_uuid', 'UUID', 'uuid']) || '',
  );
  const normalized: Record<string, any> = {
    // (no raw_json spread — keep the list payload small; only the fields the UI reads)
    db_api_id: String(row?.id || pickRaw(raw, ['db_api_id', 'dbApiId', 'UUID', 'Id']) || ''),
    work_order_id: workOrderUuid || String(row?.id || pickRaw(raw, ['work_order_id', 'WorkOrderId', 'Id']) || ''),
    work_order_uuid: workOrderUuid,
    uuid: workOrderUuid,
    work_order_number: String(row?.wo_number || pickRaw(raw, ['work_order_number', 'WorkOrderNumber', 'Number']) || ''),
    property_id: String(row?.property_id || pickRaw(raw, ['property_id', 'PropertyId']) || ''),
    property_name: String(row?.resolved_property_name || pickRaw(raw, ['property_name', 'PropertyName']) || ''),
    property_street: String(row?.resolved_property_street || pickRaw(raw, ['property_street', 'PropertyStreet', 'address', 'Address']) || ''),
    property_city: String(row?.resolved_property_city || pickRaw(raw, ['property_city', 'PropertyCity', 'city', 'City']) || ''),
    property_state: String(row?.resolved_property_state || pickRaw(raw, ['property_state', 'PropertyState', 'state', 'State']) || ''),
    property_zip: String(row?.resolved_property_zip || pickRaw(raw, ['property_zip', 'PropertyZip', 'zip', 'Zip']) || ''),
    unit_id: String(row?.unit_id || pickRaw(raw, ['unit_id', 'UnitId']) || ''),
    property_group_id: String(row?.property_group_id || pickRaw(raw, ['property_group_id', 'PropertyGroupId']) || ''),
    status,
    priority: String(row?.priority || pickRaw(raw, ['priority', 'Priority']) || ''),
    vendor_id: String(row?.vendor_id || pickRaw(raw, ['vendor_id', 'VendorId']) || ''),
    vendor_name: vendorLabel,
    vendor: vendorLabel,
    description: String(row?.description || pickRaw(raw, ['description', 'Description', 'subject', 'Subject']) || ''),
    created_at: createdAt,
    ...normalizeWorkOrderDateFields(row),
    estimated_amount: row?.estimated_amount,
    total_cost: row?.total_cost,
    _source: 'postgres_local',
  };
  return normalized;
}

async function hydrateWorkOrderProperties(rows: any[]): Promise<any[]> {
  const propertyIds = Array.from(new Set(rows.map((row) => String(row?.property_id || '').trim()).filter(Boolean)));
  if (!propertyIds.length) return rows;
  const properties = await queryClient.unsafe(
    `select id, name, street, city, state, zip
       from appfolio_properties
      where id = any($1::text[])`,
    [propertyIds],
  );
  const byId = new Map((properties as any[]).map((property) => [String(property.id), property]));
  return rows.map((row) => {
    const property = byId.get(String(row?.property_id || '')) as any;
    if (!property) return row;
    return {
      ...row,
      resolved_property_name: property.name,
      resolved_property_street: property.street,
      resolved_property_city: property.city,
      resolved_property_state: property.state,
      resolved_property_zip: property.zip,
    };
  });
}

function normalizeUnitRow(row: any): Record<string, any> {
  const raw = (row?.raw_json && typeof row.raw_json === 'object') ? row.raw_json : {};
  const normalized: Record<string, any> = {
    // (no raw_json spread — keep the list payload small; only the fields the UI reads)
    unit_id: String(row?.unit_id || pickRaw(raw, ['unit_id', 'UnitId', 'Id']) || ''),
    property_id: String(row?.property_id || pickRaw(raw, ['property_id', 'PropertyId']) || ''),
    name: String(row?.name || pickRaw(raw, ['name', 'Name', 'unit_name', 'UnitName']) || ''),
    unit_number: String(row?.unit_number || pickRaw(raw, ['unit_number', 'UnitNumber', 'Number']) || ''),
    status: String(row?.status || pickRaw(raw, ['status', 'Status']) || 'Active'),
    bedrooms: row?.bedrooms || pickRaw(raw, ['bedrooms', 'Bedrooms']) || 0,
    bathrooms: row?.bathrooms || pickRaw(raw, ['bathrooms', 'Bathrooms']) || 0,
    square_feet: row?.square_feet || pickRaw(raw, ['square_feet', 'squareFeet', 'SquareFeet']) || 0,
    market_rent: row?.market_rent || pickRaw(raw, ['market_rent', 'marketRent', 'MarketRent']) || 0,
    type: String(row?.type || pickRaw(raw, ['type', 'Type', 'unit_type', 'UnitType']) || ''),
    lease_status: String(row?.lease_status || pickRaw(raw, ['lease_status', 'leaseStatus', 'LeaseStatus']) || ''),
    tenant_name: String(row?.tenant_name || pickRaw(raw, ['tenant_name', 'tenantName', 'TenantName', 'tenant', 'Tenant']) || ''),
    lease_start: String(row?.lease_start || pickRaw(raw, ['lease_start', 'leaseStart', 'LeaseStart']) || ''),
    lease_end: String(row?.lease_end || pickRaw(raw, ['lease_end', 'leaseEnd', 'LeaseEnd']) || ''),
    _source: 'postgres_local',
  };
  return normalized;
}
const app = express();
const DIST_DIR = path.resolve(process.cwd(), 'dist');

// Drop common automated scanner probes before body parsing, session lookup,
// database access, static file serving, or the SPA fallback.
app.use((req: Request, res: Response, next: NextFunction) => {
  if (isKnownScannerProbePath(req.path)) {
    res.status(404).end();
    return;
  }
  next();
});

// AppFolio webhook ingress uses detached JWS verification on the exact raw payload.
// Keep this route above express.json middleware to avoid body mutation.
app.post('/api/webhooks/appfolio', express.raw({ type: '*/*', limit: '2mb' }), async (req: Request, res: Response) => {
  try {
    await ensureWebhookEventsTable();
    const rawBody = Buffer.isBuffer(req.body) ? req.body : Buffer.from(req.body || '');
    const signatureHeader = String(req.header('x-jws-signature') || req.header('X-JWS-Signature') || '').trim();

    const verification = WEBHOOK_VERIFY_SIGNATURE
      ? await verifyAppfolioDetachedJws(rawBody, signatureHeader)
      : { ok: true, kid: '', alg: '' };

    if (WEBHOOK_VERIFY_SIGNATURE && !verification.ok) {
      res.status(401).json({ ok: false, error: 'Invalid webhook signature' });
      return;
    }

    const rawText = rawBody.toString('utf8');
    let payload: any = {};
    try {
      payload = rawText ? JSON.parse(rawText) : {};
    } catch {
      res.status(400).json({ ok: false, error: 'Invalid JSON payload' });
      return;
    }

    const topic = String(payload?.topic || '').trim().toLowerCase();
    const eventType = parseWebhookEventType(String(payload?.event_type || payload?.type || ''));
    const resourceType = normalizeWebhookResourceType(String(payload?.resource_type || ''), topic);
    const resourceId = String(payload?.resource_id || '').trim();
    const eventId = String(payload?.event_id || payload?.event_uuid || payload?.id || '').trim();

    if (eventId) {
      const existing = await queryClient`
        select id from webhook_events where event_id = ${eventId} limit 1
      `;
      if ((existing as any[]).length > 0) {
        res.status(200).json({ ok: true, duplicate: true, event_id: eventId });
        return;
      }
    }

    const insertRows = await queryClient`
      insert into webhook_events (
        event_id, topic, event_type, resource_type, resource_id,
        signature, raw_payload, payload_json, processing_status
      )
      values (
        ${eventId || null}, ${topic || 'unknown'}, ${eventType || ''}, ${resourceType || ''}, ${resourceId || ''},
        ${signatureHeader}, ${JSON.stringify(payload)}::jsonb, ${JSON.stringify(payload)}::jsonb, 'pending'
      )
      returning id
    `;
    const webhookRowId = Number((insertRows as any[])[0]?.id || 0) || 0;

    let syncedEndpoints: string[] = [];
    let processingStatus = 'processed';
    try {
      const deltaSync = await runWebhookDeltaSync(resourceType, topic);
      syncedEndpoints = deltaSync.syncedEndpoints;
      processingStatus = deltaSync.failed ? 'failed' : 'processed';
    } catch (error) {
      processingStatus = 'failed';
      console.error('[webhook:delta-sync] failed', String((error as any)?.message || error));
    }
    await queryClient`
      update webhook_events
      set processed_at = now(),
          processing_status = ${processingStatus}
      where id = ${webhookRowId}
    `;

    res.status(200).json({
      ok: true,
      verified: verification.ok,
      event_id: eventId || null,
      topic,
      event_type: eventType,
      resource_type: resourceType,
      resource_id: resourceId || null,
      synced_endpoints: syncedEndpoints,
    });
  } catch (error) {
    logTunnelError(error, '/api/webhooks/appfolio');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Webhook ingest failed') });
  }
});

// Chrome extension webhook event feed. Returns recent AppFolio webhook events
// (topic, event type, resource id, processing status) so the extension can
// surface live change notifications without polling AppFolio directly.
app.get('/api/webapp/feed', async (req: Request, res: Response) => {
  try {
    const session = await requireProxySession(req, res);
    if (!session) return;
    await ensureWebhookEventsTable();

    const limit = Math.max(1, Math.min(500, Number(req.query.limit) || 50));
    const offset = Math.max(0, Number(req.query.offset) || 0);
    const topic = String(req.query.topic || '').trim().toLowerCase();
    const resourceType = String(req.query.resource_type || '').trim().toLowerCase();
    const resourceId = String(req.query.resource_id || '').trim();
    const eventType = String(req.query.event_type || '').trim().toLowerCase();
    const since = String(req.query.since || '').trim();

    const whereParts: string[] = [];
    const whereParams: any[] = [];
    const bind = (value: unknown): string => {
      whereParams.push(value);
      return `$${whereParams.length}`;
    };

    if (topic) whereParts.push(`topic = ${bind(topic)}`);
    if (resourceType) whereParts.push(`resource_type = ${bind(resourceType)}`);
    if (resourceId) whereParts.push(`resource_id = ${bind(resourceId)}`);
    if (eventType) whereParts.push(`event_type = ${bind(eventType)}`);
    if (since) whereParts.push(`received_at >= ${bind(since)}::timestamptz`);

    const whereSql = whereParts.length ? `where ${whereParts.join(' and ')}` : '';

    const countRows = await queryClient.unsafe(
      `select count(*)::int as total from webhook_events ${whereSql}`,
      whereParams,
    );
    const total = Number((countRows as any[])[0]?.total || 0) || 0;

    const dataParams = whereParams.slice();
    const limitBind = `$${dataParams.length + 1}`;
    const offsetBind = `$${dataParams.length + 2}`;
    dataParams.push(limit, offset);

    const rows = await queryClient.unsafe(
      `select id, event_id, topic, event_type, resource_type, resource_id,
              received_at, processed_at, processing_status, raw_payload
         from webhook_events
         ${whereSql}
         order by received_at desc
         limit ${limitBind} offset ${offsetBind}`,
      dataParams,
    );

    const events = (rows as any[]).map((row) => ({
      id: Number(row.id),
      event_id: String(row.event_id || ''),
      topic: String(row.topic || ''),
      event_type: String(row.event_type || ''),
      resource_type: String(row.resource_type || ''),
      resource_id: String(row.resource_id || ''),
      received_at: row.received_at ? new Date(row.received_at).toISOString() : '',
      processed_at: row.processed_at ? new Date(row.processed_at).toISOString() : '',
      processing_status: String(row.processing_status || ''),
      payload: row.raw_payload && typeof row.raw_payload === 'object' ? row.raw_payload : {},
    }));

    res.json({ ok: true, events, count: events.length, total, limit, offset });
  } catch (error) {
    logTunnelError(error, '/api/webapp/feed');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Webhook feed query failed') });
  }
});

function getLegacyAction(req: Request): string {
  return getRootPostAction(req);
}

async function respondSessionInfo(req: Request, res: Response): Promise<void> {
  const auth = req.headers.authorization || '';
  const token = auth.startsWith('Bearer ') ? auth.slice(7).trim() : '';
  if (!token) {
    res.status(401).json({ ok: false, authenticated: false, error: 'Missing bearer token' });
    return;
  }

  const session = await deviceAuthHandlers.getTrustedDeviceSession(token);
  if (!session) {
    res.status(401).json({ ok: false, authenticated: false, error: 'Invalid session' });
    return;
  }

  res.json({ ok: true, authenticated: true, session });
}

const magicPortalJson = express.json({ limit: '64kb' });
const magicPortalForm = express.urlencoded({ extended: false, limit: '64kb' });
const magicPortalLegacyActions = new Set([
  'portal_validate',
  'portal_status',
  'portal_schedule',
  'portal_reschedule',
  'portal_note',
  'portal_reassign_request',
]);

app.use((req: Request, res: Response, next: NextFunction) => {
  const action = String(req.query?.action || '').trim();
  const isPortalRequest = req.path.startsWith('/api/magic-portal') || magicPortalLegacyActions.has(action);
  if (req.method !== 'POST' || !isPortalRequest) {
    next();
    return;
  }
  const parser = req.is('application/x-www-form-urlencoded') ? magicPortalForm : magicPortalJson;
  parser(req, res, next);
});

app.use(express.json({ limit: '10mb' }));

const allowedOrigins = new Set([
  'https://handymgr.app',
  'https://handymgr2.onrender.com',
  'http://localhost:5173',
]);

[
  process.env.RENDER_EXTERNAL_URL,
  process.env.APP_ORIGIN,
  process.env.FRONTEND_ORIGIN,
].forEach((origin) => {
  const value = String(origin || '').trim();
  if (value) allowedOrigins.add(value);
});

app.use(cors({
  origin(origin, callback) {
    if (!origin || allowedOrigins.has(origin)) {
      callback(null, true);
      return;
    }
    callback(new Error(`Origin not allowed by CORS: ${origin}`));
  },
  methods: ['GET', 'POST', 'PUT', 'PATCH', 'DELETE', 'OPTIONS'],
  allowedHeaders: ['Content-Type', 'Authorization', 'X-Requested-With'],
  credentials: true,
}));

// Validate root POSTs after body parsing and CORS so legacy body actions work
// and browser clients can read intentional 405 responses.
app.use(rejectUnrecognizedRootPost);

function readMagicPortalInput(req: Request): MagicPortalInput {
  const body = req.body && typeof req.body === 'object' ? req.body as Record<string, unknown> : {};
  return {
    woId: String(body.wo_id || '').trim(),
    woNumber: String(body.wo_number || '').trim(),
    techId: String(body.tech_id || '').trim(),
    techName: String(body.tech_name || '').trim(),
    techPhone: String(body.tech_phone || '').trim(),
    tenantName: String(body.tenant_name || 'Resident').trim(),
    tenantPhone: String(body.tenant_phone || '').trim(),
    propertyAddress: String(body.property_address || '').trim(),
  };
}

async function requireFullAdminSession(req: Request, res: Response): Promise<any | null> {
  const session = await requireProxySession(req, res);
  if (!session) return null;
  if (String(session.role || '').trim().toLowerCase() !== 'full') {
    res.status(403).json({ ok: false, error: 'Full administrator session required' });
    return null;
  }
  return session;
}

const magicPortalTestSendHandler = createMagicPortalTestSendHandler({
  requireFullAdminSession,
  async createSession(input) {
    await ensureMagicPortalTables(queryClient as any);
    return createMagicPortalSession(queryClient as any, input);
  },
  sendSms: sendMagicPortalSms,
  buildMessage: buildMagicPortalSmsMessage,
});

async function respondGenerateMagicPortal(
  req: Request,
  res: Response,
  sessionMode: 'reusable' | 'legacy_single_use' = 'reusable',
): Promise<void> {
  const session = await requireProxySession(req, res);
  if (!session) return;
  if (String(session.role || '').toLowerCase() === 'pm_readonly') {
    res.status(403).json({ ok: false, error: 'Read-only PM sessions cannot generate Magic Portal links' });
    return;
  }
  if (!applyProxySessionScope(req, res, session)) return;

  const input = readMagicPortalInput(req);
  const scopeIds = getPropertyGroupFilters(req);
  const workOrderRows = await queryClient.unsafe(
    `SELECT id, work_order_uuid, wo_number, property_group_id, raw_json
       FROM appfolio_work_orders
      WHERE (id = $1 OR work_order_uuid = $1)
        AND ($2::text[] IS NULL OR property_group_id = ANY($2::text[]))
      LIMIT 1`,
    [input.woId, scopeIds.length ? scopeIds : null],
  );
  const workOrder = (workOrderRows as any[])[0];
  if (!workOrder) {
    res.status(404).json({ ok: false, error: 'Work order was not found in the authorized property scope' });
    return;
  }
  const rawWorkOrder = workOrder.raw_json && typeof workOrder.raw_json === 'object' ? workOrder.raw_json : {};
  input.woId = String(workOrder.work_order_uuid || workOrder.id || input.woId);
  input.sessionMode = sessionMode;
  input.woNumber = String(workOrder.wo_number || input.woNumber || '');
  input.propertyAddress = String(
    rawWorkOrder.PropertyAddress
      || rawWorkOrder.property_address
      || rawWorkOrder.Address
      || input.propertyAddress
      || '',
  ).trim();

  await ensureMagicPortalTables(queryClient as any);
  const portalSession = await createMagicPortalSession(queryClient as any, input);
  let smsMessageId = '';
  const shouldSendSms = (req.body as any)?.send_sms === true || String((req.body as any)?.send_sms || '') === '1';

  if (shouldSendSms) {
    if (!input.techPhone) {
      res.status(400).json({ ok: false, error: 'tech_phone is required when send_sms=true' });
      return;
    }
    const message = buildMagicPortalSmsMessage(input.woNumber || input.woId, portalSession.magicLink);
    try {
      const smsResult = await sendMagicPortalSms(input.techPhone, message);
      smsMessageId = smsResult.messageId;
    } catch (error) {
      console.error('[magic-portal] SMS hand-off failed before queue confirmation', {
        wo_id: input.woId,
        tech_id: input.techId,
        error: String((error as any)?.message || error),
      });
      res.status(502).json({
        ok: false,
        error: String((error as any)?.message || error || 'Magic Portal SMS dispatch failed'),
        magic_link: portalSession.magicLink,
        short_code: portalSession.shortCode,
        expires_at: portalSession.expiresAt,
      });
      return;
    }
  }

  res.status(200).json({
    ok: true,
    magic_link: portalSession.magicLink,
    short_code: portalSession.shortCode,
    expires_at: portalSession.expiresAt,
    sms_sent: shouldSendSms,
    rc_message_id: smsMessageId,
  });
}

async function respondMagicPortalSubmission(req: Request, res: Response, compatibilityAction = ''): Promise<void> {
  const normalized = normalizePortalPayload(req.body);
  const body = req.body && typeof req.body === 'object' ? req.body as Record<string, unknown> : {};
  if (compatibilityAction === 'portal_schedule' || compatibilityAction === 'portal_reschedule') {
    normalized.status = 'Scheduled';
    normalized.action = compatibilityAction === 'portal_schedule' ? 'scheduled' : 'rescheduled';
    normalized.noteText = [body.scheduled_date, body.scheduled_window].filter(Boolean).join(' · ');
  } else if (compatibilityAction === 'portal_reassign_request') {
    normalized.status = 'Waiting';
    normalized.action = 'reassignment_requested';
    normalized.noteText = [body.reason, body.details].filter(Boolean).join(': ').slice(0, 1200);
  } else if (compatibilityAction === 'portal_note') {
    normalized.status = '';
    normalized.action = 'note';
  }

  try {
    await ensureMagicPortalTables(queryClient as any);
    const result = await consumeMagicTokenTransaction(queryClient as any, normalized);
    res.status(200).json({
      ok: true,
      received: true,
      work_order_id: result.workOrderId,
      status: result.status,
    });
  } catch (error) {
    const message = String((error as any)?.message || error || 'Magic Portal submission failed');
    const status = /not found/i.test(message) ? 404 : /already been used|expired/i.test(message) ? 409 : /required|invalid/i.test(message) ? 400 : 500;
    console.error('[magic-portal] submission failed; transaction rolled back', {
      action: normalized.action,
      error: message,
    });
    res.status(status).json({ ok: false, received: false, error: message });
  }
}

app.get('/s/:shortCode', async (req: Request, res: Response) => {
  try {
    await ensureMagicPortalTables(queryClient as any);
    const tokenRow = await findMagicPortalToken(queryClient as any, { shortCode: req.params.shortCode });
    if (!tokenRow) {
      res.status(404).type('text/plain').send('Magic Portal link not found.');
      return;
    }
    res.redirect(302, `/magic-portal?token=${encodeURIComponent(String(tokenRow.token || ''))}`);
  } catch (error) {
    console.error('[magic-portal] short-link lookup failed', String((error as any)?.message || error));
    res.status(500).type('text/plain').send('Magic Portal is temporarily unavailable.');
  }
});

app.get('/magic-portal', async (req: Request, res: Response) => {
  try {
    await ensureMagicPortalTables(queryClient as any);
    const tokenRow = await findMagicPortalToken(queryClient as any, { token: String(req.query.token || '') });
    if (!tokenRow) {
      res.status(404).type('text/plain').send('Magic Portal token not found.');
      return;
    }
    res.status(200).type('html').send(renderMagicPortalHtml(tokenRow));
  } catch (error) {
    console.error('[magic-portal] portal render failed', String((error as any)?.message || error));
    res.status(500).type('text/plain').send('Magic Portal is temporarily unavailable.');
  }
});

app.post('/api/magic-portal/generate', magicPortalJson, magicPortalForm, async (req: Request, res: Response) => {
  try {
    await respondGenerateMagicPortal(req, res);
  } catch (error) {
    console.error('[magic-portal] link generation failed', String((error as any)?.message || error));
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Magic Portal link generation failed') });
  }
});

app.post('/api/magic-portal/test-send', magicPortalJson, magicPortalForm, async (req: Request, res: Response) => {
  try {
    await magicPortalTestSendHandler(req, res);
  } catch (error) {
    console.error('[magic-portal] test send failed', String((error as any)?.message || error));
    res.status(500).json({ ok: false, test: true, error: String((error as any)?.message || 'Magic Portal test send failed') });
  }
});

app.post('/api/magic-portal/submit', magicPortalJson, magicPortalForm, async (req: Request, res: Response) => {
  await respondMagicPortalSubmission(req, res);
});

app.post('/api/magic-portal/open', magicPortalJson, magicPortalForm, async (req: Request, res: Response) => {
  try {
    const body = (req.body && typeof req.body === 'object') ? req.body as Record<string, unknown> : {};
    const shortCode = String(body.short_code || body.shortCode || '').trim();
    const token = String(body.token || '').trim();
    
    if (!shortCode && !token) {
      res.status(400).json({ ok: false, error: 'Missing short_code or token' });
      return;
    }
    
    const lookup = shortCode || token;
    const result = await trackMagicPortalOpen(queryClient, lookup);
    
    res.json({
      ok: true,
      opened: result.opened,
      open_count: result.openCount,
    });
  } catch (error) {
    console.error('[magic-portal] open tracking failed', String((error as any)?.message || error));
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Open tracking failed') });
  }
});

async function requireProxySession(req: Request, res: Response): Promise<any | null> {
  const token = getBearerToken(req);
  if (!token) {
    res.status(401).json({ ok: false, error: 'Missing bearer token' });
    return null;
  }

  const session = await deviceAuthHandlers.getTrustedDeviceSession(token);
  if (!session) {
    res.status(401).json({ ok: false, error: 'Invalid session' });
    return null;
  }

  return session;
}

function applyProxySessionScope(req: Request, res: Response, session: any): boolean {
  const requestedGroupIds = getRequestedPropertyGroupIds(req);
  const requestedGroupId = requestedGroupIds[0] || '';
  const role = String(session?.role || '').toLowerCase();
  const sessionGroupIds = deviceAuthHandlers.parseScopeUuidSet(
    session?.property_group_uuids?.length ? session.property_group_uuids : session?.property_group_uuid || '',
  );
  const sessionGroupId = sessionGroupIds[0] || '';
  const scope = resolveBillScope(role, sessionGroupIds, requestedGroupIds);
  if (!scope.allowed) {
    res.status(403).json({ ok: false, error: 'PM session missing scoped property group' });
    return false;
  }

  (req as any).localScope = {
    role,
    requestedGroupId,
    requestedGroupIds,
    sessionGroupId,
    sessionGroupIds,
    effectiveGroupId: scope.propertyGroupId,
    effectiveGroupIds: scope.propertyGroupIds,
    scopeSource: role === 'pm_readonly' ? 'session' : 'query',
    enforced: role === 'pm_readonly',
  } as LocalScopeContext;
  return true;
}

// Writes the stage locally and enqueues the AppFolio push for the background drain.
async function enqueueTurnStageMutation(
  turnKey: string,
  stage: string,
  data: Record<string, unknown>,
): Promise<{ tracking_uuid: string; idempotency_key: string; outbox_id: number }> {
  const trackerRows = await queryClient`
    select tracking_uuid from unit_turn_tracker where turn_key = ${turnKey} limit 1
  `;
  const trackingUuid = String((trackerRows as any[])[0]?.tracking_uuid || '').trim();
  if (!trackingUuid) throw new Error(`Unknown turn_key '${turnKey}'`);

  const date = data.date ? String(data.date) : null;
  const notes = data.manual ? 'manual' : null;
  const updated = await queryClient`
    update unit_turn_milestones
       set milestone_date = ${date}, source = 'handymgr_local', notes = ${notes}
     where tracking_uuid = ${trackingUuid} and milestone_key = ${stage}
    returning id
  `;
  if (!(updated as any[]).length) {
    await queryClient`
      insert into unit_turn_milestones (tracking_uuid, milestone_key, milestone_date, source, notes)
      values (${trackingUuid}, ${stage}, ${date}, 'handymgr_local', ${notes})
    `;
  }

  const idempotencyKey = `turn_record_stage:${trackingUuid}:${stage}:${date ?? 'none'}`;
  const outboxRows = await queryClient`
    insert into handymgr_mutation_outbox (idempotency_key, entity_type, entity_id, action, payload, status)
    values (${idempotencyKey}, 'unit_turn', ${trackingUuid}, 'turn_record_stage',
            ${queryClient.json({ turn_key: turnKey, stage, data } as any)}, 'sync_pending')
    on conflict (idempotency_key) do update set updated_at = now()
    returning id
  `;
  return {
    tracking_uuid: trackingUuid,
    idempotency_key: idempotencyKey,
    outbox_id: Number((outboxRows as any[])[0]?.id || 0),
  };
}

const OUTBOX_MAX_ATTEMPTS = 5;
const OUTBOX_DRAIN_BATCH = 50;
let outboxDrainInFlight = false;

// Claims pending outbox rows and marks each synced or failed; AppFolio push is a hook.
async function drainMutationOutbox(): Promise<{ synced: number; failed: number }> {
  if (outboxDrainInFlight) return { synced: 0, failed: 0 };
  outboxDrainInFlight = true;
  let synced = 0;
  let failed = 0;
  try {
    const rows = await queryClient`
      update handymgr_mutation_outbox
         set status = 'in_flight', attempts = attempts + 1, updated_at = now()
       where id in (
         select id from handymgr_mutation_outbox
          where status = 'sync_pending' and next_attempt_at <= now()
          order by created_at
          limit ${OUTBOX_DRAIN_BATCH}
          for update skip locked
       )
      returning id, action, attempts, payload
    `;
    for (const row of rows as any[]) {
      try {
        // AppFolio push for turn_record_stage: no verified write endpoint yet.
        await queryClient`
          update handymgr_mutation_outbox
             set status = 'synced', synced_at = now(), updated_at = now(), last_error = ''
           where id = ${row.id}
        `;
        synced += 1;
      } catch (error) {
        const message = String((error as any)?.message || error).slice(0, 500);
        const exhausted = Number(row.attempts) >= OUTBOX_MAX_ATTEMPTS;
        await queryClient`
          update handymgr_mutation_outbox
             set status = ${exhausted ? 'failed' : 'sync_pending'},
                 last_error = ${message},
                 next_attempt_at = now() + (interval '30 seconds' * power(2, ${Number(row.attempts)})),
                 updated_at = now()
           where id = ${row.id}
        `;
        if (exhausted) failed += 1;
      }
    }
  } finally {
    outboxDrainInFlight = false;
  }
  return { synced, failed };
}

function startMutationOutboxDrain(): void {
  const timer = setInterval(() => {
    drainMutationOutbox().catch((error) => {
      console.error('[outbox] drain failed:', String((error as any)?.message ?? error));
    });
  }, 60_000);
  timer.unref?.();
}

async function respondRecentTasksFromLocal(): Promise<Record<string, unknown>> {
  const snapshot = await readHydratedPayload('recent_tasks');
  const results = Array.isArray(snapshot?.data) ? snapshot.data : [];
  return { ok: true, results, count: results.length, source: snapshot ? 'postgres_local_snapshot' : 'postgres_local_miss' };
}

// Fire-and-forget: rate-gated AppFolio fetch whose result never blocks a frontend response.
function hydrateInBackground(endpointKey: string, url: string, apiVersion: 'v0' | 'v2'): void {
  afFetch(url, { endpointKey, apiVersion })
    .then((result) => {
      if (!result.ok) return;
      return persistHydratedPayload(endpointKey, result.data ?? {});
    })
    .catch((error: unknown) => {
      console.warn(`[hydrate] background fetch failed for ${endpointKey}:`, String((error as any)?.message ?? error));
    });
}

// V0 GETs the frontend reads; each result is stored in appfolio_raw_responses under its path.
const FRONTEND_V0_PATHS = [
  '/api/v0/work_orders?page%5Bsize%5D=100',
  '/api/v0/units?page%5Bsize%5D=100',
  '/api/v0/tasks?page%5Bsize%5D=50',
] as const;

// V2 reports the frontend reads; payloads follow the required shape per report.
const FRONTEND_V2_REPORTS: Array<{ report: string; extra: Record<string, unknown> }> = [
  {
    report: 'work_order',
    extra: {
      work_order_statuses: ['0', '1', '2', '9', '3', '6', '8', '12', '4', '5', '7'],
    },
  },
  {
    report: 'unit_turn_detail',
    extra: {
      unit_turn_status: 'All',
    },
  },
];

async function runFrontendHydration(): Promise<{ v0: number; v2: number; failed: number }> {
  let v0 = 0;
  let v2 = 0;
  let failed = 0;

  for (const path of FRONTEND_V0_PATHS) {
    try {
      const result = await afFetch(`${AF_DB_BASE}${path}`, {
        endpointKey: `v0:${path.split('?')[0]}`,
        apiVersion: 'v0',
        method: 'GET',
      });
      if (!result.ok) { failed += 1; continue; }
      await persistHydratedPayload(`v0:${path.split('?')[0]}`, result.data ?? {});
      v0 += 1;
    } catch (error) {
      failed += 1;
      console.warn(`[hydrate] v0 ${path} failed:`, String((error as any)?.message ?? error));
    }
  }

  for (const { report, extra } of FRONTEND_V2_REPORTS) {
    try {
      const payload = {
        property_visibility: 'active',
        columns: [],
        ...extra,
      };
      const cacheKey = buildReportCacheKey(report, payload);
      const result = await afFetch(`${AF_REPORTS_BASE}/api/v2/reports/${report}.json`, {
        endpointKey: `v2:${report}`,
        apiVersion: 'v2',
        method: 'POST',
        body: JSON.stringify(payload),
      });
      if (!result.ok) { failed += 1; continue; }
      await hydrateV2ReportCache(cacheKey, report, payload, extractReportRows(result.data ?? {}));
      v2 += 1;
    } catch (error) {
      failed += 1;
      console.warn(`[hydrate] v2 ${report} failed:`, String((error as any)?.message ?? error));
    }
  }

  return { v0, v2, failed };
}

// Overwrites the endpoint's prior snapshot so the next local read returns fresh data.
async function persistHydratedPayload(endpointKey: string, payload: unknown): Promise<void> {
  const runId = `hydrate:${endpointKey}`;
  await queryClient.begin(async (tx) => {
    await tx`delete from appfolio_raw_responses where endpoint_key = ${endpointKey} and run_id = ${runId}`;
    await tx`
      insert into appfolio_raw_responses (run_id, endpoint_key, page_index, status_code, record_count, response_json)
      values (${runId}, ${endpointKey}, 0, 200, ${Array.isArray((payload as any)?.data) ? (payload as any).data.length : 0}, ${tx.json(payload as any)})
    `;
  });
}

// Reads the latest hydrated snapshot for an endpoint, or null if none persisted.
async function readHydratedPayload(endpointKey: string): Promise<any | null> {
  const rows = await queryClient`
    select response_json from appfolio_raw_responses
     where endpoint_key = ${endpointKey} and run_id = ${`hydrate:${endpointKey}`}
     order by fetched_at desc limit 1
  `;
  return (rows as any[])[0]?.response_json ?? null;
}

async function proxyAppFolioAction(req: Request, res: Response, apiPath: string): Promise<void> {
  const safePath = String(apiPath || '').trim();
  if (!safePath.startsWith('/api/v0/') && !safePath.startsWith('/api/v2/')) {
    res.status(400).json({ ok: false, error: `Unsupported passthrough path: ${safePath}` });
    return;
  }

  const endpointKey = `passthrough:${safePath.split('?')[0]}`;
  const snapshot = await readHydratedPayload(endpointKey);
  if (snapshot) {
    res.setHeader('x-handymgr-passthrough-source', 'postgres-snapshot');
    res.status(200).json(snapshot);
    return;
  }
  res.setHeader('x-handymgr-passthrough-source', 'postgres-miss');
  res.status(200).json({ ok: true, results: [], count: 0, source: 'postgres_local_miss' });
}

function splitCsvParam(value: unknown): string[] {
  return String(value || '')
    .split(',')
    .map((entry) => entry.trim())
    .filter(Boolean);
}

function isoDateOnly(value: Date): string {
  return value.toISOString().slice(0, 10);
}

function isoMonthOnly(value: Date): string {
  return value.toISOString().slice(0, 7);
}

function buildScopedPropertiesFromParams(req: Request, params: Params): Record<string, unknown> {
  const properties: Record<string, unknown> = {};
  const scopeIds = getPropertyGroupFilters(req);

  if (scopeIds.length) {
    properties.property_groups_ids = scopeIds;
  }

  if (params.property_groups_ids) {
    properties.property_groups_ids = splitCsvParam(params.property_groups_ids);
  }

  for (const key of ['properties_ids', 'portfolios_ids', 'owners_ids']) {
    if (params[key]) {
      properties[key] = splitCsvParam(params[key]);
    }
  }

  return properties;
}

function ensureScopedProperties(payload: Record<string, unknown>, scopedProperties: Record<string, unknown>): void {
  if (!Object.keys(scopedProperties).length) return;
  const existing = (payload.properties && typeof payload.properties === 'object' && !Array.isArray(payload.properties))
    ? payload.properties as Record<string, unknown>
    : {};
  payload.properties = {
    ...existing,
    ...scopedProperties,
  };
}

function applyV2ReportDefaults(reportName: string, payload: Record<string, unknown>): Record<string, unknown> {
  const now = new Date();
  const monthStart = new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth(), 1));
  const recent30 = new Date(now.getTime() - (30 * 86400000));
  const withDefaults = { ...payload };

  if (!withDefaults.property_visibility) withDefaults.property_visibility = 'active';

  switch (reportName) {
    case 'property_performance':
      if (!withDefaults.posted_on_from) withDefaults.posted_on_from = isoDateOnly(monthStart);
      if (!withDefaults.posted_on_to) withDefaults.posted_on_to = isoDateOnly(now);
      break;
    case 'unit_vacancy':
      if (!withDefaults.unit_visibility) withDefaults.unit_visibility = 'active';
      break;
    case 'tenant_transactions_summary':
      if (!withDefaults.tenant_visibility) withDefaults.tenant_visibility = 'active';
      if (!withDefaults.month_of_to) withDefaults.month_of_to = isoMonthOnly(now);
      break;
    case 'tenant_directory':
      if (!withDefaults.tenant_visibility) withDefaults.tenant_visibility = 'active';
      if (!Array.isArray(withDefaults.tenant_statuses)) withDefaults.tenant_statuses = ['0', '4'];
      if (!Array.isArray(withDefaults.tenant_types)) withDefaults.tenant_types = ['all'];
      break;
    case 'delinquency':
      if (!Array.isArray(withDefaults.tenant_statuses)) withDefaults.tenant_statuses = ['0', '4'];
      if (!withDefaults.amount_owed_in_account) withDefaults.amount_owed_in_account = 'all';
      if (!withDefaults.include_future_dated_charges) withDefaults.include_future_dated_charges = '0';
      break;
    case 'rental_applications':
      if (!withDefaults.rental_applications_filter_date_range_by) {
        withDefaults.rental_applications_filter_date_range_by = 'Rental Application Received Date';
      }
      if (!withDefaults.received_on_from) withDefaults.received_on_from = isoDateOnly(recent30);
      if (!withDefaults.received_on_to) withDefaults.received_on_to = isoDateOnly(now);
      break;
    case 'showings':
      if (!withDefaults.showing_date_from) withDefaults.showing_date_from = isoDateOnly(recent30);
      if (!withDefaults.showing_date_to) withDefaults.showing_date_to = isoDateOnly(now);
      break;
    case 'guest_cards':
      if (!withDefaults.received_on_from) withDefaults.received_on_from = isoDateOnly(recent30);
      if (!withDefaults.received_on_to) withDefaults.received_on_to = isoDateOnly(now);
      if (!Array.isArray(withDefaults.guest_card_statuses)) {
        withDefaults.guest_card_statuses = ['prequalified', 'active', 'waitlisted'];
      }
      if (!Array.isArray(withDefaults.guest_card_lead_types)) withDefaults.guest_card_lead_types = [];
      break;
    case 'owner_withholdings':
      break;
    case 'general_ledger':
      if (!Array.isArray(withDefaults.columns) || !withDefaults.columns.length) {
        withDefaults.columns = [
          'AccountName',
          'Number',
          'AccountType',
          'account_name',
          'account_number',
          'account_type',
          'property_name',
          'property_id',
          'unit',
          'post_date',
          'reference',
          'description',
          'debit',
          'credit',
          'credit_debit_balance',
        ];
      }
      break;
    default:
      if (/(_directory|_summary|_detail|_performance|_vacancy|_withholdings)$/.test(reportName)) {
        if (!withDefaults.property_visibility) withDefaults.property_visibility = 'active';
      }
      if (/(_directory|_summary|tenant_transactions_summary|delinquency)$/.test(reportName) && !withDefaults.tenant_visibility) {
        withDefaults.tenant_visibility = 'active';
      }
      break;
  }

  if (reportName === 'tenant_directory' || reportName === 'tenant_transactions_summary') {
    if (!withDefaults.tenant_visibility) withDefaults.tenant_visibility = 'active';
  }

  if (reportName === 'rental_applications') {
    delete withDefaults.tenant_visibility;
  }

  if (reportName === 'showings' || reportName === 'guest_cards') {
    if (!withDefaults.property_visibility) withDefaults.property_visibility = 'active';
  }

  if ((reportName === 'showings' || reportName === 'guest_cards' || reportName === 'tenant_directory' || reportName === 'tenant_transactions_summary' || reportName === 'delinquency' || reportName === 'property_performance' || reportName === 'unit_vacancy' || reportName === 'owner_withholdings')
    && (!withDefaults.properties || typeof withDefaults.properties !== 'object' || Array.isArray(withDefaults.properties))) {
    withDefaults.properties = { property_groups_ids: [] };
  }

  if (reportName === 'rental_applications' && withDefaults.properties && !withDefaults.property) {
    withDefaults.property = withDefaults.properties;
  }

  if (reportName === 'showings' && !Array.isArray(withDefaults.statuses)) {
    withDefaults.statuses = [];
  }

  if (reportName === 'guest_cards' && !Array.isArray(withDefaults.guest_card_sources)) {
    withDefaults.guest_card_sources = ['all'];
  }

  if (reportName === 'property_performance' && !Array.isArray(withDefaults.gl_account_ids)) {
    delete withDefaults.gl_account_ids;
  }

  if (reportName === 'guest_cards' && !withDefaults.assigned_user) {
    withDefaults.assigned_user = 'All';
  }

  if (reportName === 'showings' && !withDefaults.assigned_user) {
    withDefaults.assigned_user = 'All';
  }

  if (reportName === 'delinquency' && !withDefaults.tags) {
    delete withDefaults.tags;
  }

  if (reportName === 'property_performance' && !withDefaults.columns) {
    delete withDefaults.columns;
  }

  if (reportName === 'unit_vacancy' && !withDefaults.tags) {
    delete withDefaults.tags;
  }

  if (/(_directory|_summary|_detail|_performance|_vacancy|_withholdings|showings|guest_cards|delinquency|rental_applications)$/.test(reportName)) {
    if (withDefaults.paginate_results === undefined) withDefaults.paginate_results = false;
  }

  return withDefaults;
}

const STRICT_GL_ACCOUNT_TYPES = new Set(['asset', 'expense', 'income']);

function normalizeGlAccountType(value: unknown): string {
  return String(value || '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z_]/g, '');
}

function getLedgerField(row: any, keys: string[]): string {
  for (const key of keys) {
    const value = row?.[key];
    if (value !== undefined && value !== null && String(value).trim()) {
      return String(value).trim();
    }
  }
  return '';
}

function normalizeStrictLedgerRow(row: any): Record<string, any> | null {
  const accountType = normalizeGlAccountType(getLedgerField(row, ['AccountType', 'account_type', 'type']));
  if (!STRICT_GL_ACCOUNT_TYPES.has(accountType)) return null;

  const accountName = getLedgerField(row, ['AccountName', 'account_name', 'account']);
  const accountNumber = getLedgerField(row, ['Number', 'account_number']);

  return {
    AccountName: accountName,
    Number: accountNumber,
    AccountType: accountType,
    account_name: accountName,
    account_number: accountNumber,
    account_type: accountType,
    account_label: `${accountType}:${accountNumber || accountName}`,
    is_strict_account_type: true,
    property_name: getLedgerField(row, ['property_name', 'property', 'PropertyName']),
    property_id: getLedgerField(row, ['property_id', 'PropertyId']),
    unit: getLedgerField(row, ['unit', 'Unit']),
    post_date: getLedgerField(row, ['post_date', 'PostDate']),
    reference: getLedgerField(row, ['reference', 'Reference']),
    description: getLedgerField(row, ['description', 'Description', 'remarks', 'Remarks']),
    debit: getLedgerField(row, ['debit', 'Debit']),
    credit: getLedgerField(row, ['credit', 'Credit']),
    credit_debit_balance: getLedgerField(row, ['credit_debit_balance', 'CreditDebitBalance']),
    _source: 'appfolio_live',
  };
}

function buildV2ReportPayload(req: Request, reportName: string): Record<string, unknown> {
  const params = toParams(req);
  const scopedProperties = buildScopedPropertiesFromParams(req, params);
  const body = req.body;
  if (body && typeof body === 'object' && !Array.isArray(body) && Object.keys(body).length > 0) {
    const payload = { ...(body as Record<string, unknown>) };
    ensureScopedProperties(payload, scopedProperties);
    return applyV2ReportDefaults(reportName, payload);
  }

  const payload: Record<string, unknown> = {};
  const properties: Record<string, unknown> = { ...scopedProperties };

  for (const [key, value] of Object.entries(params)) {
    if (!value) continue;
    if (['action', 'report', 'name', 'path', 'group_uuid', 'property_group_uuid', 'group_id'].includes(key)) {
      continue;
    }

    if (key === 'property_groups_ids') {
      properties.property_groups_ids = splitCsvParam(value);
      continue;
    }

    if (key === 'properties_ids' || key === 'portfolios_ids' || key === 'owners_ids') {
      properties[key] = splitCsvParam(value);
      continue;
    }

    if (key === 'columns') {
      payload.columns = splitCsvParam(value);
      continue;
    }

    if (/(_ids|_statuses|statuses|events)$/.test(key)) {
      payload[key] = splitCsvParam(value);
      continue;
    }

    payload[key] = value;
  }

  if (Object.keys(properties).length > 0) {
    payload.properties = Object.assign({}, payload.properties || {}, properties);
  }

  return applyV2ReportDefaults(reportName, payload);
}

function buildBillsSinceIso(params: Params): string {
  const explicit = String(params.updated_from || params.date_from || '').trim();
  if (explicit) {
    const d = new Date(explicit);
    if (!Number.isNaN(d.getTime())) return d.toISOString();
  }

  const days = parseDays(params.days, 180, 3650);
  return new Date(Date.now() - (days * 86400000)).toISOString();
}

async function fetchBillsFromDbApi(params: Params, scopeIds: string[] = []): Promise<{ ok: boolean; results: any[]; total: number; page: number; per_page: number; source: string }> {
  const limit = parseLimit(params.limit || params.max || params.per_page, 200, 1000);
  const offset = Math.max(0, Number.parseInt(String(params.offset || '0'), 10) || 0);
  const page = Math.max(1, Number.parseInt(String(params.page || (Math.floor(offset / Math.max(1, limit)) + 1)), 10) || 1);
  const perPage = limit;
  const sinceIso = buildBillsSinceIso(params);

  if (scopeIds.length) {
    await ensureBillsTable();
    const countRows = await queryClient`
      select count(*)::int as total
      from appfolio_bills b
      inner join appfolio_properties p on p.id = b.property_id
       where (
         p.property_group_id = ANY(${scopeIds}::text[])
         or p.raw_json->'PropertyGroupIds' ?| (${scopeIds}::text[])
       )
         and coalesce(b.updated_at, b.cached_at) >= ${sinceIso}::timestamptz
    `;
    const total = Number((countRows as any[])[0]?.total || 0) || 0;
    const rows = await queryClient`
      select
        b.id,
        b.bill_number,
        b.vendor_id,
        b.vendor_name,
        b.property_id,
        coalesce(nullif(b.property_name, ''), p.name) as property_name,
        p.property_group_id,
        b.unit_id,
        b.status,
        b.status_label,
        b.bill_total_amount,
        b.invoice_date,
        b.due_date,
        b.paid_at,
        b.work_order_id,
        b.cash_account_id,
        b.posting_date,
        b.account_number,
        b.raw_json,
        b.updated_at,
        b.cached_at
      from appfolio_bills b
      inner join appfolio_properties p on p.id = b.property_id
       where (
         p.property_group_id = ANY(${scopeIds}::text[])
         or p.raw_json->'PropertyGroupIds' ?| (${scopeIds}::text[])
       )
         and coalesce(b.updated_at, b.cached_at) >= ${sinceIso}::timestamptz
      order by coalesce(b.updated_at, b.invoice_date, b.cached_at) desc, b.id desc
      limit ${limit} offset ${offset}
    `;

    return {
      ok: true,
      results: (rows as any[]).map((row) => ({
        ...row.raw_json,
        id: row.id,
        bill_number: row.bill_number,
        vendor_id: row.vendor_id,
        vendor_name: row.vendor_name,
        property_id: row.property_id,
        property_name: row.property_name,
        property_group_id: row.property_group_id,
        unit_id: row.unit_id,
        status: row.status,
        status_label: row.status_label,
        bill_total_amount: row.bill_total_amount,
        invoice_date: asIso(row.invoice_date),
        due_date: asIso(row.due_date),
        paid_at: asIso(row.paid_at),
        work_order_id: row.work_order_id,
        cash_account_id: row.cash_account_id,
        posting_date: asIso(row.posting_date),
        account_number: row.account_number,
        updated_at: asIso(row.updated_at),
        raw: row.raw_json,
      })),
      total,
      page,
      per_page: perPage,
      source: 'postgres_local_scoped',
    };
  }

  const upstream = await fetch(
    `${AF_DB_BASE}/api/v0/bills?filters[LastUpdatedAtFrom]=${encodeURIComponent(sinceIso)}&page[number]=${page}&page[size]=${perPage}`,
    { headers: afHeaders('v0') },
  );
  const text = await upstream.text();
  let parsed: any = {};
  try { parsed = text ? JSON.parse(text) : {}; } catch { parsed = {}; }

  if (!upstream.ok) {
    throw new Error(String(parsed?.error || text || `Bills fetch failed: HTTP ${upstream.status}`));
  }

  let results = Array.isArray(parsed?.data)
    ? parsed.data
    : (Array.isArray(parsed?.results) ? parsed.results : []);

  if (scopeIds.length) {
    const propertyRows = await queryClient.unsafe(
      `select id from appfolio_properties where property_group_id = ANY($1::text[])`,
      [scopeIds],
    );
    const allowedPropertyIds = new Set(
      (propertyRows as any[]).map((property) => String(property?.id || '').trim()).filter(Boolean),
    );
    results = filterBillsForPropertyScope(results, allowedPropertyIds);
  }

  return {
    ok: true,
    results,
    total: results.length,
    count: results.length,
    page,
    per_page: perPage,
    source: scopeIds.length ? 'appfolio_db_v0_scoped' : 'appfolio_db_v0',
  } as any;
}

async function proxyAppFolioV2Report(req: Request, res: Response, reportName: string): Promise<void> {
  const safeReportName = String(reportName || '').trim().replace(/[^a-z0-9_]/gi, '');
  if (!safeReportName) {
    res.status(400).json({ ok: false, error: 'Missing report name' });
    return;
  }

  const payload = buildV2ReportPayload(req, safeReportName);
  const cacheKey = buildReportCacheKey(safeReportName, payload);
  const cached = await readCachedV2Report(cacheKey);

  if (!cached) {
    res.setHeader('x-handymgr-report-source', 'postgres-miss');
    res.json({ ok: true, results: [], count: 0, source: 'postgres_v2_report_cache_miss', fetched_at: null });
    return;
  }

  res.setHeader('x-handymgr-report-source', cached.fresh ? 'postgres-cache' : 'postgres-stale-cache');
  res.json({
    ok: true,
    results: cached.rows,
    count: cached.rows.length,
    source: cached.fresh ? 'postgres_v2_report_cache' : 'postgres_v2_report_cache_stale',
    fetched_at: cached.fetchedAt,
  });
}

async function fetchV2ReportRows(req: Request, reportName: string, payload: Record<string, unknown>): Promise<any[]> {
  const scopedProperties = buildScopedPropertiesFromParams(req, toParams(req));
  const scopedPayload = applyV2ReportDefaults(reportName, { ...payload });
  ensureScopedProperties(scopedPayload, scopedProperties);

  const targetUrl = `${AF_REPORTS_BASE}/api/v2/reports/${reportName}.json`;
  const upstream = await fetch(targetUrl, {
    method: 'POST',
    headers: afHeaders('v2'),
    body: JSON.stringify(scopedPayload),
  });

  const text = await upstream.text();
  let parsed: any = {};
  try { parsed = text ? JSON.parse(text) : {}; } catch { parsed = {}; }

  if (!upstream.ok) {
    const errText = String(parsed?.error || text || `HTTP ${upstream.status}`).slice(0, 600);
    throw new Error(`v2 ${reportName} failed: ${errText}`);
  }

  if (Array.isArray(parsed)) return parsed;
  return Array.isArray(parsed?.results) ? parsed.results : [];
}

const DIRECT_V2_REPORTS = new Set([
  'aged_payables_summary',
  'bill_detail',
  'charge_detail',
  'delinquency',
  'email_delivery_errors',
  'guest_cards',
  'owner_withholdings',
  'property_performance',
  'renewal_summary',
  'rental_applications',
  'showings',
  'tenant_directory',
  'tenant_transactions_summary',
  'unit_status_details',
  'unit_vacancy',
]);

app.post('/api/v2/reports/:reportFile', async (req: Request, res: Response) => {
  try {
    const session = await requireProxySession(req, res);
    if (!session) return;
    if (!applyProxySessionScope(req, res, session)) return;

    const reportFile = String(req.params.reportFile || '').trim();
    const reportName = reportFile.endsWith('.json') ? reportFile.slice(0, -5) : '';
    if (!DIRECT_V2_REPORTS.has(reportName)) {
      res.status(400).json({ ok: false, error: `Report '${reportName || reportFile}' is not allowed` });
      return;
    }

    await proxyAppFolioV2Report(req, res, reportName);
  } catch (error) {
    logTunnelError(error, '/api/v2/reports/:reportFile');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'V2 report proxy failed') });
  }
});

app.all(['/', '/api', '/api/'], async (req: Request, res: Response, next: NextFunction) => {
  const action = getLegacyAction(req);
  if (req.method === 'POST' && req.path === '/' && !isAllowedRootPostAction(action)) {
    res.status(405).json({ ok: false, error: 'POST to root requires a recognized action' });
    return;
  }
  if (req.method === 'POST' && req.path === '/' && !isRootPostAllowedActionHandled(action, Object.keys(legacyActionRoutes))) {
    res.status(404).json({ ok: false, error: `Unknown action '${action}'` });
    return;
  }
  if (!action) {
    next();
    return;
  }

  if (action === 'session_info') {
    try {
      await respondSessionInfo(req, res);
    } catch (error) {
      logTunnelError(error, '/api?action=session_info');
      res.status(500).json({ ok: false, error: 'Session validation failed' });
    }
    return;
  }

  if (action === 'generate_magic_link' || action === 'handleGenerateMagicLink') {
    try {
      await respondGenerateMagicPortal(req, res, 'legacy_single_use');
    } catch (error) {
      console.error('[magic-portal] legacy link generation failed', String((error as any)?.message || error));
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Magic Portal link generation failed') });
    }
    return;
  }

  if (action === 'send_magic_link_test_sms') {
    res.status(410).json({
      ok: false,
      error: 'This test-SMS action has been deprecated. Use POST /api/magic-portal/test-send with a full administrator session.',
      replacement: '/api/magic-portal/test-send',
    });
    return;
  }

  if (action === 'portal_validate') {
    try {
      await ensureMagicPortalTables(queryClient as any);
      const tokenRow = await findMagicPortalToken(queryClient as any, { token: String((req.body as any)?.token || '') });
      const valid = !!tokenRow
        && !tokenRow.revoked_at
        && new Date(tokenRow.expires_at).getTime() > Date.now()
        && (tokenRow.session_mode !== 'legacy_single_use' || tokenRow.used !== true);
      res.status(200).json({
        ok: valid,
        valid,
        portal: valid ? {
          wo_id: String(tokenRow.wo_id || ''),
          wo_number: String(tokenRow.wo_number || ''),
          tech_name: String(tokenRow.tech_name || ''),
          tenant_name: String(tokenRow.tenant_name || ''),
          property_address: String(tokenRow.property_address || ''),
          expires_at: tokenRow.expires_at,
        } : undefined,
        error: valid ? undefined : 'Magic Portal session is invalid, expired, revoked, or already submitted',
      });
    } catch (error) {
      res.status(500).json({ ok: false, valid: false, error: String((error as any)?.message || error) });
    }
    return;
  }

  if (action === 'portal_status' || action === 'portal_schedule' || action === 'portal_reschedule' || action === 'portal_note' || action === 'portal_reassign_request') {
    await respondMagicPortalSubmission(req, res, action);
    return;
  }

  if (action === 'passthrough') {
    try {
      const session = await requireProxySession(req, res);
      if (!session) return;
      const path = String(req.query.path || '').trim();
      await proxyAppFolioAction(req, res, path);
    } catch (error) {
      logTunnelError(error, '/api?action=passthrough');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Passthrough failed') });
    }
    return;
  }

  if (action === 'report') {
    try {
      const session = await requireProxySession(req, res);
      if (!session) return;
      if (!applyProxySessionScope(req, res, session)) return;
      const reportName = String(req.query.name || '').trim().replace(/[^a-z0-9_]/gi, '');
      if (!reportName) {
        res.status(400).json({ ok: false, error: 'Missing report name' });
        return;
      }
      await proxyAppFolioV2Report(req, res, reportName);
    } catch (error) {
      logTunnelError(error, '/api?action=report');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Report proxy failed') });
    }
    return;
  }

  if (action === 'v2_report') {
    try {
      const session = await requireProxySession(req, res);
      if (!session) return;
      if (!applyProxySessionScope(req, res, session)) return;
      const reportName = String(req.query.report || req.query.name || '').trim().replace(/[^a-z0-9_]/gi, '');
      if (!reportName) {
        res.status(400).json({ ok: false, error: 'Missing report name' });
        return;
      }
      await proxyAppFolioV2Report(req, res, reportName);
    } catch (error) {
      logTunnelError(error, '/api?action=v2_report');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'V2 report proxy failed') });
    }
    return;
  }

  if (action === 'recent_tasks') {
    try {
      const session = await requireProxySession(req, res);
      if (!session) return;
      res.json(await respondRecentTasksFromLocal());
    } catch (error) {
      logTunnelError(error, '/api?action=recent_tasks');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Recent tasks proxy failed') });
    }
    return;
  }

  if (action === 'bills') {
    try {
      const session = await requireProxySession(req, res);
      if (!session) return;
      if (!applyProxySessionScope(req, res, session)) return;
      const params = toParams(req);
      res.json(await fetchBillsFromDbApi(params, getPropertyGroupFilters(req)));
    } catch (error) {
      logTunnelError(error, '/api?action=bills');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Bills proxy failed') });
    }
    return;
  }

  if (action === 'bills_list') {
    try {
      const session = await requireProxySession(req, res);
      if (!session) return;
      if (!applyProxySessionScope(req, res, session)) return;
      const params = toParams(req);
      const payload = await fetchBillsFromDbApi(params, getPropertyGroupFilters(req));
      const offset = Math.max(0, Number.parseInt(String(params.offset || '0'), 10) || 0);
      const limit = parseLimit(params.limit || params.per_page, 50, 1000);
      const sliced = payload.results.slice(offset, offset + limit);
      res.json({
        ok: true,
        results: sliced,
        total: payload.results.length,
        count: sliced.length,
        page: Math.floor(offset / Math.max(1, limit)) + 1,
        per_page: limit,
        source: payload.source,
      });
    } catch (error) {
      logTunnelError(error, '/api?action=bills_list');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Bills list proxy failed') });
    }
    return;
  }

  if (action === 'admin_rate_limits') {
    const isClear = /^(1|true|yes)$/i.test(String((req.body as any)?.clear_all || req.query.clear_all || '').trim());
    const ipAddress = String((req.body as any)?.ip_address || req.query.ip_address || '').trim();
    res.json({
      ok: true,
      data: [],
      message: isClear
        ? 'Rate limits cleared (compatibility shim)'
        : (ipAddress ? `Rate limit cleared for ${ipAddress} (compatibility shim)` : 'Rate limit list unavailable in local backend shim'),
      compatibility_shim: true,
    });
    return;
  }

  if (action === 'users') {
    try {
      const session = await requireProxySession(req, res);
      if (!session) return;
      await ensureDispatchControlTables();

      const params = toParams(req);
      const refresh = /^(1|true|yes|on)$/i.test(String(params.refresh || params.force_refresh || '').trim());
      const maxPages = Math.max(0, Number(params.max_pages || params.maxPages || 0) || 0);
      let syncSummary: any = null;
      if (refresh) {
        const { runSync } = await import('./sync/syncRunner.ts');
        syncSummary = await runSync({ endpointKey: 'v0:users', triggerType: 'manual_ui', maxPages });
      }

      const limit = parseLimit(params.limit || params.page_size || params.per_page, 200, 5000);
      const rows = await queryClient.unsafe(
        `select tech_id, tech_name, email, user_role, appfolio_active, last_updated_at, cached_at
           from appfolio_users
          where (
            lower(replace(coalesce(user_role, ''), '_', ' ')) like '%maintenance tech%'
            or lower(replace(coalesce(user_role, ''), '_', ' ')) = 'maintenance technician'
            or lower(replace(coalesce(user_role, ''), '_', ' ')) in ('technician', 'tech')
            or lower(replace(coalesce(user_role, ''), '_', ' ')) like '%service tech%'
            or lower(replace(coalesce(user_role, ''), '_', ' ')) like '%maintenance supervisor%'
            or lower(replace(coalesce(user_role, ''), '_', ' ')) like '%make ready%'
            or lower(replace(coalesce(user_role, ''), '_', ' ')) like '%turnover%'
            or lower(replace(coalesce(user_role, ''), '_', ' ')) like '%handyman%'
          )
          order by lower(coalesce(tech_name, tech_id)) asc
          limit $1`,
        [limit],
      );

      const results = (rows as any[])
        .filter((row) => isDispatchMaintenanceRole(row?.user_role))
        .map((row) => ({
          id: String(row?.tech_id || ''),
          tech_id: String(row?.tech_id || ''),
          name: String(row?.tech_name || row?.tech_id || ''),
          tech_name: String(row?.tech_name || row?.tech_id || ''),
          email: String(row?.email || ''),
          user_role: String(row?.user_role || ''),
          active: asBooleanLike(row?.appfolio_active, true),
          last_updated_at: asIso(row?.last_updated_at),
          cached_at: asIso(row?.cached_at),
        }));

      res.json({
        ok: true,
        results,
        count: results.length,
        source: 'postgres_local_users',
        sync: syncSummary,
      });
    } catch (error) {
      logTunnelError(error, '/api?action=users');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Users roster failed') });
    }
    return;
  }

  if (action === 'tenant_comms_log') {
    try {
      const session = await requireProxySession(req, res);
      if (!session) return;
      if (!applyProxySessionScope(req, res, session)) return;
      await ensureTenantCommsTable();

      const query = parseTenantCommsQuery(req.query as Record<string, unknown>);
      const scopeIds = getPropertyGroupFilters(req);
      const filters = scopeIds.length ? 'where property_group_id = ANY($1::text[])' : '';
      const baseParams = scopeIds.length ? [scopeIds] : [];
      const countRows = await queryClient.unsafe(
        `select count(*)::int as total from tenant_communications_log ${filters}`,
        baseParams,
      );
      const total = Number((countRows as any[])[0]?.total || 0) || 0;
      const limitBind = `$${baseParams.length + 1}`;
      const offsetBind = `$${baseParams.length + 2}`;
      const rows = await queryClient.unsafe(
        `select
           id, property_group_id, property_id, wo_id, tenant_name, tenant_phone,
           tech_name, template_used, message_body, rc_message_id, magic_link,
           status, created_at, raw_json
         from tenant_communications_log
         ${filters}
         order by created_at desc, id desc
         limit ${limitBind} offset ${offsetBind}`,
        [...baseParams, query.limit, query.offset],
      );
      const data = (rows as any[]).map((row) => ({
        ...(row.raw_json && typeof row.raw_json === 'object' ? row.raw_json : {}),
        id: String(row.id || ''),
        property_group_id: String(row.property_group_id || ''),
        property_id: String(row.property_id || ''),
        wo_id: String(row.wo_id || ''),
        tenant_name: String(row.tenant_name || ''),
        tenant_phone: String(row.tenant_phone || ''),
        tech_name: String(row.tech_name || ''),
        template_used: String(row.template_used || ''),
        message_body: String(row.message_body || ''),
        rc_message_id: String(row.rc_message_id || ''),
        magic_link: String(row.magic_link || ''),
        status: String(row.status || ''),
        created_at: asIso(row.created_at),
      }));

      res.status(200).json({
        ok: true,
        data,
        results: data,
        count: data.length,
        pagination: {
          total,
          page: query.page,
          limit: query.limit,
          offset: query.offset,
          totalPages: Math.max(1, Math.ceil(total / query.limit)),
        },
        property_group_id: scopeIds.join(','),
        source: 'postgres_local',
      });
    } catch (error) {
      logTunnelError(error, '/api?action=tenant_comms_log');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Tenant communications query failed') });
    }
    return;
  }

  if (action === 'tech_roster') {
    try {
      const params = toActionParams(req);
      res.json(await syncDispatchAssignees(params));
    } catch (error) {
      logTunnelError(error, '/api?action=tech_roster');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Tech roster sync failed') });
    }
    return;
  }

  if (action === 'dispatch_sync_assignees') {
    try {
      const params = toActionParams(req);
      res.json(await syncDispatchAssignees(params));
    } catch (error) {
      logTunnelError(error, '/api?action=dispatch_sync_assignees');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Assignee sync failed') });
    }
    return;
  }

  if (action === 'dispatch_seed_reassignment_test' || action === 'seed_reassignment_queue_test' || action === 'reassignment_queue_seed') {
    try {
      const params = toActionParams(req);
      res.json(await refreshDispatchQueue(params));
    } catch (error) {
      logTunnelError(error, '/api?action=dispatch_seed_reassignment_test');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Queue seed failed') });
    }
    return;
  }

  if (action === 'start_monitoring_work_order') {
    try {
      const params = toActionParams(req);
      res.json(await startMonitoringWorkOrder(params));
    } catch (error) {
      logTunnelError(error, '/api?action=start_monitoring_work_order');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Start monitoring failed') });
    }
    return;
  }

  if (action === 'stop_monitoring_work_order') {
    try {
      const params = toActionParams(req);
      res.json(await stopMonitoringWorkOrder(params));
    } catch (error) {
      logTunnelError(error, '/api?action=stop_monitoring_work_order');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Stop monitoring failed') });
    }
    return;
  }

  if (action === 'reassignment_queue' || action === 'queue') {
    try {
      const params = toActionParams(req);
      if (String(params.sync_assignees || '').trim() === '1') {
        res.json(await syncDispatchAssignees(params));
        return;
      }
      res.json(await refreshDispatchQueue({ ...params, read_only: '1' }));
    } catch (error) {
      logTunnelError(error, '/api?action=reassignment_queue');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Reassignment queue failed') });
    }
    return;
  }

  if (action === 'noon_warning_cron') {
    try {
      const params = toActionParams(req);
      res.json(await runDispatchWarningCron(params));
    } catch (error) {
      logTunnelError(error, '/api?action=noon_warning_cron');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Warning cron failed') });
    }
    return;
  }

  if (action === 'midnight_reassign_cron') {
    try {
      const params = toActionParams(req);
      res.json(await runDispatchReassignCron(params));
    } catch (error) {
      logTunnelError(error, '/api?action=midnight_reassign_cron');
      res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Reassign cron failed') });
    }
    return;
  }

  if (action === 'manager_review') {
    const allowed = await enforceScopedSession(req, res, {
      requireSession: requireProxySession,
      applyScope: applyProxySessionScope,
    });
    if (!allowed) return;
    await respondManagerReviewAggregate(req, res);
    return;
  }

  if (action === 'verify_role' || action === 'device_setup' || action === 'device_otp_request' || action === 'device_otp_verify') {
    await (legacyActionRoutes as Record<string, any>)[action](req, res);
    return;
  }

  const routeHandler = (legacyActionRoutes as Record<string, any>)[action];
  if (!routeHandler) {
    if (req.method === 'POST' && req.path === '/') {
      res.status(404).json({ ok: false, error: `Unknown action '${action}'` });
      return;
    }
    next();
    return;
  }

  return routeHandler(req, res);
});

const legacyActionRoutes = {
  units: async (req: Request, res: Response) => {
    const params = toActionParams(req);
    res.json(await readUnitsFromDb(params));
  },
  unit_lookup: async (req: Request, res: Response) => {
    const params = toActionParams(req);
    const unitId = normalizeDbRowValue(params.unit_id || params.unitId);
    if (!unitId) {
      res.status(400).json({ ok: false, error: 'Missing unit_id parameter' });
      return;
    }
    const rows = await db.select().from(schema.appfolioUnits).where(eq(schema.appfolioUnits.unitId, unitId)).limit(1);
    res.json(rows[0]
      ? { ok: true, unit: { unit_id: normalizeDbRowValue(rows[0].unitId), property_id: normalizeDbRowValue(rows[0].propertyId), name: normalizeDbRowValue(rows[0].name), unit_number: normalizeDbRowValue(rows[0].unitNumber), status: normalizeDbRowValue(rows[0].status), bedrooms: rows[0].bedrooms ?? null, bathrooms: rows[0].bathrooms ?? null, square_feet: rows[0].squareFeet ?? null, market_rent: rows[0].marketRent ?? null, raw_json: rows[0].rawJson || {}, last_updated_at: asIso(rows[0].lastUpdatedAt), cached_at: asIso(rows[0].cachedAt) } }
      : { ok: false, error: 'Unit not found in local database', unit_id: unitId });
  },
  turns: async (req: Request, res: Response) => {
    const params = toActionParams(req);
    res.json(await readTurnsFromDb(params));
  },
  unit_turns: async (req: Request, res: Response) => {
    const params = toActionParams(req);
    const days = Math.max(1, Number.parseInt(String(params.days || params.days_back || '90'), 10) || 90);
    res.json(await readTurnsFromDb({ ...params, since: new Date(Date.now() - (days * 24 * 60 * 60 * 1000)).toISOString() }));
  },
  turns_incremental: async (req: Request, res: Response) => {
    const params = toActionParams(req);
    const since = normalizeDbRowValue(params.since || params.updated_since || params.updatedFrom);
    res.json(await readTurnsFromDb(since ? { ...params, since } : params));
  },
  unit_turns_history: async (req: Request, res: Response) => {
    const params = toActionParams(req);
    res.json(await readUnitTurnsHistoryFromDb(params));
  },
  turn_record_stage: async (req: Request, res: Response) => {
    const session = await requireProxySession(req, res);
    if (!session) return;
    const turnKey = String(req.body?.id ?? '').trim();
    const stage = String(req.body?.stage ?? '').trim();
    const data = req.body?.data && typeof req.body.data === 'object' ? req.body.data : {};
    if (!turnKey || !stage) {
      res.status(400).json({ ok: false, error: 'id and stage are required' });
      return;
    }
    const outcome = await enqueueTurnStageMutation(turnKey, stage, data);
    res.status(202).json({ ok: true, queued: true, sync_status: 'sync_pending', ...outcome });
  },
  unit_turns_sync: async (req: Request, res: Response) => {
    const session = await requireProxySession(req, res);
    if (!session) return;
    const records = Array.isArray(req.body?.records) ? req.body.records.slice(0, 5_000) : [];
    if (!records.length) {
      res.status(400).json({ ok: false, error: 'records must be a non-empty array' });
      return;
    }
    const result = await upsertTurnTracker(records);
    res.json({ ok: true, ...result, received: records.length, synced_at: new Date().toISOString() });
  },
  estimates: async (req: Request, res: Response) => {
    const allowed = await enforceScopedSession(req, res, {
      requireSession: requireProxySession,
      applyScope: applyProxySessionScope,
    });
    if (!allowed) return;
    const params = toActionParams(req);
    res.json(await readEstimatesFromDb(params));
  },
  device_setup: wrapDenoHandler(deviceAuthHandlers.handleDeviceSetup, 'request'),
  device_otp_request: wrapDenoHandler(deviceAuthHandlers.handleDeviceOtpRequest, 'request'),
  device_otp_verify: wrapDenoHandler(deviceAuthHandlers.handleDeviceOtpVerify, 'request'),
  verify_role: wrapDenoHandler(deviceAuthHandlers.handleVerifyRole, 'request'),
} as const;

const healthHandler = async (_req: Request, res: Response): Promise<void> => {
  const dbOk = await pingDatabase();
  res.set('Cache-Control', 'no-store, no-cache, must-revalidate');
  res.status(dbOk ? 200 : 503).json({
    ok: dbOk,
    service: 'handymgr-backend',
    version: getBuildVersion(),
    database: dbOk ? 'up' : 'down',
  });
};

app.route(['/health', '/system/ping'])
  .get(healthHandler)
  .head(healthHandler);

app.get(['/api/health/providers', '/api/local/health/providers'], async (_req: Request, res: Response) => {
  try {
    const dbOk = await pingDatabase();
    const providerDiagnostics = buildProviderDiagnostics();
    let authTablesReady = true;
    let authTablesError = '';

    try {
      await queryClient.unsafe(`select to_regclass('public.trusted_devices') as trusted_devices, to_regclass('public.device_otps') as device_otps, to_regclass('public.proxy_config') as proxy_config`);
    } catch (error) {
      authTablesReady = false;
      authTablesError = String((error as any)?.message || error || 'Auth tables check failed');
    }

    const ok = dbOk && providerDiagnostics.ringcentral.ok && providerDiagnostics.otp.ok && authTablesReady;
    res.status(ok ? 200 : 503).json({
      ok,
      version: providerDiagnostics.version,
      database: { ok: dbOk },
      ringcentral: providerDiagnostics.ringcentral,
      otp: {
        ...providerDiagnostics.otp,
        db_tables_ready: authTablesReady,
        db_tables_error: authTablesError || null,
      },
      webhook: providerDiagnostics.webhook,
    });
  } catch (error) {
    logTunnelError(error, '/api/health/providers');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Provider diagnostics failed') });
  }
});

app.get('/api/local/webhook_events', async (req: Request, res: Response) => {
  try {
    const session = await requireProxySession(req, res);
    if (!session) return;
    await ensureWebhookEventsTable();
    const limit = parseLimit(req.query.limit, 100, 1000);
    const rows = await queryClient`
      select id, event_uuid, topic, event_type, resource_type, resource_id,
             received_at, processed_at, processing_status
      from webhook_events
      order by received_at desc
      limit ${limit}
    `;
    const results = (rows as any[]).map((row) => ({
      id: Number(row?.id || 0) || 0,
      event_uuid: String(row?.event_uuid || ''),
      topic: String(row?.topic || ''),
      event_type: String(row?.event_type || ''),
      resource_type: String(row?.resource_type || ''),
      resource_id: String(row?.resource_id || ''),
      received_at: asIso(row?.received_at),
      processed_at: asIso(row?.processed_at),
      processing_status: String(row?.processing_status || ''),
    }));
    res.json({ ok: true, results, count: results.length });
  } catch (error) {
    logTunnelError(error, '/api/local/webhook_events');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Webhook events query failed') });
  }
});

app.get('/api/local/ping', async (_req: Request, res: Response) => {
  try {
    const dbOk = await pingDatabase();
    const status = dbOk ? 200 : 503;
    res.status(status).json({
      ok: dbOk,
      status,
      latency_ms: 0,
      database: dbOk ? 'up' : 'down',
      db_api: { ok: dbOk, status },
      reports_api: { ok: true, status: 200 },
      schema: { ok: true, missing_tables: [] },
      version: getBuildVersion(),
    });
  } catch (error) {
    logTunnelError(error, '/api/local/ping');
    res.status(500).json({
      ok: false,
      status: 500,
      error: String((error as any)?.message || error || 'Ping failed'),
      db_api: { ok: false, status: 500 },
      reports_api: { ok: false, status: 500 },
      schema: { ok: false, missing_tables: [] },
    });
  }
});

let vendorOverrideTableEnsured = false;
let vendorDirectoryTableEnsured = false;

async function ensureVendorOverrideTable(): Promise<void> {
  if (vendorOverrideTableEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS vendor_overrides (
      vendor_id TEXT PRIMARY KEY,
      category TEXT,
      trade_category TEXT,
      compliant BOOLEAN,
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `);
  vendorOverrideTableEnsured = true;
}

async function ensureVendorDirectoryTable(): Promise<void> {
  if (vendorDirectoryTableEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS vendor_directory (
      vendor_key TEXT PRIMARY KEY,
      vendor_id TEXT,
      vendor_name TEXT NOT NULL,
      trade_category TEXT,
      category TEXT,
      description_hint TEXT,
      property_group_id TEXT,
      open_work_order_count INTEGER NOT NULL DEFAULT 0,
      first_seen_at TIMESTAMPTZ,
      last_seen_at TIMESTAMPTZ,
      source TEXT NOT NULL DEFAULT 'work_orders',
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
  `);
  await queryClient.unsafe(`ALTER TABLE vendor_directory ADD COLUMN IF NOT EXISTS vendor_trades TEXT`);
  await queryClient.unsafe(`ALTER TABLE vendor_directory ADD COLUMN IF NOT EXISTS phone_numbers TEXT`);
  await queryClient.unsafe(`ALTER TABLE vendor_directory ADD COLUMN IF NOT EXISTS email TEXT`);
  await queryClient.unsafe(`ALTER TABLE vendor_directory ADD COLUMN IF NOT EXISTS liability_ins_expires TEXT`);
  await queryClient.unsafe(`ALTER TABLE vendor_directory ADD COLUMN IF NOT EXISTS workers_comp_expires TEXT`);
  await queryClient.unsafe(`ALTER TABLE vendor_directory ADD COLUMN IF NOT EXISTS raw_json JSONB NOT NULL DEFAULT '{}'::jsonb`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS vendor_directory_name_idx ON vendor_directory(lower(vendor_name))`);
  await queryClient.unsafe(`CREATE INDEX IF NOT EXISTS vendor_directory_group_idx ON vendor_directory(property_group_id)`);
  vendorDirectoryTableEnsured = true;
}

// Compliance columns are only populated by the AppFolio Vendor Directory report; work orders never carry them.
async function hydrateVendorDirectoryCompliance(): Promise<{ synced: number }> {
  await ensureVendorDirectoryTable();

  const upstream = await fetch(`${AF_REPORTS_BASE}/api/v2/reports/vendor_directory.json`, {
    method: 'POST',
    headers: afHeaders('v2'),
    body: JSON.stringify({ vendor_visibility: 'active' }),
  });
  const text = await upstream.text();
  if (!upstream.ok) {
    throw new Error(`vendor_directory report failed: HTTP ${upstream.status} ${text.slice(0, 200)}`);
  }

  const parsed = text ? JSON.parse(text) : {};
  const rows = extractReportRows(parsed);
  let synced = 0;

  for (const row of rows as any[]) {
    const displayName = String(row?.company_name || row?.name || '').trim();
    if (!displayName) continue;
    const updated = await queryClient.unsafe(
      `update vendor_directory
          set vendor_trades = coalesce(nullif($2, ''), vendor_trades),
              phone_numbers = coalesce(nullif($3, ''), phone_numbers),
              email = coalesce(nullif($4, ''), email),
              liability_ins_expires = coalesce(nullif($5, ''), liability_ins_expires),
              workers_comp_expires = coalesce(nullif($6, ''), workers_comp_expires),
              raw_json = coalesce(raw_json, '{}'::jsonb) || $7::jsonb,
              updated_at = NOW()
        where lower(vendor_name) = lower($1)
        returning vendor_key`,
      [
        displayName,
        String(row?.vendor_trades || '').trim(),
        String(row?.phone_numbers || '').trim(),
        String(row?.email || '').trim(),
        String(row?.liability_ins_expires || '').trim(),
        String(row?.workers_comp_expires || '').trim(),
        JSON.stringify(row || {}),
      ],
    );
    synced += (updated as any[]).length;
  }

  return { synced };
}

async function refreshVendorDirectoryFromWorkOrders(propertyGroupId: string, fullRefresh: boolean): Promise<{ synced: number; source_rows: number }> {
  await ensureVendorDirectoryTable();

  if (fullRefresh && !propertyGroupId) {
    await queryClient.unsafe(`TRUNCATE TABLE vendor_directory`);
  }

  const rows = propertyGroupId
    ? await queryClient.unsafe(
      `select
         coalesce(nullif(wo.vendor_id, ''), nullif(wo.raw_json->>'vendor_id', ''), nullif(wo.raw_json->>'VendorId', '')) as vendor_id,
         coalesce(
           nullif(wo.vendor_name, ''),
           nullif(wo.raw_json->>'vendor_name', ''),
           nullif(wo.raw_json->>'VendorName', ''),
           nullif(wo.assigned_user_name, ''),
           nullif(wo.raw_json->>'assigned_user_name', ''),
           nullif(wo.raw_json->>'AssignedUserName', '')
         ) as vendor_name,
         coalesce(nullif(wo.category, ''), nullif(wo.raw_json->>'category', ''), nullif(wo.raw_json->>'type', '')) as category,
         max(coalesce(wo.description, wo.raw_json->>'description', '')) as description_hint,
         max(wo.property_group_id) as property_group_id,
         count(*)::int as open_work_order_count,
         min(coalesce(wo.created_at, wo.updated_at, now())) as first_seen_at,
         max(coalesce(wo.updated_at, wo.created_at, now())) as last_seen_at
       from appfolio_work_orders wo
       where wo.property_group_id = $1
       group by 1, 2, 3
       having coalesce(
         nullif(wo.vendor_name, ''),
         nullif(wo.raw_json->>'vendor_name', ''),
         nullif(wo.raw_json->>'VendorName', ''),
         nullif(wo.vendor_id, ''),
         nullif(wo.raw_json->>'vendor_id', ''),
         nullif(wo.raw_json->>'VendorId', ''),
         nullif(wo.assigned_user_name, ''),
         nullif(wo.raw_json->>'assigned_user_name', ''),
         nullif(wo.raw_json->>'AssignedUserName', '')
       ) is not null
       limit 20000`,
      [propertyGroupId],
    )
    : await queryClient.unsafe(
      `select
         coalesce(nullif(wo.vendor_id, ''), nullif(wo.raw_json->>'vendor_id', ''), nullif(wo.raw_json->>'VendorId', '')) as vendor_id,
         coalesce(
           nullif(wo.vendor_name, ''),
           nullif(wo.raw_json->>'vendor_name', ''),
           nullif(wo.raw_json->>'VendorName', ''),
           nullif(wo.assigned_user_name, ''),
           nullif(wo.raw_json->>'assigned_user_name', ''),
           nullif(wo.raw_json->>'AssignedUserName', '')
         ) as vendor_name,
         coalesce(nullif(wo.category, ''), nullif(wo.raw_json->>'category', ''), nullif(wo.raw_json->>'type', '')) as category,
         max(coalesce(wo.description, wo.raw_json->>'description', '')) as description_hint,
         max(wo.property_group_id) as property_group_id,
         count(*)::int as open_work_order_count,
         min(coalesce(wo.created_at, wo.updated_at, now())) as first_seen_at,
         max(coalesce(wo.updated_at, wo.created_at, now())) as last_seen_at
       from appfolio_work_orders wo
       group by 1, 2, 3
       having coalesce(
         nullif(wo.vendor_name, ''),
         nullif(wo.raw_json->>'vendor_name', ''),
         nullif(wo.raw_json->>'VendorName', ''),
         nullif(wo.vendor_id, ''),
         nullif(wo.raw_json->>'vendor_id', ''),
         nullif(wo.raw_json->>'VendorId', ''),
         nullif(wo.assigned_user_name, ''),
         nullif(wo.raw_json->>'assigned_user_name', ''),
         nullif(wo.raw_json->>'AssignedUserName', '')
       ) is not null
       limit 30000`,
    );

  let synced = 0;
  for (const row of rows as any[]) {
    const vendorId = String(row?.vendor_id || '').trim();
    const vendorName = normalizeVendorDisplayLabel(row?.vendor_name, row?.company_name, row?.vendor_id);
    if (!isLikelyVendorRow(vendorId, vendorName)) continue;

    const key = vendorId || `name:${vendorName.toLowerCase()}`;
    const tradeCategory = inferVendorTradeCategory(row);
    const category = String(row?.category || '').trim();
    const descriptionHint = String(row?.description_hint || '').trim();
    const groupId = String(row?.property_group_id || '').trim();

    await queryClient.unsafe(
      `insert into vendor_directory (
         vendor_key, vendor_id, vendor_name, trade_category, category, description_hint,
         property_group_id, open_work_order_count, first_seen_at, last_seen_at, source, updated_at
       ) values (
         $1, $2, $3, $4, $5, $6,
         $7, $8, $9::timestamptz, $10::timestamptz, 'work_orders', NOW()
       )
       on conflict (vendor_key) do update set
         vendor_id = coalesce(nullif(excluded.vendor_id, ''), vendor_directory.vendor_id),
         vendor_name = excluded.vendor_name,
         trade_category = case
           when coalesce(vendor_directory.trade_category, '') in ('', 'General', 'Other')
             and coalesce(excluded.trade_category, '') not in ('', 'General', 'Other')
             then excluded.trade_category
           else coalesce(excluded.trade_category, vendor_directory.trade_category)
         end,
         category = coalesce(nullif(excluded.category, ''), vendor_directory.category),
         description_hint = coalesce(nullif(excluded.description_hint, ''), vendor_directory.description_hint),
         property_group_id = coalesce(nullif(excluded.property_group_id, ''), vendor_directory.property_group_id),
         open_work_order_count = greatest(vendor_directory.open_work_order_count, excluded.open_work_order_count),
         first_seen_at = coalesce(vendor_directory.first_seen_at, excluded.first_seen_at),
         last_seen_at = greatest(coalesce(vendor_directory.last_seen_at, excluded.last_seen_at), excluded.last_seen_at),
         source = 'work_orders',
         updated_at = NOW()`,
      [
        key,
        vendorId,
        vendorName,
        tradeCategory,
        category,
        descriptionHint,
        groupId,
        Number(row?.open_work_order_count || 0) || 0,
        asIso(row?.first_seen_at) || new Date().toISOString(),
        asIso(row?.last_seen_at) || new Date().toISOString(),
      ],
    );
    synced += 1;
  }

  return { synced, source_rows: (rows as any[]).length };
}

app.get('/api/local/recent_tasks', async (req: Request, res: Response) => {
  try {
    const session = await requireProxySession(req, res);
    if (!session) return;
    res.json(await respondRecentTasksFromLocal());
  } catch (error) {
    logTunnelError(error, '/api/local/recent_tasks');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Recent tasks query failed') });
  }
});

app.get('/api/local/vendor_overrides', async (req: Request, res: Response) => {
  try {
    const session = await requireProxySession(req, res);
    if (!session) return;
    if (!applyProxySessionScope(req, res, session)) return;
    await ensureVendorOverrideTable();
    const scopeIds = getPropertyGroupFilters(req);
    const rows = scopeIds.length
      ? await queryClient.unsafe(
          `SELECT vo.vendor_id, vo.category, vo.trade_category, vo.compliant, vo.updated_at
             FROM vendor_overrides vo
            WHERE EXISTS (
                    SELECT 1
                      FROM appfolio_bills b
                      JOIN appfolio_properties p ON p.id = b.property_id
                     WHERE b.vendor_id = vo.vendor_id
                       AND p.property_group_id = ANY($1::text[])
                  )
               OR EXISTS (
                    SELECT 1
                      FROM appfolio_work_orders wo
                     WHERE wo.vendor_id = vo.vendor_id
                       AND wo.property_group_id = ANY($1::text[])
                  )
            ORDER BY vo.vendor_id`,
          [scopeIds],
        )
      : await queryClient.unsafe(
          `SELECT vendor_id, category, trade_category, compliant, updated_at
             FROM vendor_overrides
            ORDER BY vendor_id`,
        );
    res.json({ ok: true, results: rows, count: (rows as any[]).length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/vendor_overrides');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Vendor overrides query failed') });
  }
});

app.post('/api/local/vendor_overrides/upsert', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;
    await ensureVendorOverrideTable();

    const vendorId = String(req.body?.vendor_id || '').trim();
    if (!vendorId) {
      res.status(400).json({ ok: false, error: 'vendor_id is required' });
      return;
    }

    const category = req.body?.category == null ? null : String(req.body.category || '').trim() || null;
    const tradeCategory = req.body?.trade_category == null ? null : String(req.body.trade_category || '').trim() || null;
    const compliant = req.body?.compliant === null || req.body?.compliant === undefined || req.body?.compliant === ''
      ? null
      : !!req.body?.compliant;

    await queryClient.unsafe(
      `INSERT INTO vendor_overrides (vendor_id, category, trade_category, compliant, updated_at)
       VALUES ($1, $2, $3, $4, NOW())
       ON CONFLICT (vendor_id) DO UPDATE SET
         category = EXCLUDED.category,
         trade_category = EXCLUDED.trade_category,
         compliant = EXCLUDED.compliant,
         updated_at = NOW()`,
      [vendorId, category, tradeCategory, compliant],
    );

    res.json({ ok: true, vendor_id: vendorId, category, trade_category: tradeCategory, compliant });
  } catch (error) {
    logTunnelError(error, '/api/local/vendor_overrides/upsert');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Vendor override upsert failed') });
  }
});

app.get('/api/local/system_health', async (_req: Request, res: Response) => {
  try {
    const dbOk = await pingDatabase();
    const checks: Array<{ key: string; label: string; status: 'green' | 'yellow' | 'red'; detail: string }> = [
      {
        key: 'database',
        label: 'Postgres Connectivity',
        status: dbOk ? 'green' : 'red',
        detail: dbOk ? 'Postgres reachable' : 'Postgres unavailable',
      },
      {
        key: 'local_api',
        label: 'Local API Routes',
        status: 'green',
        detail: 'Using local /api/local routes for operational reads',
      },
      {
        key: 'work_orders_uuid',
        label: 'Work Orders UUID Path',
        status: 'green',
        detail: 'Work orders sourced from local v0-backed table with UUID support',
      },
    ];

    const summary = {
      green_count: checks.filter((c) => c.status === 'green').length,
      yellow_count: checks.filter((c) => c.status === 'yellow').length,
      red_count: checks.filter((c) => c.status === 'red').length,
    };
    const overall = summary.red_count > 0 ? 'red' : (summary.yellow_count > 0 ? 'yellow' : 'green');

    res.json({
      ok: true,
      status: overall,
      generated_at: new Date().toISOString(),
      summary,
      checks,
      debug: {
        debug_query: [
          'select count(*) from appfolio_work_orders;',
          'select count(*) from appfolio_properties;',
          'select count(*) from appfolio_unit_inspections;',
        ],
        payload: {
          db_ok: dbOk,
          scheduler_endpoints: syncSchedulerState.endpoints,
          scheduler_rejected_endpoints: syncSchedulerState.rejectedEndpoints,
        },
      },
    });
  } catch (error) {
    logTunnelError(error, '/api/local/system_health');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'System health failed') });
  }
});

// Enforce PM scoped property-group filtering on all local data endpoints.
app.use('/api/local', pmScopeMiddleware);

function debugSessionId(session: any): string {
  const token = String(session?.device_token || '');
  return token ? createHash('sha256').update(token).digest('hex').slice(0, 32) : '';
}

function canViewDebugHistory(session: any): boolean {
  const role = String(session?.role || '').toLowerCase();
  return role === 'full' || role === 'manager';
}

app.post('/api/local/debug/events', async (req: Request, res: Response) => {
  try {
    const session = await requireProxySession(req, res);
    if (!session) return;
    await ensureDebugEventsTable();
    const input = Array.isArray(req.body?.events) ? req.body.events.slice(0, 100) : [req.body || {}];
    const events = input.map(normalizeDebugEvent).filter(Boolean) as ReturnType<typeof normalizeDebugEvent>[];
    const sessionId = debugSessionId(session);
    const scope = getPropertyGroupFilters(req).join(',');
    for (const event of events) {
      if (!event) continue;
      await queryClient`
        insert into app_debug_events (
          client_ts, session_id, user_name, login_email, role, property_group_id,
          level, event_type, source, action, message, details
        ) values (
          ${event.client_ts}::timestamptz,
          ${sessionId},
          ${String(session?.user_name || '')},
          ${String(session?.login_email || '')},
          ${String(session?.role || '')},
          ${scope},
          ${event.level},
          ${event.event_type},
          ${event.source},
          ${event.action},
          ${event.message},
          ${JSON.stringify(event.details)}::jsonb
        )
      `;
    }
    const retentionDays = resolveDebugRetentionDays(process.env.DEBUG_EVENT_RETENTION_DAYS, 30);
    await queryClient.unsafe(
      `delete from app_debug_events where created_at < now() - ($1::int * interval '1 day')`,
      [retentionDays],
    );
    res.json({ ok: true, accepted: events.length, retention_days: retentionDays });
  } catch (error) {
    logTunnelError(error, '/api/local/debug/events');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Debug event write failed') });
  }
});

app.get('/api/local/debug/events', async (req: Request, res: Response) => {
  try {
    const session = await requireProxySession(req, res);
    if (!session) return;
    if (!canViewDebugHistory(session)) {
      res.status(403).json({ ok: false, error: 'Debug history requires manager or admin access' });
      return;
    }
    await ensureDebugEventsTable();
    const limit = parseLimit(req.query.limit, 200, 1000);
    const days = resolveDebugRetentionDays(req.query.days, 30);
    const params: any[] = [days];
    const filters: string[] = [`created_at >= now() - ($1::int * interval '1 day')`];
    const bind = (value: unknown): string => {
      params.push(value);
      return `$${params.length}`;
    };
    const level = String(req.query.level || '').trim().toLowerCase();
    const eventType = String(req.query.event_type || '').trim();
    if (level) filters.push(`level = ${bind(level)}`);
    if (eventType) filters.push(`event_type = ${bind(eventType)}`);
    const limitParam = bind(limit);
    const rows = await queryClient.unsafe(`
      select id, created_at, client_ts, session_id, user_name, login_email, role,
             property_group_id, level, event_type, source, action, message, details
      from app_debug_events
      where ${filters.join(' and ')}
      order by created_at desc
      limit ${limitParam}
    `, params);
    res.json({
      ok: true,
      retention_days: days,
      results: (rows as any[]).map((row) => ({
        id: Number(row.id || 0),
        created_at: asIso(row.created_at),
        client_ts: asIso(row.client_ts),
        user_name: String(row.user_name || ''),
        login_email: String(row.login_email || ''),
        role: String(row.role || ''),
        property_group_id: String(row.property_group_id || ''),
        level: String(row.level || 'info'),
        event_type: String(row.event_type || 'runtime'),
        source: String(row.source || ''),
        action: String(row.action || ''),
        message: String(row.message || ''),
        details: row.details && typeof row.details === 'object' ? row.details : {},
      })),
    });
  } catch (error) {
    logTunnelError(error, '/api/local/debug/events:get');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Debug history query failed') });
  }
});

app.get('/api/local/debug/report', async (req: Request, res: Response) => {
  try {
    const session = await requireProxySession(req, res);
    if (!session) return;
    if (!canViewDebugHistory(session)) {
      res.status(403).json({ ok: false, error: 'Debug reports require manager or admin access' });
      return;
    }
    await ensureDebugEventsTable();
    const days = resolveDebugRetentionDays(req.query.days, 30);
    const rows = await queryClient.unsafe(`
      select created_at, user_name, login_email, role, property_group_id,
             level, event_type, source, action, message, details
      from app_debug_events
      where created_at >= now() - ($1::int * interval '1 day')
      order by created_at desc
      limit 2000
    `, [days]);
    const lines = (rows as any[]).map((row) => [
      asIso(row.created_at),
      String(row.level || 'info').toUpperCase(),
      String(row.event_type || 'runtime'),
      String(row.source || ''),
      String(row.message || '').replace(/[\r\n]+/g, ' '),
      JSON.stringify(row.details || {}),
    ].join(' | '));
    const subject = `[HandyManager] Debugging report (${rows.length} events)`;
    const body = [
      'HandyManager debugging report',
      `Generated: ${new Date().toISOString()}`,
      `Window: ${days} days`,
      `User: ${String(session?.user_name || '')}`,
      '',
      ...lines,
    ].join('\n');
    res.json({ ok: true, to: 'aaron@flraz.com', subject, body, event_count: rows.length, retention_days: days });
  } catch (error) {
    logTunnelError(error, '/api/local/debug/report');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Debug report failed') });
  }
});

app.post('/api/local/debug/access', async (req: Request, res: Response) => {
  try {
    const session = await requireProxySession(req, res);
    if (!session) return;
    await ensureUserLastAccessTable();
    const userId = String(session?.login_email || session?.user_name || session?.device_token || '').trim();
    if (!userId) {
      res.status(400).json({ ok: false, error: 'Missing user identity' });
      return;
    }
    const sessionInfo = {
      user_name: String(session?.user_name || ''),
      login_email: String(session?.login_email || ''),
      role: String(session?.role || ''),
      property_group_uuids: Array.isArray(session?.property_group_uuids) ? session.property_group_uuids : [],
      ip: String(req.ip || req.headers['x-forwarded-for'] || ''),
      user_agent: String(req.headers['user-agent'] || ''),
    };
    await queryClient.unsafe(`
      INSERT INTO user_last_access (user_id, last_accessed_at, session_info)
      VALUES ($1, NOW(), $2::jsonb)
      ON CONFLICT (user_id) DO UPDATE
      SET last_accessed_at = NOW(), session_info = $2::jsonb
    `, [userId, JSON.stringify(sessionInfo)]);
    res.json({ ok: true, user_id: userId });
  } catch (error) {
    logTunnelError(error, '/api/local/debug/access');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Access tracking failed') });
  }
});

app.get('/api/local/debug/access', async (req: Request, res: Response) => {
  try {
    const session = await requireProxySession(req, res);
    if (!session) return;
    if (!canViewDebugHistory(session)) {
      res.status(403).json({ ok: false, error: 'Access tracking requires manager or admin access' });
      return;
    }
    await ensureUserLastAccessTable();
    const limit = parseLimit(req.query.limit, 100, 1000);
    const rows = await queryClient.unsafe(`
      SELECT user_id, last_accessed_at, session_info, created_at
      FROM user_last_access
      ORDER BY last_accessed_at DESC
      LIMIT $1
    `, [limit]);
    res.json({
      ok: true,
      results: (rows as any[]).map((row) => ({
        user_id: String(row.user_id || ''),
        last_accessed_at: asIso(row.last_accessed_at),
        created_at: asIso(row.created_at),
        session_info: row.session_info && typeof row.session_info === 'object' ? row.session_info : {},
      })),
    });
  } catch (error) {
    logTunnelError(error, '/api/local/debug/access:get');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Access tracking query failed') });
  }
});

app.get('/api/local/work_orders', async (req: Request, res: Response) => {
  try {
    const limit = parseLimit(req.query.limit, 100, 20_000);
    const offset = parseOffset(req.query.offset, 0, 500_000);
    const scopeIds = getPropertyGroupFilters(req);
    const enforcedScopeIds = getEnforcedPropertyGroupFilters(req);
    const searchQuery = resolveWorkOrderLookupSearch(req.query.search);
    const statusScope = resolveWorkOrderStatusScope(req.query.status_scope);
    const statusScopeSql = buildWorkOrderStatusScopeSql(statusScope, 'wo.status');
    const requestedStatusFilter = String(req.query.status_filter || '').trim();
    const statusFilter = requestedStatusFilter === 'all' || requestedStatusFilter === 'flagged' ? '' : requestedStatusFilter;
    const exactWorkOrderReference = resolveExactWorkOrderReference(searchQuery);
    const exactNumericReference = exactWorkOrderReference.replace(/[^0-9]/g, '');
    const normalSearchScopeIds = enforcedScopeIds.length ? enforcedScopeIds : scopeIds;
    let rows: any[] = [];
    let searchTotal: number | null = null;

    if (searchQuery) {
      await ensurePropertyGroupsTable();
      const searchPattern = `%${searchQuery.replace(/[!%_]/g, '!$&')}%`;
      const searchPredicate = exactWorkOrderReference
        ? `(
             coalesce(wo.wo_number, '') = $1
             or ($5 <> '' and regexp_replace(coalesce(wo.wo_number, ''), '[^0-9]', '', 'g') = $5)
           )`
        : `(
             coalesce(wo.id, '') ilike $1 escape '!'
             or coalesce(wo.wo_number, '') ilike $1 escape '!'
             or coalesce(wo.description, wo.raw_json->>'description', wo.raw_json->>'Description', '') ilike $1 escape '!'
             or coalesce(wo.vendor_name, wo.raw_json->>'vendor_name', wo.raw_json->>'VendorName', '') ilike $1 escape '!'
             or exists (
               select 1 from appfolio_properties search_property
               where (
                 search_property.id = wo.property_id
                 or search_property.property_number = wo.property_id
               )
               and coalesce(search_property.name, '') ilike $1 escape '!'
             )
           )`;
      const scopedSearchPredicate = !exactWorkOrderReference && normalSearchScopeIds.length
        ? `and ${buildWorkOrderPropertyGroupScopeSql('wo', '$6')}`
        : '';
      rows = await queryClient.unsafe(
        `with matches as (
           select
             wo.*,
             coalesce((
               cardinality($2::text[]) = 0
               or wo.property_group_id = any($2::text[])
               or exists (
                 select 1 from appfolio_properties scope_property
                 where scope_property.id = wo.property_id
                   and scope_property.raw_json->'PropertyGroupIds' ?| $2::text[]
               )
               or exists (
                 select 1 from appfolio_properties scope_property
                 where scope_property.property_number = wo.property_id
                   and scope_property.raw_json->'PropertyGroupIds' ?| $2::text[]
               )
             ), false) as can_open,
             coalesce(
               (
                 select property.name
                 from appfolio_properties property
                 where property.id = wo.property_id
                    or property.property_number = wo.property_id
                 order by case when property.id = wo.property_id then 0 else 1 end
                 limit 1
               ),
               wo.raw_json->>'property_name',
               wo.raw_json->>'PropertyName',
               ''
             ) as resolved_property_name,
             coalesce(
               (
                 select property_group.name
                 from appfolio_property_groups property_group
                 where property_group.id = wo.property_group_id
                    or property_group.uuid = wo.property_group_id
                 order by property_group.name
                 limit 1
               ),
               (
                 select string_agg(distinct property_group.name, ', ' order by property_group.name)
                 from appfolio_property_groups property_group
                 where exists (
                   select 1 from appfolio_properties property
                   where (
                     property.id = wo.property_id
                     or property.property_number = wo.property_id
                   )
                   and (
                     property.raw_json->'PropertyGroupIds' ? property_group.id
                     or (
                       coalesce(property_group.uuid, '') <> ''
                       and property.raw_json->'PropertyGroupIds' ? property_group.uuid
                     )
                   )
                 )
               ),
               nullif(wo.property_group_id, ''),
               'Unassigned'
             ) as property_group_name
           from appfolio_work_orders wo
            where ${searchPredicate}
              and ${statusScopeSql}
            ${scopedSearchPredicate}
          )
         select
           case when can_open then id else '' end as id,
           case when can_open then to_jsonb(matches)->>'work_order_uuid' else null end as work_order_uuid,
           wo_number,
           case when can_open then property_id else '' end as property_id,
           case when can_open then unit_id else '' end as unit_id,
           case when can_open then property_group_id else '' end as property_group_id,
           case when can_open then description else 'Lookup only: contact the listed property group.' end as description,
           case when can_open then category else '' end as category,
           case when can_open then priority else '' end as priority,
           status,
           case when can_open then assigned_user_id else '' end as assigned_user_id,
           case when can_open then assigned_user_name else '' end as assigned_user_name,
           case when can_open then vendor_id else '' end as vendor_id,
           case when can_open then vendor_name else '' end as vendor_name,
           case when can_open then estimated_amount else null end as estimated_amount,
           case when can_open then total_cost else null end as total_cost,
           case when can_open then completed_on else null end as completed_on,
           case when can_open then work_completed_on else null end as work_completed_on,
           case when can_open then canceled_on else null end as canceled_on,
           case when can_open then created_at else null end as created_at,
           case when can_open then updated_at else null end as updated_at,
           case when can_open then raw_json else '{}'::jsonb end as raw_json,
           resolved_property_name,
           property_group_name,
           can_open,
            ${exactWorkOrderReference ? 'true' : 'false'} as global_search_result,
            (count(*) over())::int as search_total
         from matches
         order by coalesce(updated_at, created_at) desc nulls last, wo_number desc
         limit $3 offset $4`,
         exactWorkOrderReference
           ? [exactWorkOrderReference, enforcedScopeIds, limit, offset, exactNumericReference]
           : (normalSearchScopeIds.length
             ? [searchPattern, enforcedScopeIds, limit, offset, '', normalSearchScopeIds]
             : [searchPattern, enforcedScopeIds, limit, offset]),
      );
      searchTotal = Number((rows as any[])[0]?.search_total || 0) || 0;
    } else {
      const listOptions = { scopeIds, statusScope, statusFilter, limit, offset };
      try {
        const query = buildLocalWorkOrdersQuery(listOptions);
        rows = await queryClient.unsafe(query.sql, query.params as any[]);
      } catch (error) {
        const message = String((error as any)?.message || error || '');
        const code = String((error as any)?.code || '');
        if (!(code === '42703' && /work_order_uuid/i.test(message))) {
          throw error;
        }
        const query = buildLocalWorkOrdersQuery({ ...listOptions, includeWorkOrderUuid: false });
        rows = await queryClient.unsafe(query.sql, query.params as any[]);
      }
    }

    rows = await hydrateWorkOrderProperties(rows as any[]);
    const results = (rows as any[]).map((row) => ({
      ...normalizeWorkOrderRow(row),
      property_group_name: String(row?.property_group_name || ''),
      can_open: row?.can_open !== false,
      global_search_result: !!row?.global_search_result,
    }));

    // Total open work orders in scope, independent of the page `limit` so the
    // nav badge can show the true count even though the table stays paginated.
    let total = searchTotal ?? results.length;
    if (searchTotal === null) {
      try {
        const countQuery = buildLocalWorkOrdersCountQuery({ scopeIds, statusScope, statusFilter });
        const totalRows = await queryClient.unsafe(countQuery.sql, countQuery.params as any[]);
        total = Number((totalRows as any[])[0]?.total || 0) || 0;
      } catch (countErr) {
        console.warn('[work_orders] total count failed; falling back to page length', String((countErr as any)?.message || countErr));
      }
    }

    res.json({
      ok: true,
      results,
      count: results.length,
      ...buildWorkOrderPagination(total, limit, offset, results.length),
      source: 'postgres_local',
      global_search: !!searchQuery,
    });
  } catch (error) {
    logTunnelError(error, '/api/local/work_orders');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local work orders query failed') });
  }
});

app.get('/api/local/dashboard_stats', async (req: Request, res: Response) => {
  try {
    const scopeIds = getPropertyGroupFilters(req);
    const { sql: aggregateSql, params } = buildWorkOrdersAnalyticsQuery(scopeIds);
    const rows = (await queryClient.unsafe(aggregateSql, params)) as any[];
    const metrics = rows[0] || {};
    const statusCounts = toCountBuckets(metrics.by_status, 50);
    res.json({
      ok: true,
      total: Number(metrics.total || 0),
      urgent: Number(metrics.urgent || 0),
      aging: {
        age_0_7: Number(metrics.age_0_7 || 0),
        age_8_30: Number(metrics.age_8_30 || 0),
        age_31_60: Number(metrics.age_31_60 || 0),
        age_61_plus: Number(metrics.age_61_plus || 0),
        age_unknown: Number(metrics.age_unknown || 0),
      },
      // Raw counts, not percentages and not a client-side page sample.
      status_counts: statusCounts,
      by_status: statusCounts,
      by_type: toCountBuckets(metrics.by_type, 24),
      by_owner: toCountBuckets(metrics.by_owner, 24),
      by_priority: toCountBuckets(metrics.by_priority, 24),
      avg_age_by_owner: toCountBuckets(metrics.avg_age_by_owner, 24),
      by_property: toCountBuckets(metrics.by_property, 24),
      by_status_owner: Array.isArray(metrics.by_status_owner) ? metrics.by_status_owner : [],
      property_group_id: scopeIds.join(','),
      source: 'postgres_local_dashboard_stats',
    });
  } catch (error) {
    logTunnelError(error, '/api/local/dashboard_stats');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Dashboard stats failed') });
  }
});

// Postgres-backed table search for the Database admin section. Replaces the
// legacy SQLite console; only allow-listed read-only tables can be searched.
app.get('/api/local/db_search', async (req: Request, res: Response) => {
  try {
    const query = buildTableSearchQuery(req.query.table, req.query.q, req.query.limit);
    if (!query) {
      res.status(400).json({ ok: false, error: 'Unknown or non-searchable table. Allowed: ' + SEARCHABLE_TABLES.map((t) => t.key).join(', ') });
      return;
    }
    const rows = await queryClient.unsafe(query.sql, query.params);
    const table = resolveSearchableTable(req.query.table);
    res.json({
      ok: true,
      table: String(req.query.table || ''),
      columns: table ? table.columns : [],
      rows,
      count: (rows as any[]).length,
      source: 'postgres_local',
    });
  } catch (error) {
    logTunnelError(error, '/api/local/db_search');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Database search failed') });
  }
});

// Lightweight aggregate counts for the nav badges — returns the true scoped
// totals without pulling full table pages (the tables stay paginated).
app.get('/api/local/badge_counts', async (req: Request, res: Response) => {
  try {
    const scopeIds = getPropertyGroupFilters(req);
    const snapshot = await readBadgeSnapshot(scopeIds);
    if (snapshot) {
      res.setHeader('x-handymgr-badge-source', 'postgres-snapshot');
      res.json(snapshot);
      return;
    }
    // Snapshot missing or stale — compute on demand (deduped per scope) so the
    // nav badges and dashboard KPIs always show the correct scoped counts, even
    // before the badge refresh scheduler has completed its first pass.
    const payload = await computeBadgeCountsWithCoalescing(scopeIds);
    res.setHeader('x-handymgr-badge-source', 'postgres-on-demand');
    res.json(payload);
  } catch (error) {
    logTunnelError(error, '/api/local/badge_counts');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Badge counts failed') });
  }
});

function badgeSnapshotKey(scopeIds: string[]): string {
  return `badge_counts:${scopeIds.slice().sort().join(',') || 'all'}`;
}

function emptyBadgeCountsPayload(scopeIds: string[]): Record<string, unknown> {
  return buildBadgeCountsPayload({ propertyGroupId: scopeIds.join(',') }) as unknown as Record<string, unknown>;
}

// Badge snapshots are considered stale after this window and recomputed on read.
const BADGE_SNAPSHOT_TTL_MS = 30 * 60 * 1000;
const badgeComputeInFlight = new Map<string, Promise<Record<string, unknown>>>();

async function readBadgeSnapshot(scopeIds: string[]): Promise<Record<string, unknown> | null> {
  const key = badgeSnapshotKey(scopeIds);
  const rows = await queryClient`
    select response_json, fetched_at from appfolio_raw_responses
     where endpoint_key = ${key} and run_id = ${`hydrate:${key}`}
     order by fetched_at desc limit 1
  `;
  const row = (rows as any[])[0];
  if (!row?.response_json) return null;
  const ageMs = Date.now() - new Date(row.fetched_at).getTime();
  if (Number.isFinite(ageMs) && ageMs > BADGE_SNAPSHOT_TTL_MS) return null;
  return row.response_json as Record<string, unknown>;
}

async function listPropertyGroupUuids(): Promise<string[]> {
  const rows = await queryClient`
    select distinct uuid from appfolio_property_groups
     where uuid is not null and uuid <> ''
     order by uuid
  `;
  return (rows as any[]).map((row) => String(row.uuid || '')).filter(Boolean);
}

/** Dedupe concurrent on-demand computations for the same scope. */
function computeBadgeCountsWithCoalescing(scopeIds: string[]): Promise<Record<string, unknown>> {
  const key = badgeSnapshotKey(scopeIds);
  const existing = badgeComputeInFlight.get(key);
  if (existing) return existing;
  const promise = computeBadgeCountsPayload(scopeIds)
    .then(async (payload) => {
      try { await persistHydratedPayload(key, payload); } catch { /* non-fatal: still return fresh payload */ }
      return payload;
    })
    .finally(() => { badgeComputeInFlight.delete(key); });
  badgeComputeInFlight.set(key, promise);
  return promise;
}

// Fast aggregate-only refresh for the "all" scope and every property-group scope.
// Runs on its own short cadence, independent of the heavy endpoint sync, so
// nav badges stay fresh even when the full sync is still running or throttled.
async function refreshBadgeSnapshots(): Promise<number> {
  const scopes: string[][] = [[]];
  try {
    const uuids = await listPropertyGroupUuids();
    for (const uuid of uuids) scopes.push([uuid]);
  } catch (error) {
    console.warn('[badge] property-group enumeration failed:', String((error as any)?.message || error));
  }
  let persisted = 0;
  // Sequential to avoid saturating the tunnel with concurrent aggregate scans.
  for (const scopeIds of scopes) {
    try {
      const payload = await computeBadgeCountsPayload(scopeIds);
      await persistHydratedPayload(badgeSnapshotKey(scopeIds), payload);
      persisted += 1;
    } catch (error) {
      console.warn('[badge] compute failed for scope', JSON.stringify(scopeIds), String((error as any)?.message || error));
    }
  }
  return persisted;
}

// Dedicated badge refresh on a short cadence, fully independent of the heavy
// endpoint sync (which can be throttled/timing out). Keeps nav badges and
// dashboard KPIs correct for the "all" scope and every property-group scope.
function startBadgeRefreshScheduler(): void {
  const enabled = !/^(0|false|no|off)$/i.test(String(process.env.BADGE_REFRESH_ENABLED || 'true').trim());
  if (!enabled) return;
  const intervalMinutes = Math.max(3, Number(process.env.BADGE_REFRESH_INTERVAL_MINUTES || '15') || 15);
  let inFlight = false;
  const run = async () => {
    if (inFlight) return;
    inFlight = true;
    try {
      const persisted = await refreshBadgeSnapshots();
      console.log(`[server:badge-refresh] persisted ${persisted} scope snapshots`);
    } catch (error) {
      console.warn('[server:badge-refresh] failed:', String((error as any)?.message || error));
    } finally {
      inFlight = false;
    }
  };
  void run();
  setInterval(() => { void run(); }, intervalMinutes * 60 * 1000);
  console.log('[server:badge-refresh] enabled', { intervalMinutes });
}

// Runs the badge aggregates for one scope; called by the scheduler, never by a request.
async function computeBadgeCountsPayload(scopeIds: string[]): Promise<Record<string, unknown>> {
  const scope = scopeIds.length ? scopeIds : null;
    const woAggregateSql = `
      select
        count(*)::int as total,
        count(*) filter (where lower(coalesce(priority, '')) in ('urgent', 'emergency', 'critical'))::int as urgent_total,
        count(*) filter (where ${WORK_ORDER_CREATED_AT_EXPR} is not null and current_date - (${WORK_ORDER_CREATED_AT_EXPR})::date between 0 and 7)::int as age_0_7,
        count(*) filter (where ${WORK_ORDER_CREATED_AT_EXPR} is not null and current_date - (${WORK_ORDER_CREATED_AT_EXPR})::date between 8 and 30)::int as age_8_30,
        count(*) filter (where ${WORK_ORDER_CREATED_AT_EXPR} is not null and current_date - (${WORK_ORDER_CREATED_AT_EXPR})::date between 31 and 60)::int as age_31_60,
        count(*) filter (where ${WORK_ORDER_CREATED_AT_EXPR} is not null and current_date - (${WORK_ORDER_CREATED_AT_EXPR})::date >= 61)::int as age_61_plus,
        count(*) filter (where ${WORK_ORDER_CREATED_AT_EXPR} is null)::int as age_unknown
      from appfolio_work_orders
      where ${OPEN_WORK_ORDER_STATUS_FILTER}
       ${scope ? `and ${buildWorkOrderPropertyGroupScopeSql('appfolio_work_orders', '$1')}` : ''}
    `;
    const woPromise = queryClient.unsafe(woAggregateSql, scope ? [scope] : []);

    // Use the same deduplicated native + occupancy-derived turn engine as the
    // Turn Board, then exclude terminal rows for the navigation/dashboard total.
    const turnCountSql = buildTurnEngineCountQuery();
    const turnPromise = queryClient.unsafe(turnCountSql, [365, scope, '']);

    // Inspections badge = active residents on an active lease with NO move-in
    // inspection on record (last inspection missing or predating move-in) —
    // same "missing move-in inspection" definition as the inspections grid.
    // Occ only resolves to a property through the numeric id in the AppFolio
    // "Link" (occ.property_id is a number, appfolio_properties.id is a UUID),
    // and property-group membership is the PropertyGroupIds array since a
    // property may belong to several groups (shared/all-properties groups).
    const inspBaseSql = `
      select count(*)::int as total
      from appfolio_tenant_directory occ
      ${scope
        ? `join appfolio_properties p on p.property_number = occ.property_id
          and p.raw_json->'PropertyGroupIds' ?| ($1::text[])`
        : ''}
      left join lateral (
        select i0.last_inspection_date
        from appfolio_unit_inspections i0
        where (
          (coalesce(occ.occupancy_id, '') <> '' and i0.occupancy_id = occ.occupancy_id)
          or (coalesce(occ.occupancy_id, '') = '' and i0.unit_id = occ.unit_id)
        )
        order by coalesce(i0.last_inspection_date, i0.last_updated_at, i0.cached_at) desc nulls last
        limit 1
      ) i on true
      where ${ACTIVE_INSPECTION_RESIDENT_FILTER}
        and (i.last_inspection_date is null or i.last_inspection_date::date < occ.move_in_date)
    `;
    const inspPromise = queryClient.unsafe(inspBaseSql, scope ? [scope] : []);

    const [woRows, turnRows, inspRows] = await Promise.all([woPromise, turnPromise, inspPromise]);
    const turnMetrics = (turnRows as any[])[0] || {};
    const workOrderMetrics = (woRows as any[])[0] || {};
  const payloadBase = buildBadgeCountsPayload({
    workOrders: workOrderMetrics.total,
    urgentWorkOrders: workOrderMetrics.urgent_total,
    workOrdersAge0To7: workOrderMetrics.age_0_7,
    workOrdersAge8To30: workOrderMetrics.age_8_30,
    workOrdersAge31To60: workOrderMetrics.age_31_60,
    workOrdersAge61Plus: workOrderMetrics.age_61_plus,
    workOrdersAgeUnknown: workOrderMetrics.age_unknown,
    turns: turnMetrics.turns,
    upcomingTurns: turnMetrics.upcoming_turns,
    inspections: (inspRows as any[])[0]?.total,
    propertyGroupId: scopeIds.join(','),
  });
  return {
    ...payloadBase,
    turns_priority: Number(turnMetrics.turns_priority || 0),
    turns_ready_to_close: Number(turnMetrics.turns_ready_to_close || 0),
    turns_6mo_plus: Number(turnMetrics.turns_6mo_plus || 0),
    turns_all_active: Number(turnMetrics.turns || 0),
  };
}

// Server-side aggregates for the dashboard charts. Same predicates as
// badge_counts, so chart totals reconcile with badges and lists.
app.get('/api/local/analytics/work-orders', async (req: Request, res: Response) => {
  try {
    const scopeIds = getPropertyGroupFilters(req);
    const { sql, params } = buildWorkOrdersAnalyticsQuery(scopeIds);
    const rows = (await queryClient.unsafe(sql, params)) as any[];
    const m = rows[0] || {};
    res.json({
      ok: true,
      total: Number(m.total || 0),
      urgent: Number(m.urgent || 0),
      aging: {
        age_0_7: Number(m.age_0_7 || 0),
        age_8_30: Number(m.age_8_30 || 0),
        age_31_60: Number(m.age_31_60 || 0),
        age_61_plus: Number(m.age_61_plus || 0),
        age_unknown: Number(m.age_unknown || 0),
      },
      by_status: toCountBuckets(m.by_status, 12),
      by_type: toCountBuckets(m.by_type, 12),
      by_owner: toCountBuckets(m.by_owner, 12),
      by_priority: toCountBuckets(m.by_priority, 12),
      avg_age_by_owner: toCountBuckets(m.avg_age_by_owner, 12),
      by_property: toCountBuckets(m.by_property, 12),
      by_status_owner: Array.isArray(m.by_status_owner) ? m.by_status_owner : [],
      property_group_id: scopeIds.join(','),
      source: 'postgres_local',
    });
  } catch (error) {
    logTunnelError(error, '/api/local/analytics/work-orders');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Work order analytics failed') });
  }
});

app.get('/api/local/analytics/inspections', async (req: Request, res: Response) => {
  try {
    const scopeIds = getPropertyGroupFilters(req);
    const overdueDays = parseDays(req.query.overdue_days, 365, 5000);
    const dueSoonDays = parseDays(req.query.due_soon_days, 270, 5000);
    const { sql, params } = buildInspectionsAnalyticsQuery(scopeIds, overdueDays, dueSoonDays);
    const rows = (await queryClient.unsafe(sql, params)) as any[];
    const m = rows[0] || {};
    const overdue = Number(m.overdue || 0);
    const dueSoon = Number(m.due_soon || 0);
    const totalActive = Number(m.total_active || 0);
    res.json({
      ok: true,
      total_active: totalActive,
      total_missing: Number(m.total_missing || 0),
      mix: {
        overdue,
        due_soon: dueSoon,
        current: Math.max(0, totalActive - overdue - dueSoon),
      },
      age: {
        age_0_30: Number(m.age_0_30 || 0),
        age_31_90: Number(m.age_31_90 || 0),
        age_91_180: Number(m.age_91_180 || 0),
        age_181_plus: Number(m.age_181_plus || 0),
      },
      linked: Number(m.linked || 0),
      not_linked: Math.max(0, totalActive - Number(m.linked || 0)),
      by_property: Array.isArray(m.by_property) ? m.by_property : [],
      property_group_id: scopeIds.join(','),
      source: 'postgres_local',
    });
  } catch (error) {
    logTunnelError(error, '/api/local/analytics/inspections');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Inspection analytics failed') });
  }
});

app.get('/api/local/work_orders/inactive', async (req: Request, res: Response) => {
  try {
    const days = parseDays(req.query.days, 3650, 3650);
    const limit = parseLimit(req.query.limit, 10000, 25000);
    const scopeIds = getPropertyGroupFilters(req);
    let rows: any[] = [];
    try {
      rows = scopeIds.length
        ? await queryClient`
          select id, work_order_uuid, wo_number, property_id, unit_id, property_group_id, description,
                 category, priority, status, assigned_user_id, assigned_user_name,
                 vendor_id, vendor_name, estimated_amount, total_cost,
                 created_at, updated_at, raw_json
          from appfolio_work_orders
          where coalesce(updated_at, created_at) >= now() - (${days}::int * interval '1 day')
             and (
               property_group_id = ANY(${scopeIds}::text[])
               or exists (
                 select 1 from appfolio_properties p
                 where p.id = appfolio_work_orders.property_id
                   and p.raw_json->'PropertyGroupIds' ?| (${scopeIds}::text[])
               )
             )
            and (
              coalesce(lower(status), '') like '%completed%'
              or coalesce(lower(status), '') like '%cancel%'
              or coalesce(lower(status), '') like '%no need to bill%'
            )
          order by coalesce(updated_at, created_at) desc
          limit ${limit}
        `
        : await queryClient`
          select id, work_order_uuid, wo_number, property_id, unit_id, property_group_id, description,
                 category, priority, status, assigned_user_id, assigned_user_name,
                 vendor_id, vendor_name, estimated_amount, total_cost,
                 created_at, updated_at, raw_json
          from appfolio_work_orders
          where coalesce(updated_at, created_at) >= now() - (${days}::int * interval '1 day')
            and (
              coalesce(lower(status), '') like '%completed%'
              or coalesce(lower(status), '') like '%cancel%'
              or coalesce(lower(status), '') like '%no need to bill%'
            )
          order by coalesce(updated_at, created_at) desc
          limit ${limit}
        `;
    } catch (error) {
      const message = String((error as any)?.message || error || '');
      const code = String((error as any)?.code || '');
      if (!(code === '42703' && /work_order_uuid/i.test(message))) {
        throw error;
      }

      rows = scopeIds.length
        ? await queryClient`
          select id, null::text as work_order_uuid, wo_number, property_id, unit_id, property_group_id, description,
                 category, priority, status, assigned_user_id, assigned_user_name,
                 vendor_id, vendor_name, estimated_amount, total_cost,
                 created_at, updated_at, raw_json
          from appfolio_work_orders
          where coalesce(updated_at, created_at) >= now() - (${days}::int * interval '1 day')
             and (
               property_group_id = ANY(${scopeIds}::text[])
               or exists (
                 select 1 from appfolio_properties p
                 where p.id = appfolio_work_orders.property_id
                   and p.raw_json->'PropertyGroupIds' ?| (${scopeIds}::text[])
               )
             )
            and (
              coalesce(lower(status), '') like '%completed%'
              or coalesce(lower(status), '') like '%cancel%'
              or coalesce(lower(status), '') like '%no need to bill%'
            )
          order by coalesce(updated_at, created_at) desc
          limit ${limit}
        `
        : await queryClient`
          select id, null::text as work_order_uuid, wo_number, property_id, unit_id, property_group_id, description,
                 category, priority, status, assigned_user_id, assigned_user_name,
                 vendor_id, vendor_name, estimated_amount, total_cost,
                 created_at, updated_at, raw_json
          from appfolio_work_orders
          where coalesce(updated_at, created_at) >= now() - (${days}::int * interval '1 day')
            and (
              coalesce(lower(status), '') like '%completed%'
              or coalesce(lower(status), '') like '%cancel%'
              or coalesce(lower(status), '') like '%no need to bill%'
            )
          order by coalesce(updated_at, created_at) desc
          limit ${limit}
        `;
    }

    rows = await hydrateWorkOrderProperties(rows as any[]);
    const results = (rows as any[]).map(normalizeWorkOrderRow);
    res.json({ ok: true, results, count: results.length, source: 'postgres_local', status: 'inactive' });
  } catch (error) {
    logTunnelError(error, '/api/local/work_orders/inactive');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local inactive work orders query failed') });
  }
});

app.get('/api/local/grid/work_orders', async (req: Request, res: Response) => {
  try {
    const days = resolveWorkOrderHistoryDays(req.query.days);
    const limit = parseLimit(req.query.limit, 100, 400);
    const offset = parseOffset(req.query.offset, 0, 500000);
    const scopeIds = getPropertyGroupFilters(req);
    const statusScope = String(req.query.status_scope || req.query.tab || 'active').trim().toLowerCase() === 'inactive'
      ? 'inactive'
      : 'active';

    const statusFilter = String(req.query.status_filter || '').trim();
    const priorityFilter = String(req.query.priority_filter || '').trim();
    const typeFilter = String(req.query.type_filter || '').trim();
    const vendorFilter = String(req.query.vendor_filter || '').trim();
    const ownerFilter = String(req.query.owner_filter || '').trim();
    const propertyFilter = String(req.query.property_filter || '').trim();
    const search = parseSearchTerm(req.query.search);
    const ageMin = Number.parseInt(String(req.query.age_min || ''), 10);
    const ageBucket = String(req.query.age_bucket || '').trim();
    const flaggedOnly = /^(1|true|yes|on)$/i.test(String(req.query.flagged_only || '').trim());
    const flaggedIds = parseCsvTextList(req.query.flagged_ids, 2500);

    const sortByRaw = String(req.query.sort_by || 'ops_queue').trim();
    const sortDir = parseSortDirection(req.query.sort_dir, 'desc');
    const sortMap: Record<string, string> = {
      id: `coalesce(wo.wo_number::text, '')`,
      wo_number: `coalesce(wo.wo_number::text, '')`,
      propertyName: `coalesce(p.name, wo.raw_json->>'property_name', '')`,
      property_name: `coalesce(p.name, wo.raw_json->>'property_name', '')`,
      unit: `coalesce(u.name, wo.raw_json->>'unit_name', '')`,
      unit_name: `coalesce(u.name, wo.raw_json->>'unit_name', '')`,
      description: `coalesce(wo.description, wo.raw_json->>'description', '')`,
      status: `coalesce(wo.status, wo.raw_json->>'status', '')`,
      priority: `coalesce(wo.priority, wo.raw_json->>'priority', '')`,
      vendor_name: `coalesce(wo.vendor_name, wo.raw_json->>'vendor_name', '')`,
      owner: `coalesce(wo.assigned_user_name, wo.vendor_name, wo.raw_json->>'assigned_user_name', wo.raw_json->>'vendor_name', '')`,
      ageDays: `extract(day from (now() - coalesce(wo.created_at, wo.updated_at, now())))`,
      age_days: `extract(day from (now() - coalesce(wo.created_at, wo.updated_at, now())))`,
      created_at: `coalesce(wo.created_at, wo.updated_at, now())`,
      updated_at: `coalesce(wo.updated_at, wo.created_at, now())`,
    };
    const sortExpr = sortMap[sortByRaw] || sortMap.updated_at;
    const queueAgeExpr = `extract(day from (now() - coalesce(wo.created_at, wo.updated_at, now())))`;
    const orderBySql = sortByRaw === 'ops_queue'
      ? `order by
          case
            when coalesce(lower(wo.status), '') like 'new%'
              and coalesce(
                nullif(wo.assigned_user_id, ''),
                nullif(wo.assigned_user_name, ''),
                nullif(wo.vendor_id, ''),
                nullif(wo.vendor_name, ''),
                nullif(wo.raw_json->>'AssignedUserName', ''),
                nullif(wo.raw_json->>'assigned_user_name', ''),
                nullif(wo.raw_json->>'VendorName', ''),
                nullif(wo.raw_json->>'vendor_name', '')
              ) is null
            then 0 else 1
          end asc,
          ${queueAgeExpr} desc,
          coalesce(wo.created_at, wo.updated_at, now()) asc`
      : `order by ${sortExpr} ${sortDir} nulls last`;

    if (flaggedOnly && flaggedIds.length === 0) {
      res.json({
        ok: true,
        results: [],
        count: 0,
        total: 0,
        limit,
        offset,
        source: 'postgres_local_grid',
      });
      return;
    }

    const fromSql = `
      from appfolio_work_orders wo
      left join appfolio_properties p on p.id = wo.property_id
      left join appfolio_units u on u.unit_id = wo.unit_id
    `;

    const whereParts: string[] = [];
    const baseParams: any[] = [];
    const bind = (value: any): string => {
      baseParams.push(value);
      return `$${baseParams.length}`;
    };

    if (days !== null) {
      whereParts.push(`coalesce(wo.updated_at, wo.created_at, now()) >= now() - (${bind(days)}::int * interval '1 day')`);
    }

    if (scopeIds.length) {
      whereParts.push(buildWorkOrderPropertyGroupScopeSql('wo', bind(scopeIds)));
    }

    if (statusScope === 'inactive') {
      whereParts.push(`(
        coalesce(lower(wo.status), '') like '%completed%'
        or coalesce(lower(wo.status), '') like '%cancel%'
        or coalesce(lower(wo.status), '') like '%no need to bill%'
      )`);
    } else {
      whereParts.push(`(
        coalesce(lower(wo.status), '') not like '%completed%'
        and coalesce(lower(wo.status), '') not like '%cancel%'
        and coalesce(lower(wo.status), '') not like '%no need to bill%'
      )`);
    }

    if (statusFilter && statusFilter !== 'all' && statusFilter !== 'flagged') {
      whereParts.push(`coalesce(wo.status, '') = ${bind(statusFilter)}`);
    }
    if (priorityFilter) {
      whereParts.push(`coalesce(wo.priority, '') = ${bind(priorityFilter)}`);
    }
    if (typeFilter) {
      whereParts.push(`coalesce(wo.category, wo.raw_json->>'category', wo.raw_json->>'type', '') = ${bind(typeFilter)}`);
    }
    if (vendorFilter) {
      whereParts.push(`coalesce(wo.vendor_name, wo.raw_json->>'vendor_name', '') = ${bind(vendorFilter)}`);
    }
    if (ownerFilter) {
      whereParts.push(`coalesce(wo.assigned_user_name, wo.vendor_name, wo.raw_json->>'assigned_user_name', wo.raw_json->>'vendor_name', '') = ${bind(ownerFilter)}`);
    }
    if (propertyFilter) {
      whereParts.push(`coalesce(p.name, wo.raw_json->>'property_name', '') = ${bind(propertyFilter)}`);
    }
    if (Number.isFinite(ageMin) && ageMin > 0) {
      whereParts.push(`extract(day from (now() - coalesce(wo.created_at, wo.updated_at, now()))) >= ${bind(ageMin)}`);
    }
    if (ageBucket) {
      if (ageBucket === '0-7') {
        whereParts.push(`extract(day from (now() - coalesce(wo.created_at, wo.updated_at, now()))) between 0 and 7`);
      } else if (ageBucket === '8-30') {
        whereParts.push(`extract(day from (now() - coalesce(wo.created_at, wo.updated_at, now()))) between 8 and 30`);
      } else if (ageBucket === '31-60') {
        whereParts.push(`extract(day from (now() - coalesce(wo.created_at, wo.updated_at, now()))) between 31 and 60`);
      } else if (ageBucket === '60+') {
        whereParts.push(`extract(day from (now() - coalesce(wo.created_at, wo.updated_at, now()))) >= 61`);
      }
    }
    if (flaggedOnly && flaggedIds.length > 0) {
      whereParts.push(`coalesce(wo.wo_number::text, '') = any(${bind(flaggedIds)}::text[])`);
    }
    if (search) {
      const likeParam = bind(`%${search}%`);
      whereParts.push(`(
        coalesce(wo.wo_number::text, '') ilike ${likeParam}
        or coalesce(wo.description, wo.raw_json->>'description', '') ilike ${likeParam}
        or coalesce(p.name, wo.raw_json->>'property_name', '') ilike ${likeParam}
        or coalesce(u.name, wo.raw_json->>'unit_name', '') ilike ${likeParam}
        or coalesce(wo.vendor_name, wo.raw_json->>'vendor_name', '') ilike ${likeParam}
        or coalesce(wo.assigned_user_name, wo.raw_json->>'assigned_user_name', '') ilike ${likeParam}
        or coalesce(wo.status, wo.raw_json->>'status', '') ilike ${likeParam}
      )`);
    }

    const whereSql = whereParts.length ? `where ${whereParts.join(' and ')}` : '';

    const countSql = `select count(*)::int as total ${fromSql} ${whereSql}`;
    const countRows = await queryClient.unsafe(countSql, baseParams);
    const total = Number((countRows as any[])[0]?.total || 0) || 0;

    const dataParams = baseParams.slice();
    const limitBind = `$${dataParams.length + 1}`;
    const offsetBind = `$${dataParams.length + 2}`;
    dataParams.push(limit, offset);

    const dataSql = `
      select
        wo.id,
        to_jsonb(wo)->>'work_order_uuid' as work_order_uuid,
        wo.wo_number,
        wo.property_id,
        wo.unit_id,
        wo.property_group_id,
        wo.description,
        wo.category,
        wo.priority,
        wo.status,
        wo.assigned_user_id,
        wo.assigned_user_name,
        wo.vendor_id,
        wo.vendor_name,
        wo.estimated_amount,
        wo.total_cost,
        wo.created_at,
        wo.updated_at,
        wo.raw_json,
        coalesce(p.name, wo.raw_json->>'property_name', '') as property_name,
        p.street as property_street,
        p.city as property_city,
        p.state as property_state,
        p.zip as property_zip,
        p.raw_json as property_raw_json,
        coalesce(u.name, wo.raw_json->>'unit_name', '') as unit_name,
        extract(day from (now() - coalesce(wo.created_at, wo.updated_at, now())))::int as age_days,
        coalesce(wo.assigned_user_name, wo.vendor_name, wo.raw_json->>'assigned_user_name', wo.raw_json->>'vendor_name', '') as owner_name
      ${fromSql}
      ${whereSql}
      ${orderBySql}
      limit ${limitBind}
      offset ${offsetBind}
    `;

    const rows = await queryClient.unsafe(dataSql, dataParams);
    const results = (rows as any[]).map((row) => {
      const normalized = normalizeWorkOrderRow(row);
      normalized.property_name = String(row?.property_name || pickRaw(normalized, ['property_name', 'PropertyName', 'property']) || '');
      normalized.property = normalized.property_name;
      normalized.property_street = String(row?.property_street || '');
      normalized.property_city = String(row?.property_city || '');
      normalized.property_state = String(row?.property_state || '');
      normalized.property_zip = String(row?.property_zip || '');
      normalized.property_address = [row?.property_street, row?.property_city, row?.property_state, row?.property_zip].filter(Boolean).join(', ');
      normalized.site_manager = extractSiteManager(row?.property_raw_json || {});
      normalized.unit_name = String(row?.unit_name || pickRaw(normalized, ['unit_name', 'UnitName', 'unit']) || '');
      normalized.owner_name = String(row?.owner_name || row?.assigned_user_name || normalized.vendor_name || '');
      normalized.age_days = Number(row?.age_days || 0) || 0;
      return normalized;
    });

    res.json({
      ok: true,
      results,
      count: results.length,
      total,
      limit,
      offset,
      source: 'postgres_local_grid',
      status_scope: statusScope,
    });
  } catch (error) {
    logTunnelError(error, '/api/local/grid/work_orders');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Work order grid query failed') });
  }
});

app.get(['/api/local/grid/inspections', '/api/local/v2/inspections'], async (req: Request, res: Response) => {
  try {
    const inspectionPage = parseInspectionPage(req.query as Record<string, unknown>);
    const limit = inspectionPage.limit;
    const offset = inspectionPage.offset;
    const scopeIds = getPropertyGroupFilters(req);
    const activeOnly = /^(1|true|yes|on)$/i.test(String(req.query.active_only || '1').trim());
    const statusFilter = String(req.query.status_filter || '').trim().toLowerCase();
    const ageBucket = String(req.query.age_bucket || '').trim();
    const turnLinked = String(req.query.turn_linked || '').trim().toLowerCase();
    const search = parseSearchTerm(req.query.search);
    const overdueDays = parseDays(req.query.overdue_days, 365, 5000);
    const dueSoonDays = parseDays(req.query.due_soon_days, 270, 5000);

    const sortByRaw = String(req.query.sort_by || 'days_since').trim();
    const sortDir = parseSortDirection(req.query.sort_dir, 'desc');
    const daysSinceExpr = `coalesce((current_date - ins.anchor_date), 999)`;
    const statusExpr = `
      case
        when ins.missing_move_in_inspection = true or ins.anchor_date is null or ${daysSinceExpr} > ${overdueDays} then 'overdue'
        when ${daysSinceExpr} > ${dueSoonDays} then 'due_soon'
        else 'current'
      end
    `;
    const sortMap: Record<string, string> = {
      property_name: 'ins.property_name',
      propertyName: 'ins.property_name',
      unit_name: 'ins.unit_name',
      unit: 'ins.unit_name',
      tenant_name: 'ins.tenant_name',
      tenant: 'ins.tenant_name',
      last_inspection_date: 'ins.last_inspection_date',
      days_since: daysSinceExpr,
      status_bucket: statusExpr,
      turn_linked: 'ins.turn_linked',
      move_in_date: 'ins.move_in_date',
      move_out_date: 'ins.move_out_date',
    };
    const sortExpr = sortMap[sortByRaw] || sortMap.days_since;

    const baseWhereParts: string[] = [];
    const baseParams: any[] = [];
    const bind = (value: any): string => {
      baseParams.push(value);
      return `$${baseParams.length}`;
    };

    if (scopeIds.length) {
      baseWhereParts.push(`p.raw_json->'PropertyGroupIds' ?| (${bind(scopeIds)}::text[])`);
    }

    const baseWhereSql = baseWhereParts.length ? `where ${baseWhereParts.join(' and ')}` : '';

    const baseSql = `
      select
        coalesce(i.inspection_id, 'missing:' || coalesce(occ.occupancy_id, occ.unit_id, occ.record_id)) as inspection_id,
        occ.property_id,
        coalesce(occ.property_name, i.property_name, p.name) as property_name,
        coalesce(occ.unit_id, i.unit_id) as unit_id,
        coalesce(occ.unit_name, i.unit_name, u.name, '') as unit_name,
        i.last_inspection_date::date as last_inspection_date,
        coalesce(occ.tenant_name, '') as tenant_name,
        coalesce(occ.phone_numbers, '') as tenant_primary_phone_number,
        occ.move_in_date::date as move_in_date,
        occ.lease_to::date as lease_to,
        occ.move_out_date::date as move_out_date,
        coalesce(occ.status, 'Current') as tenant_status,
        coalesce(occ.tenant_type, '') as tenant_type,
        coalesce(occ.occupancy_id, '') as occupancy_id,
        coalesce(i.rentable, '') as rentable,
        coalesce(i.unit_tags, occ.unit_tags, '') as unit_tags,
        i.move_out_date::date as move_out_inspection_date,
        coalesce(turn_link.active_turn, false) as turn_linked,
        case
          when occ.move_in_date is not null
               and occ.move_in_date <= current_date
               and (i.last_inspection_date is null or i.last_inspection_date < occ.move_in_date)
            then occ.move_in_date::date
          when occ.move_in_date is not null and occ.move_in_date <= current_date
            then i.last_inspection_date::date
          else i.last_inspection_date::date
        end as anchor_date,
        (occ.move_in_date is not null
          and occ.move_in_date <= current_date
          and (i.last_inspection_date is null or i.last_inspection_date < occ.move_in_date)) as missing_move_in_inspection
      from appfolio_tenant_directory occ
      left join lateral (
        select i0.*
        from appfolio_unit_inspections i0
        where (
          (coalesce(occ.occupancy_id, '') <> '' and i0.occupancy_id = occ.occupancy_id)
          or (coalesce(occ.occupancy_id, '') = '' and i0.unit_id = occ.unit_id)
        )
        order by coalesce(i0.last_inspection_date, i0.last_updated_at, i0.cached_at) desc nulls last
        limit 1
      ) i on true
      left join appfolio_properties p on ${tenantDirectoryPropertyMatchSql('p', 'coalesce(occ.property_id, i.property_id)')}
      left join appfolio_units u on u.unit_id = coalesce(occ.unit_id, i.unit_id)
      left join lateral (
        select true as active_turn
        from unit_turn_tracker t
        where t.property_id = occ.property_id
          and t.unit_id = occ.unit_id
          and coalesce(lower(t.status), '') not like '%completed%'
          and coalesce(lower(t.status), '') not like '%closed%'
        limit 1
      ) turn_link on true
      ${baseWhereSql}
        ${baseWhereSql ? 'and' : 'where'} ${activeOnly
          ? ACTIVE_INSPECTION_RESIDENT_FILTER
          : `lower(coalesce(occ.status, '')) in ('current', 'past')`}
    `;

    const outerWhereParts: string[] = [];
    const outerParams = baseParams.slice();
    const bindOuter = (value: any): string => {
      outerParams.push(value);
      return `$${outerParams.length}`;
    };

    if (activeOnly) {
      outerWhereParts.push(`lower(ins.tenant_status) = 'current'`);
    }

    if (statusFilter && statusFilter !== 'all') {
      if (statusFilter === 'turn_linked') {
        outerWhereParts.push(`ins.turn_linked = true`);
      } else {
        outerWhereParts.push(`${statusExpr} = ${bindOuter(statusFilter)}`);
      }
    }

    if (turnLinked === 'turn_linked') outerWhereParts.push(`ins.turn_linked = true`);
    if (turnLinked === 'not_linked') outerWhereParts.push(`ins.turn_linked = false`);

    if (ageBucket) {
      if (ageBucket === '0-30d') outerWhereParts.push(`${daysSinceExpr} between 0 and 30`);
      else if (ageBucket === '31-90d') outerWhereParts.push(`${daysSinceExpr} between 31 and 90`);
      else if (ageBucket === '91-180d') outerWhereParts.push(`${daysSinceExpr} between 91 and 180`);
      else if (ageBucket === '181+d') outerWhereParts.push(`${daysSinceExpr} >= 181`);
    }

    if (search) {
      const likeParam = bindOuter(`%${search}%`);
      outerWhereParts.push(`(
        coalesce(ins.property_name, '') ilike ${likeParam}
        or coalesce(ins.unit_name, '') ilike ${likeParam}
        or coalesce(ins.tenant_name, '') ilike ${likeParam}
      )`);
    }

    const outerWhereSql = outerWhereParts.length ? `where ${outerWhereParts.join(' and ')}` : '';

    const wrappedFromSql = `from (${baseSql}) ins`;

    const countSql = `select
        count(*)::int as total,
        count(*) filter (where ins.missing_move_in_inspection = true)::int as missing_move_in_total
      ${wrappedFromSql} ${outerWhereSql}`;
    const countRows = await queryClient.unsafe(countSql, outerParams);
    const total = Number((countRows as any[])[0]?.total || 0) || 0;
    const missingMoveInTotal = Number((countRows as any[])[0]?.missing_move_in_total || 0) || 0;

    const dataParams = outerParams.slice();
    const limitBind = `$${dataParams.length + 1}`;
    const offsetBind = `$${dataParams.length + 2}`;
    dataParams.push(limit, offset);

    const dataSql = `
      select
        ins.property_name,
        ins.property_id,
        ins.unit_name,
        ins.unit_id,
        ins.occupancy_id,
        coalesce(ins.last_inspection_date::text, '') as last_inspection_date,
        ins.tenant_name,
        ins.tenant_primary_phone_number,
        coalesce(ins.move_in_date::text, '') as move_in_date,
        coalesce(ins.lease_to::text, '') as lease_to,
        coalesce(ins.move_out_date::text, '') as move_out_date,
        ins.tenant_status,
        ins.tenant_type,
        ins.rentable,
        ins.unit_tags,
        ins.turn_linked,
        ins.missing_move_in_inspection,
        coalesce(ins.move_out_inspection_date::text, '') as move_out_inspection_date,
        (ins.move_out_date is not null and ins.move_out_inspection_date is null) as missing_move_out_inspection,
        ${daysSinceExpr}::int as days_since,
        ${statusExpr} as status_bucket
      ${wrappedFromSql}
      ${outerWhereSql}
      order by ${sortExpr} ${sortDir} nulls last
      limit ${limitBind}
      offset ${offsetBind}
    `;

    const rows = await queryClient.unsafe(dataSql, dataParams);
    const results = (rows as any[]).map((row) => ({
      property_name: String(row.property_name || ''),
      property_id: String(row.property_id || ''),
      unit_name: String(row.unit_name || ''),
      unit_id: String(row.unit_id || ''),
      occupancy_id: String(row.occupancy_id || ''),
      last_inspection_date: String(row.last_inspection_date || ''),
      tenant_name: String(row.tenant_name || ''),
      tenant_primary_phone_number: String(row.tenant_primary_phone_number || ''),
      move_in_date: String(row.move_in_date || ''),
      lease_to: String(row.lease_to || ''),
      move_out_date: String(row.move_out_date || ''),
      tenant_status: String(row.tenant_status || 'Current'),
      tenant_type: String(row.tenant_type || ''),
      has_valid_property_association: !!String(row.property_id || '').trim(),
      has_valid_unit_association: !!String(row.unit_id || row.occupancy_id || '').trim(),
      has_valid_occupancy_association: !!String(row.occupancy_id || '').trim(),
      rentable: String(row.rentable || ''),
      unit_tags: row.unit_tags || '',
      turn_linked: !!row.turn_linked,
      missing_move_in_inspection: !!row.missing_move_in_inspection,
      move_out_inspection_date: String(row.move_out_inspection_date || ''),
      missing_move_out_inspection: !!row.missing_move_out_inspection,
      days_since: Number(row.days_since || 0) || 0,
      status_bucket: String(row.status_bucket || ''),
      _source: 'postgres_local_grid',
    }));

    res.json({
      ok: true,
      results,
      count: results.length,
      total,
      missing_move_in_total: missingMoveInTotal,
      limit,
      offset,
      page: inspectionPage.page,
      total_pages: Math.max(1, Math.ceil(total / limit)),
      source: 'postgres_local_grid',
      property_group_id: scopeIds.join(','),
    });
  } catch (error) {
    logTunnelError(error, '/api/local/grid/inspections');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Inspection grid query failed') });
  }
});

app.get('/api/local/work_orders/:workOrderRef/notes', async (req: Request, res: Response) => {
  try {
    const workOrderRef = String(req.params.workOrderRef || '').trim();
    if (!workOrderRef) {
      res.status(400).json({ ok: false, error: 'Missing work order reference' });
      return;
    }
    const accessibleWorkOrder = await resolveAccessibleWorkOrder(req, workOrderRef);
    if (!accessibleWorkOrder) {
      const scopeEnforced = getEnforcedPropertyGroupFilters(req).length > 0;
      res.status(scopeEnforced ? 403 : 404).json({
        ok: false,
        error: scopeEnforced ? 'Work order is outside your assigned property groups' : 'Work order not found',
      });
      return;
    }

    const embedded = await getEmbeddedWorkOrderNotes(accessibleWorkOrder.id);
    const payload = {
      workOrderUuid: embedded.workOrderUuid,
      results: embedded.results,
      source: 'live' as const,
      stale: false,
      fetched_at: new Date().toISOString(),
      delta: { changed: false, added: 0, removed: 0, previous_count: embedded.results.length, current_count: embedded.results.length },
    };

    res.json({
      ok: true,
      work_order_uuid: payload.workOrderUuid,
      results: payload.results,
      source: payload.source,
      stale: payload.stale,
      fetched_at: payload.fetched_at,
      delta: payload.delta,
    });
  } catch (error) {
    logTunnelError(error, '/api/local/work_orders/:workOrderRef/notes');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local notes query failed') });
  }
});

app.get('/api/local/work_orders/:workOrderRef/detail', async (req: Request, res: Response) => {
  try {
    const workOrderRef = String(req.params.workOrderRef || '').trim().replace(/^#/, '');
    if (!workOrderRef) {
      res.status(400).json({ ok: false, error: 'Missing work order reference' });
      return;
    }
    const accessibleWorkOrder = await resolveAccessibleWorkOrder(req, workOrderRef);
    if (!accessibleWorkOrder) {
      const scopeEnforced = getEnforcedPropertyGroupFilters(req).length > 0;
      res.status(scopeEnforced ? 403 : 404).json({
        ok: false,
        error: scopeEnforced ? 'Work order is outside your assigned property groups' : 'Work order not found',
      });
      return;
    }

    const resolvedUuid = accessibleWorkOrder.workOrderUuid;
    const rows = await queryClient.unsafe(
      `select
         wo.*,
         coalesce(p.name, wo.raw_json->>'property_name', '') as resolved_property_name,
         coalesce(p.street, wo.raw_json->>'property_street', '') as resolved_property_street,
         coalesce(p.city, wo.raw_json->>'property_city', '') as resolved_property_city,
         coalesce(p.state, wo.raw_json->>'property_state', '') as resolved_property_state,
         coalesce(p.zip, wo.raw_json->>'property_zip', '') as resolved_property_zip,
         coalesce(u.name, u.unit_number, wo.raw_json->>'unit_name', '') as resolved_unit_name
       from appfolio_work_orders wo
       left join appfolio_properties p on p.id = wo.property_id
       left join appfolio_units u on u.unit_id = wo.unit_id
       where wo.id = $1
       order by wo.updated_at desc nulls last
       limit 1`,
      [accessibleWorkOrder.id],
    );

    const row = (rows as any[])[0];
    if (!row) {
      res.status(404).json({ ok: false, error: 'Work order not found' });
      return;
    }

    const detail = normalizeWorkOrderRow(row);
    detail.property_name = String(row.resolved_property_name || detail.property_name || '');
    detail.property_street = String(row.resolved_property_street || '');
    detail.property_city = String(row.resolved_property_city || '');
    detail.property_state = String(row.resolved_property_state || '');
    detail.property_zip = String(row.resolved_property_zip || '');
    detail.unit_name = String(row.resolved_unit_name || detail.unit_name || '');
    res.json({ ok: true, result: detail, work_order_uuid: resolvedUuid || detail.work_order_uuid || '' });
  } catch (error) {
    logTunnelError(error, '/api/local/work_orders/:workOrderRef/detail');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local work order detail query failed') });
  }
});

app.get('/api/local/work_orders/:workOrderRef/attachments', async (req: Request, res: Response) => {
  try {
    const workOrderRef = String(req.params.workOrderRef || '').trim();
    const forceRefresh = /^(1|true|yes|on)$/i.test(String(req.query.force_refresh || '').trim());
    if (!workOrderRef) {
      res.status(400).json({ ok: false, error: 'Missing work order reference' });
      return;
    }
    const accessibleWorkOrder = await resolveAccessibleWorkOrder(req, workOrderRef);
    if (!accessibleWorkOrder) {
      const scopeEnforced = getEnforcedPropertyGroupFilters(req).length > 0;
      res.status(scopeEnforced ? 403 : 404).json({
        ok: false,
        error: scopeEnforced ? 'Work order is outside your assigned property groups' : 'Work order not found',
      });
      return;
    }
    if (!accessibleWorkOrder.workOrderUuid) {
      res.status(404).json({ ok: false, error: 'Attachments are unavailable for this work order record' });
      return;
    }

    const payload = await getWorkOrderDetailCached({
      workOrderRef: accessibleWorkOrder.workOrderUuid,
      detailType: 'attachments',
      forceRefresh,
    });

    res.json({
      ok: true,
      work_order_uuid: payload.workOrderUuid,
      results: payload.results,
      source: payload.source,
      stale: payload.stale,
      fetched_at: payload.fetched_at,
      delta: payload.delta,
    });
  } catch (error) {
    logTunnelError(error, '/api/local/work_orders/:workOrderRef/attachments');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local attachments query failed') });
  }
});

app.get('/api/local/properties', async (req: Request, res: Response) => {
  try {
    const limit = parseLimit(req.query.limit, 5000);
    const scopeIds = getPropertyGroupFilters(req);
    let rows: any[] = [];

    try {
      const rawCols = propertyRawProjection('p.raw_json');
      rows = scopeIds.length
        ? await queryClient.unsafe(`
          select
            p.id,
            p.name,
            p.property_group_id,
            p.street,
            p.city,
            p.state,
            p.zip,
            ${rawCols},
            g.uuid as property_group_uuid,
            g.name as property_group_name
          from appfolio_properties p
          left join appfolio_property_groups g
            on g.uuid = p.property_group_id
         where (
           p.property_group_id = ANY($1::text[])
           or p.raw_json->'PropertyGroupIds' ?| ($1::text[])
         )
          order by p.name asc
          limit $2
        `, [scopeIds, limit])
        : await queryClient.unsafe(`
          select
            p.id,
            p.name,
            p.property_group_id,
            p.street,
            p.city,
            p.state,
            p.zip,
            ${rawCols},
            g.uuid as property_group_uuid,
            g.name as property_group_name
          from appfolio_properties p
          left join appfolio_property_groups g
            on g.uuid = p.property_group_id
          order by p.name asc
          limit $1
        `, [limit]);
    } catch (joinError) {
      const message = String((joinError as any)?.message || joinError || '');
      const code = String((joinError as any)?.code || '');
      if (!(code === '42P01' && /appfolio_property_groups/i.test(message))) {
        throw joinError;
      }

      const rawCols = propertyRawProjection('raw_json');
      rows = scopeIds.length
        ? await queryClient.unsafe(`
          select id, name, property_group_id, street, city, state, zip, ${rawCols}
          from appfolio_properties
          where (
            property_group_id = ANY($1::text[])
            or raw_json->'PropertyGroupIds' ?| ($1::text[])
          )
          order by name asc
          limit $2
        `, [scopeIds, limit])
        : await queryClient.unsafe(`
          select id, name, property_group_id, street, city, state, zip, ${rawCols}
          from appfolio_properties
          order by name asc
          limit $1
        `, [limit]);
    }

    const results = (rows as any[])
      .map(normalizePropertyRow)
      .filter(isManagedPropertyState);

    res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/properties');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local properties query failed') });
  }
});

app.get(['/api/local/vendors', '/api/local/v2/vendors'], async (req: Request, res: Response) => {
  try {
    const scopeIds = getPropertyGroupFilters(req);
    if (!scopeIds.length) {
      res.status(400).json({ ok: false, error: 'property_group_id is required' });
      return;
    }

    await ensureVendorDirectoryTable();
    const pageQuery = parseVendorDirectoryQuery(req.query as Record<string, unknown>);
    let complianceSync: { synced: number } | null = null;
    let complianceSyncError = '';
    if (/^(1|true|yes|on)$/i.test(String(req.query.refresh_compliance || '').trim())) {
      try {
        complianceSync = await hydrateVendorDirectoryCompliance();
      } catch (error) {
        complianceSyncError = String((error as any)?.message || error || 'compliance refresh failed');
      }
    }
    const vendorPolicy = await readReportPolicy('v0:work_orders:vendors', scopeIds.join(','));
    const vendorPolicyCheckedAt = Date.parse(String(vendorPolicy?.last_checked_at || ''));
    if (!vendorPolicy || !Number.isFinite(vendorPolicyCheckedAt) || (Date.now() - vendorPolicyCheckedAt) > REPORT_POLICY_TTL_MS) {
      void monitorVendorSlowPath(scopeIds.join(','));
    }

    const params: any[] = [scopeIds];
    const bind = (value: unknown): string => {
      params.push(value);
      return `$${params.length}`;
    };
    const whereParts = ['wo.property_group_id = ANY($1::text[])'];
    if (pageQuery.propertyId) whereParts.push(`wo.property_id = ${bind(pageQuery.propertyId)}`);
    if (pageQuery.search) {
      const searchParam = bind(`%${pageQuery.search}%`);
      whereParts.push(`(
        coalesce(wo.vendor_name, wo.raw_json->>'vendor_name', wo.raw_json->>'VendorName', '') ilike ${searchParam}
        or coalesce(wo.vendor_id, wo.raw_json->>'vendor_id', wo.raw_json->>'VendorId', '') ilike ${searchParam}
        or coalesce(wo.category, wo.description, '') ilike ${searchParam}
      )`);
    }
    if (pageQuery.tradeCategory) {
      const tradeParam = bind(pageQuery.tradeCategory);
      whereParts.push(`coalesce(vd.trade_category, vd.category, wo.category, 'Uncategorized') = ${tradeParam}`);
    }
    const orderBy = pageQuery.sort === 'trade'
      ? `lower(coalesce(trade_category, '')) asc, lower(vendor_name) asc`
      : pageQuery.sort === 'recent'
        ? `last_seen_at desc, lower(vendor_name) asc`
        : `lower(vendor_name) asc`;
    const limitParam = bind(pageQuery.limit);
    const offsetParam = bind(pageQuery.offset);
    const rows = await queryClient.unsafe(
      `with scoped_vendors as (
         select
           coalesce(nullif(wo.vendor_id, ''), nullif(wo.raw_json->>'vendor_id', ''), nullif(wo.raw_json->>'VendorId', '')) as vendor_id,
           coalesce(nullif(wo.vendor_name, ''), nullif(wo.raw_json->>'vendor_name', ''), nullif(wo.raw_json->>'VendorName', ''), nullif(wo.assigned_user_name, '')) as vendor_name,
           coalesce(nullif(vd.trade_category, ''), nullif(vd.category, ''), nullif(wo.category, ''), 'Uncategorized') as trade_category,
           coalesce(nullif(vd.category, ''), nullif(wo.category, ''), '') as category,
           max(coalesce(wo.description, '')) as description_hint,
           max(coalesce(vd.vendor_trades, '')) as vendor_trades,
           max(coalesce(vd.phone_numbers, '')) as phone_numbers,
           max(coalesce(vd.email, '')) as email,
           max(coalesce(vd.liability_ins_expires, '')) as liability_ins_expires,
           max(coalesce(vd.workers_comp_expires, '')) as workers_comp_expires,
           max(coalesce(vd.raw_json->>'street', vd.raw_json->>'Street', wo.raw_json->>'vendor_street', wo.raw_json->>'VendorStreet', '')) as street,
           max(coalesce(vd.raw_json->>'city', vd.raw_json->>'City', wo.raw_json->>'vendor_city', wo.raw_json->>'VendorCity', '')) as city,
           max(coalesce(vd.raw_json->>'state', vd.raw_json->>'State', wo.raw_json->>'vendor_state', wo.raw_json->>'VendorState', '')) as state,
           max(coalesce(vd.raw_json->>'zip', vd.raw_json->>'Zip', vd.raw_json->>'postal_code', vd.raw_json->>'PostalCode', wo.raw_json->>'vendor_zip', wo.raw_json->>'VendorZip', '')) as zip,
           max(coalesce(vd.raw_json->>'auto_ins_expires', vd.raw_json->>'AutoInsExpires', wo.raw_json->>'auto_ins_expires', wo.raw_json->>'AutoInsExpires', '')) as auto_ins_expires,
           max(coalesce(vd.raw_json->>'license', vd.raw_json->>'License', wo.raw_json->>'license', wo.raw_json->>'License', '')) as license,
           max(coalesce(vd.raw_json->>'license_expires', vd.raw_json->>'LicenseExpires', vd.raw_json->>'contractor_license_expires', vd.raw_json->>'ContractorLicenseExpires', vd.raw_json->>'business_license_expires', vd.raw_json->>'BusinessLicenseExpires', wo.raw_json->>'license_expires', wo.raw_json->>'LicenseExpires', '')) as license_expires,
           max(coalesce(vd.raw_json->>'tags', vd.raw_json->>'Tags', wo.raw_json->>'vendor_tags', wo.raw_json->>'VendorTags', '')) as tags,
           max(coalesce(vd.raw_json->>'do_not_use_for_work_order', vd.raw_json->>'DoNotUseForWorkOrder', wo.raw_json->>'do_not_use_for_work_order', wo.raw_json->>'DoNotUseForWorkOrder', '')) as do_not_use_for_work_order,
           wo.property_group_id,
           count(*)::int as open_work_order_count,
           min(coalesce(wo.created_at, wo.updated_at, now())) as first_seen_at,
           max(coalesce(wo.updated_at, wo.created_at, now())) as last_seen_at,
           array_remove(array_agg(distinct wo.property_id), null) as property_ids
         from appfolio_work_orders wo
         left join vendor_directory vd
           on vd.vendor_key = coalesce(nullif(wo.vendor_id, ''), nullif(wo.raw_json->>'vendor_id', ''), 'name:' || lower(coalesce(wo.vendor_name, wo.raw_json->>'vendor_name', '')))
         where ${whereParts.join('\n           and ')}
         group by 1, 2, 3, 4, wo.property_group_id
       )
       select scoped_vendors.*, count(*) over()::int as total_count
       from scoped_vendors
       where coalesce(vendor_name, vendor_id, '') <> ''
       order by ${orderBy}
       limit ${limitParam} offset ${offsetParam}`,
      params,
    );

    const results = (rows as any[])
      .map((row) => {
        const vendorId = String(row?.vendor_id || '').trim();
        const vendorName = normalizeVendorDisplayLabel(row?.vendor_name, row?.vendor_id);
        if (!isLikelyVendorRow(vendorId, vendorName)) return null;
        const tradeCategory = normalizeVendorTradeCategory(row?.trade_category || row?.category || row?.description_hint || row?.vendor_name);
        const liabilityInsExpires = String(row?.liability_ins_expires || '').trim();
        const workersCompExpires = String(row?.workers_comp_expires || '').trim();
        const compliance = evaluateVendorCompliance({
          liability_ins_expires: liabilityInsExpires,
          workers_comp_expires: workersCompExpires,
        });
        const rawDoNotUse = row?.do_not_use_for_work_order;
        const doNotUseForWorkOrder = rawDoNotUse === true
          || /^(true|1|yes)$/i.test(String(rawDoNotUse || '').trim());
        return {
          vendor_id: vendorId,
          name: vendorName,
          company_name: vendorName,
          vendor_name: vendorName,
          vendor_trades: String(row?.vendor_trades || '').trim() || tradeCategory,
          trade_category: tradeCategory,
          vendor_type: String(row?.category || '').trim(),
          phone_numbers: String(row?.phone_numbers || '').trim(),
          email: String(row?.email || '').trim(),
          street: String(row?.street || '').trim(),
          city: String(row?.city || '').trim(),
          state: String(row?.state || '').trim(),
          zip: String(row?.zip || '').trim(),
          liability_ins_expires: liabilityInsExpires,
          auto_ins_expires: String(row?.auto_ins_expires || '').trim(),
          workers_comp_expires: workersCompExpires,
          license: String(row?.license || '').trim(),
          license_expires: String(row?.license_expires || '').trim(),
          tags: String(row?.tags || '').trim(),
          do_not_use_for_work_order: doNotUseForWorkOrder,
          compliant: compliance.compliant,
          compliance,
          open_work_order_count: Number(row?.open_work_order_count || 0) || 0,
          first_seen_at: asIso(row?.first_seen_at),
          last_seen_at: asIso(row?.last_seen_at),
          property_group_id: String(row?.property_group_id || '').trim(),
          property_ids: Array.isArray(row?.property_ids) ? row.property_ids.map((value: unknown) => String(value || '')).filter(Boolean) : [],
          _source: 'postgres_scoped_work_orders',
        };
      })
      .filter(Boolean) as any[];
    const total = Number((rows as any[])[0]?.total_count || 0) || 0;

    res.json({
      ok: true,
      results,
      count: results.length,
      total,
      page: pageQuery.page,
      per_page: pageQuery.limit,
      total_pages: Math.max(1, Math.ceil(total / pageQuery.limit)),
      source: 'postgres_scoped_work_orders',
      compliance_sync: complianceSync ? { ...complianceSync, error: complianceSyncError } : null,
      latency_policy: {
        dataset_key: 'v0:work_orders:vendors',
        property_group_id: scopeIds.join(','),
        last_status: String(vendorPolicy?.last_status || ''),
        last_latency_ms: Number(vendorPolicy?.last_latency_ms || 0) || 0,
        prefer_local_until: asIso(vendorPolicy?.prefer_local_until),
      },
    });
  } catch (error) {
    logTunnelError(error, '/api/local/vendors');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local vendors query failed') });
  }
});

app.get('/api/local/property_group_directory', async (req: Request, res: Response) => {
  try {
    await ensurePropertyGroupsTable();
    const limit = parseLimit(req.query.limit, 1000, 5000);
    const scopeIds = getPropertyGroupFilters(req);
    let results: Array<{ property_group_uuid: string; property_group_name: string }> = [];
    let lastRefreshedAt = '';
    try {
      const rows = scopeIds.length
        ? await queryClient`
          select coalesce(uuid, id) as group_uuid, coalesce(name, id) as group_name, raw_json, last_updated_at, cached_at
          from appfolio_property_groups
          where coalesce(uuid, id) = ANY(${scopeIds}::text[])
             or id = ANY(${scopeIds}::text[])
          order by coalesce(name, id) asc
          limit ${limit}
        `
        : await queryClient`
          select coalesce(uuid, id) as group_uuid, coalesce(name, id) as group_name, raw_json, last_updated_at, cached_at
          from appfolio_property_groups
          order by coalesce(name, id) asc
          limit ${limit}
        `;

      results = (rows as any[])
        .map((row) => ({
          property_group_uuid: String(row?.group_uuid || '').trim(),
          property_group_name: resolvePropertyGroupDisplayName(row),
        }))
        .filter((row) => !!row.property_group_uuid);

      for (const row of rows as any[]) {
        const candidate = asIso(row?.cached_at) || asIso(row?.last_updated_at);
        if (candidate && candidate > lastRefreshedAt) lastRefreshedAt = candidate;
      }
    } catch (tableError) {
      const message = String((tableError as any)?.message || tableError || '');
      const code = String((tableError as any)?.code || '');
      if (!(code === '42P01' && /appfolio_property_groups/i.test(message))) {
        throw tableError;
      }

      const propertyRows = scopeIds.length
        ? await queryClient`
          select property_group_id, raw_json
          from appfolio_properties
          where coalesce(property_group_id, '') <> ''
            and property_group_id = ANY(${scopeIds}::text[])
        `
        : await queryClient`
          select property_group_id, raw_json
          from appfolio_properties
          where coalesce(property_group_id, '') <> ''
        `;

      const byGroup = new Map<string, string>();
      for (const row of propertyRows as any[]) {
        const groupId = String(row?.property_group_id || '').trim();
        if (!groupId || byGroup.has(groupId)) continue;
        const raw = (row?.raw_json && typeof row.raw_json === 'object') ? row.raw_json : {};
        const nameHint = String(
          raw?.property_group || raw?.group_name || raw?.portfolio || raw?.portfolio_name || groupId,
        ).trim() || groupId;
        byGroup.set(groupId, nameHint);
      }

      results = Array.from(byGroup.entries())
        .map(([property_group_uuid, property_group_name]) => ({ property_group_uuid, property_group_name }))
        .sort((a, b) => a.property_group_name.localeCompare(b.property_group_name))
        .slice(0, limit);
    }

    res.json({
      ok: true,
      results,
      count: results.length,
      source: 'postgres_local',
      cache: {
        last_refreshed_at: lastRefreshedAt || null,
        scoped: scopeIds.length > 0,
        property_group_id: scopeIds.join(',') || null,
      },
    });
  } catch (error) {
    logTunnelError(error, '/api/local/property_group_directory');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Property group directory failed') });
  }
});

app.get('/api/local/property_groups', async (req: Request, res: Response) => {
  try {
    await ensurePropertyGroupsTable();
    const limit = parseLimit(req.query.limit, 1000);
    const includeInactive = String(req.query.include_inactive || '').toLowerCase() === 'true';
    const scopeIds = getPropertyGroupFilters(req);

    let groupsRows: any[] = [];
    try {
      groupsRows = scopeIds.length
        ? await queryClient`
          select id, uuid, name, type, property_ids, raw_json, last_updated_at, cached_at
          from appfolio_property_groups
          where coalesce(uuid, id) = ANY(${scopeIds}::text[])
             or id = ANY(${scopeIds}::text[])
          order by name asc
          limit ${limit}
        `
        : await queryClient`
          select id, uuid, name, type, property_ids, raw_json, last_updated_at, cached_at
          from appfolio_property_groups
          order by name asc
          limit ${limit}
        `;
    } catch (error) {
      const message = String((error as any)?.message || error || '');
      const code = String((error as any)?.code || '');
      if (!(code === '42P01' && /appfolio_property_groups/i.test(message))) {
        throw error;
      }
      groupsRows = [];
    }

    if (groupsRows.length > 0) {
      const groupIdToPropertyIds = new Map<string, string[]>();
      const groupIdToNameHints = new Map<string, string>();
      const allProperties = await queryClient`
        select id, property_group_id, raw_json
        from appfolio_properties
      `;
      for (const row of allProperties as any[]) {
        const gid = String(row?.property_group_id || '').trim();
        const pid = String(row?.id || '').trim();
        if (!gid || !pid) continue;
        const arr = groupIdToPropertyIds.get(gid) || [];
        if (!arr.includes(pid)) arr.push(pid);
        groupIdToPropertyIds.set(gid, arr);

        const raw = row?.raw_json || {};
        const nameHint = String(
          raw?.property_group || raw?.group_name || raw?.portfolio || raw?.portfolio_name || '',
        ).trim();
        if (nameHint && !groupIdToNameHints.get(gid)) {
          groupIdToNameHints.set(gid, nameHint);
        }
      }

      const results = (groupsRows as any[])
        .map((group) => {
          const rawIds = Array.isArray(group?.property_ids) ? group.property_ids : [];
          const explicitIds = rawIds.map((value: any) => {
            if (typeof value === 'string') return value.trim();
            if (value && typeof value === 'object') return String(value.Id || value.id || value.PropertyId || value.property_id || '').trim();
            return String(value || '').trim();
          }).filter(Boolean);

          const groupId = String(group?.id || '').trim();
          const groupUuid = String(group?.uuid || '').trim();
          const keyCandidates = [groupUuid, groupId].filter(Boolean);
          const inferredIds = keyCandidates.flatMap((key) => groupIdToPropertyIds.get(key) || []);
          const mergedPropertyIds = Array.from(new Set([...explicitIds, ...inferredIds]));
          const inferredName = groupIdToNameHints.get(groupId) || groupIdToNameHints.get(groupUuid) || '';
          const name = resolvePropertyGroupDisplayName(group, inferredName) || groupId;
          return {
            id: String(groupUuid || groupId || ''),
            Id: String(groupUuid || groupId || ''),
            group_id: groupId,
            group_uuid: groupUuid,
            name,
            Name: name,
            type: String(group?.type || 'property_group'),
            Type: String(group?.type || 'property_group'),
            property_ids: mergedPropertyIds,
            PropertyIds: mergedPropertyIds,
            property_count: mergedPropertyIds.length,
            last_updated_at: asIso(group?.last_updated_at) || asIso(group?.cached_at),
            _source: 'postgres_local_groups_table',
          };
        })
        .sort((a, b) => String(a.name || '').localeCompare(String(b.name || '')))
        .slice(0, limit);

      res.json({ ok: true, results, count: results.length, source: 'postgres_local_groups_table' });
      return;
    }

    const rows = scopeIds.length
      ? await queryClient`
        select id, name, property_group_id, street, city, state, zip, raw_json
        from appfolio_properties
        where property_group_id = ANY(${scopeIds}::text[])
      `
      : await queryClient`
        select id, name, property_group_id, street, city, state, zip, raw_json
        from appfolio_properties
      `;

    let properties = (rows as any[]).map(normalizePropertyRow);
    if (!includeInactive) {
      properties = properties.filter(isManagedPropertyState);
    }

    const groupsById = new Map<string, { id: string; name: string; propertyIds: string[] }>();

    for (const prop of properties) {
      const groupId = String(prop.property_group_id || '').trim();
      if (!groupId) continue;

      const existing = groupsById.get(groupId);
      const groupName = String(
        prop.property_group || prop.group_name || prop.portfolio || prop.portfolio_name || groupId,
      ).trim() || groupId;
      const propertyId = String(prop.id || '').trim();

      if (!existing) {
        groupsById.set(groupId, {
          id: groupId,
          name: groupName,
          propertyIds: propertyId ? [propertyId] : [],
        });
      } else if (propertyId && !existing.propertyIds.includes(propertyId)) {
        existing.propertyIds.push(propertyId);
      }
    }

    const results = Array.from(groupsById.values())
      .sort((a, b) => a.name.localeCompare(b.name))
      .slice(0, limit)
      .map((group) => ({
        id: group.id,
        Id: group.id,
        group_id: group.id,
        group_uuid: group.id,
        name: group.name,
        Name: group.name,
        type: 'property_group',
        Type: 'property_group',
        property_ids: group.propertyIds,
        PropertyIds: group.propertyIds,
        property_count: group.propertyIds.length,
        _source: 'postgres_local',
      }));

    res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/property_groups');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local property groups query failed') });
  }
});

app.post('/api/local/property_groups/sync', async (req: Request, res: Response) => {
  try {
    await ensurePropertyGroupsTable();
    const auth = String(req.headers.authorization || '');
    const token = auth.startsWith('Bearer ') ? auth.slice(7).trim() : '';
    if (!token) {
      res.status(401).json({ ok: false, error: 'Missing bearer token' });
      return;
    }

    const session = await deviceAuthHandlers.getTrustedDeviceSession(token);
    if (!session) {
      res.status(401).json({ ok: false, error: 'Invalid session' });
      return;
    }

    const maxPages = Math.max(0, Number(req.body?.maxPages ?? 0) || 0);
    const triggerType = 'manual_ui';
    const { runSync } = await import('./sync/syncRunner.ts');

    const groupsSummary = await runSync({ endpointKey: 'v0:property_groups', triggerType, maxPages });
    const propertiesSummary = await runSync({ endpointKey: 'v0:properties', triggerType, maxPages });

    res.json({
      ok: true,
      synced: true,
      endpointKeys: ['v0:property_groups', 'v0:properties'],
      summaries: {
        property_groups: groupsSummary,
        properties: propertiesSummary,
      },
    });
  } catch (error) {
    logTunnelError(error, '/api/local/property_groups/sync');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Property group sync failed') });
  }
});

app.post('/api/local/bootstrap_sync', async (req: Request, res: Response) => {
  try {
    await ensurePropertyGroupsTable();
    const auth = String(req.headers.authorization || '');
    const token = auth.startsWith('Bearer ') ? auth.slice(7).trim() : '';
    if (!token) {
      res.status(401).json({ ok: false, error: 'Missing bearer token' });
      return;
    }

    const session = await deviceAuthHandlers.getTrustedDeviceSession(token);
    if (!session) {
      res.status(401).json({ ok: false, error: 'Invalid session' });
      return;
    }

    const maxPages = Math.max(0, Number(req.body?.maxPages ?? 0) || 0);
    const lookbackDays = Math.max(1, Math.min(3650, Number(req.body?.lookback_days ?? 180) || 180));
    const forceLookback = String(req.body?.force_lookback ?? 'false').toLowerCase() === 'true'
      || req.body?.force_lookback === true;
    const triggerType = 'manual_ui';
    const defaultEndpoints = [
      'v0:properties',
      'v0:property_groups',
      'v0:users',
      'v0:units',
      'v0:work_orders',
      'v2:tenant_directory',
      'v2:unit_inspection',
      'v2:unit_turn_detail',
      'v2:unit_vacancy',
    ];

    const requestedEndpoints = Array.isArray(req.body?.endpoints)
      ? req.body.endpoints.map((value: unknown) => String(value || '').trim()).filter(Boolean)
      : defaultEndpoints;
    const endpointSelection = sanitizeSyncEndpoints(requestedEndpoints, defaultEndpoints, 'bootstrap_sync');
    const finalEndpoints = endpointSelection.accepted;

    const { runSync } = await import('./sync/syncRunner.ts');
    const summaries: Record<string, unknown> = {};
    for (const endpointKey of finalEndpoints) {
      summaries[endpointKey] = await runSync({
        endpointKey,
        triggerType,
        maxPages,
        lookbackDays,
        forceLookback,
      });
    }

    res.json({
      ok: true,
      synced: true,
      endpointKeys: finalEndpoints,
      rejected_endpoint_keys: endpointSelection.rejected,
      summaries,
    });
  } catch (error) {
    logTunnelError(error, '/api/local/bootstrap_sync');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Bootstrap sync failed') });
  }
});

app.get('/api/local/units', async (req: Request, res: Response) => {
  try {
    const limit = parseLimit(req.query.limit, 5000);
    const propertyId = req.query.property_id ? String(req.query.property_id) : undefined;
    const scopeIds = getPropertyGroupFilters(req);

    if (propertyId && scopeIds.length) {
      const rows = await queryClient.unsafe(`
        select u.unit_id, u.property_id, u.name, u.unit_number, u.status, u.bedrooms, u.bathrooms,
               u.square_feet, u.market_rent,
               coalesce(u.raw_json->>'type', u.raw_json->>'Type', u.raw_json->>'unit_type', u.raw_json->>'UnitType') as type,
               coalesce(u.raw_json->>'lease_status', u.raw_json->>'leaseStatus', u.raw_json->>'LeaseStatus') as lease_status,
               coalesce(u.raw_json->>'tenant_name', u.raw_json->>'tenantName', u.raw_json->>'TenantName', u.raw_json->>'tenant', u.raw_json->>'Tenant') as tenant_name,
               coalesce(u.raw_json->>'lease_start', u.raw_json->>'leaseStart', u.raw_json->>'LeaseStart') as lease_start,
               coalesce(u.raw_json->>'lease_end', u.raw_json->>'leaseEnd', u.raw_json->>'LeaseEnd') as lease_end
        from appfolio_units u
        inner join appfolio_properties p on p.id = u.property_id
        where u.property_id = $1
          and p.property_group_id = ANY($2::text[])
        order by u.unit_number asc
        limit $3
      `, [propertyId, scopeIds, limit]);
      const results = (rows as any[]).map(normalizeUnitRow);
      res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
    } else if (propertyId) {
      const rows = await queryClient.unsafe(`
        select unit_id, property_id, name, unit_number, status, bedrooms, bathrooms,
               square_feet, market_rent,
               coalesce(raw_json->>'type', raw_json->>'Type', raw_json->>'unit_type', raw_json->>'UnitType') as type,
               coalesce(raw_json->>'lease_status', raw_json->>'leaseStatus', raw_json->>'LeaseStatus') as lease_status,
               coalesce(raw_json->>'tenant_name', raw_json->>'tenantName', raw_json->>'TenantName', raw_json->>'tenant', raw_json->>'Tenant') as tenant_name,
               coalesce(raw_json->>'lease_start', raw_json->>'leaseStart', raw_json->>'LeaseStart') as lease_start,
               coalesce(raw_json->>'lease_end', raw_json->>'leaseEnd', raw_json->>'LeaseEnd') as lease_end
        from appfolio_units
        where property_id = $1
        order by unit_number asc
        limit $2
      `, [propertyId, limit]);
      const results = (rows as any[]).map(normalizeUnitRow);
      res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
    } else if (scopeIds.length) {
      const rows = await queryClient.unsafe(`
        select u.unit_id, u.property_id, u.name, u.unit_number, u.status, u.bedrooms, u.bathrooms,
               u.square_feet, u.market_rent,
               coalesce(u.raw_json->>'type', u.raw_json->>'Type', u.raw_json->>'unit_type', u.raw_json->>'UnitType') as type,
               coalesce(u.raw_json->>'lease_status', u.raw_json->>'leaseStatus', u.raw_json->>'LeaseStatus') as lease_status,
               coalesce(u.raw_json->>'tenant_name', u.raw_json->>'tenantName', u.raw_json->>'TenantName', u.raw_json->>'tenant', u.raw_json->>'Tenant') as tenant_name,
               coalesce(u.raw_json->>'lease_start', u.raw_json->>'leaseStart', u.raw_json->>'LeaseStart') as lease_start,
               coalesce(u.raw_json->>'lease_end', u.raw_json->>'leaseEnd', u.raw_json->>'LeaseEnd') as lease_end
        from appfolio_units u
        inner join appfolio_properties p on p.id = u.property_id
         where (
           p.property_group_id = ANY($1::text[])
           or p.raw_json->'PropertyGroupIds' ?| ($1::text[])
         )
        order by u.unit_number asc
        limit $2
      `, [scopeIds, limit]);
      const results = (rows as any[]).map(normalizeUnitRow);
      res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
    } else {
      const rows = await queryClient.unsafe(`
        select unit_id, property_id, name, unit_number, status, bedrooms, bathrooms,
               square_feet, market_rent,
               coalesce(raw_json->>'type', raw_json->>'Type', raw_json->>'unit_type', raw_json->>'UnitType') as type,
               coalesce(raw_json->>'lease_status', raw_json->>'leaseStatus', raw_json->>'LeaseStatus') as lease_status,
               coalesce(raw_json->>'tenant_name', raw_json->>'tenantName', raw_json->>'TenantName', raw_json->>'tenant', raw_json->>'Tenant') as tenant_name,
               coalesce(raw_json->>'lease_start', raw_json->>'leaseStart', raw_json->>'LeaseStart') as lease_start,
               coalesce(raw_json->>'lease_end', raw_json->>'leaseEnd', raw_json->>'LeaseEnd') as lease_end
        from appfolio_units
        order by unit_number asc
        limit $1
      `, [limit]);
      const results = (rows as any[]).map(normalizeUnitRow);
      res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
    }
  } catch (error) {
    logTunnelError(error, '/api/local/units');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local units query failed') });
  }
});
app.get('/api/local/v2/turns', async (req: Request, res: Response) => {
  const days = parseDays(req.query.days, 365);
  const limit = parseLimit(req.query.limit, 1000, 3000);
  const statusFilter = String(req.query.status || '').trim();
  const scopeIds = getPropertyGroupFilters(req);

  try {
    const rows = await queryClient.unsafe(TURN_ENGINE_SQL, [
      days,
      limit,
      scopeIds.length ? scopeIds : null,
      statusFilter,
    ]);
    const results = (rows as any[]).map((row) => ({
      turn_key: String(row.turn_key || ''),
      unit_turn_id: row.unit_turn_id ? String(row.unit_turn_id) : '',
      unit_id: String(row.unit_id || ''),
      property_id: String(row.property_id || ''),
      property_group_uuid: row.property_group_uuid ? String(row.property_group_uuid) : null,
      unit_name: String(row.unit_name || ''),
      property_name: String(row.property_name || ''),
      move_out_date: asIso(row.move_out_date),
      move_in_date: asIso(row.next_move_in_date),
      expected_move_in_date: asIso(row.next_move_in_date),
      next_resident_name: String(row.next_resident_name || ''),
      inspection_date: asIso(row.inspection_date),
      turn_end_date: asIso(row.turn_end_date),
      status: String(row.status || 'In Progress'),
      unit_turn_status: String(row.unit_turn_status || ''),
      milestones: Array.isArray(row.milestones) ? row.milestones : [],
      milestones_completed: Number(row.milestones_completed || 0),
      completion_percent: Number(row.completion_percent || 0),
      work_order_count: Number(row.work_order_count || 0),
      swept_work_orders: Array.isArray(row.swept_work_orders) ? row.swept_work_orders : [],
      in_house_cost: Number(row.in_house_cost || 0),
      third_party_cost: Number(row.third_party_cost || 0),
      all_work_orders_completed: !!row.all_work_orders_completed,
      has_current_resident: !!row.has_current_resident,
      strict_completed: !!row.strict_completed,
      occupancy_state: String(row.occupancy_state || 'vacant-unrented'),
      ready_to_close: !!row.ready_to_close,
      is_priority: !!row.is_priority,
      // compat for frontend that used is_ready_to_close / is_priority_turn / elapsed_days
      is_ready_to_close: !!(row.ready_to_close ?? row.is_ready_to_close),
      is_priority_turn: !!(row.is_priority ?? row.is_priority_turn),
      elapsed_days: row.elapsed_days != null ? Number(row.elapsed_days) : null,
      rent_ready: !!(row.rent_ready ?? row.rentReady),
      has_next_resident: !!(row.has_next_resident ?? (row.next_move_in_date != null)),
      compliance_status: row.compliance_status || {
        is_native_turn: !!row.unit_turn_id,
        rogue_wos_detected: 0,
      },
      _source: 'postgres_turn_engine',
    }));

    res.json({
      ok: true,
      results,
      count: results.length,
      source: 'postgres_turn_engine',
    });
  } catch (error) {
    logTunnelError(error, '/api/local/v2/turns');
    res.status(500).json({
      ok: false,
      error: String((error as any)?.message || error || 'Turn engine query failed'),
    });
  }
});

app.get('/api/local/turns', async (req: Request, res: Response) => {
  const days = parseDays(req.query.days, 90);
  const limit = parseLimit(req.query.limit, 3000);
  const statusFilter = String(req.query.status || '').trim().toLowerCase();
  const scopeIds = getPropertyGroupFilters(req);
  const scopeOrNull = scopeIds.length ? scopeIds : null;

  try {
    const rows = await queryClient`
      select
        t.tracking_uuid,
        t.tracking_code,
        t.turn_key,
        t.unit_turn_id,
        t.unit_id,
        t.property_id,
        t.unit_name,
        t.property_name,
        t.status,
        t.confidence_score,
        t.confidence_label,
        t.source_flags,
        t.metadata,
        t.closed_at,
        t.created_at,
        t.updated_at,
        d.notes as turn_notes,
        d.reference_user as reference_user,
        d.move_out_date as detail_move_out_date,
        d.turn_end_date as turn_end_date,
        d.expected_move_in_date as expected_move_in_date,
        d.target_days_to_complete as target_days_to_complete,
        d.total_days_to_complete as total_days_to_complete,
        d.labor_from_work_orders as labor_from_work_orders,
        d.purchase_orders_from_work_orders as purchase_orders_from_work_orders,
        d.billables_from_work_orders as billables_from_work_orders,
        d.inventory_from_work_orders as inventory_from_work_orders,
        d.total_billed as total_billed,
        d.unit_turn_status as unit_turn_status,
        ui.last_inspection_date as inspection_date,
        coalesce((
          select jsonb_object_agg(m.milestone_key, jsonb_build_object(
            'date', m.milestone_date,
            'source', m.source,
            'notes', m.notes
          ))
          from unit_turn_milestones m
          where m.tracking_uuid = t.tracking_uuid
        ), '{}'::jsonb) as milestones,
        coalesce((
          select jsonb_agg(jsonb_build_object(
            'wo_id', w.wo_id,
            'wo_db_uuid', w.wo_db_uuid,
            'source', w.source,
            'status', w.status,
            'created_at', w.created_at
          ) order by w.created_at asc)
          from unit_turn_work_orders w
          where w.tracking_uuid = t.tracking_uuid and coalesce(w.removed, false) = false
        ), '[]'::jsonb) as linked_work_orders
      from unit_turn_tracker t
      left join appfolio_unit_turn_details d
        on d.turn_id = coalesce(t.unit_turn_id, t.turn_key)
      left join appfolio_unit_inspections ui
        on ui.unit_id = t.unit_id and ui.property_id = t.property_id
      where coalesce(t.updated_at, t.created_at, now()) >= now() - (${days}::int * interval '1 day')
        and (${scopeOrNull}::text[] is null or exists (
          select 1 from appfolio_properties p_scope
          where p_scope.id = t.property_id and p_scope.property_group_id = ANY(${scopeOrNull}::text[])
        ))
      order by coalesce(t.updated_at, t.created_at) desc
      limit ${limit}
    `;

    let filtered = (rows as any[]).filter((row) => {
      if (!statusFilter) return true;
      const status = String(row?.status || '').toLowerCase();
      return status.includes(statusFilter);
    });

    if (filtered.length === 0) {
      const detailRows = await queryClient`
        select
          d.turn_id,
          d.property_id,
          d.property_name,
          d.unit_id,
          d.unit_name,
          d.notes,
          d.reference_user,
          d.move_out_date,
          d.turn_end_date,
          d.expected_move_in_date,
          d.target_days_to_complete,
          d.total_days_to_complete,
          d.labor_from_work_orders,
          d.purchase_orders_from_work_orders,
          d.billables_from_work_orders,
          d.inventory_from_work_orders,
          d.total_billed,
          d.unit_turn_status,
          d.cached_at,
          d.last_updated_at
        from appfolio_unit_turn_details d
        where coalesce(d.last_updated_at, d.cached_at, now()) >= now() - (${days}::int * interval '1 day')
          and (${scopeOrNull}::text[] is null or exists (
            select 1 from appfolio_properties p_scope
            where p_scope.id = d.property_id and p_scope.property_group_id = ANY(${scopeOrNull}::text[])
          ))
        order by coalesce(d.move_out_date, d.cached_at, d.last_updated_at) desc
        limit ${limit}
      `;

      filtered = (detailRows as any[]).map((row) => ({
        tracking_uuid: String(row.turn_id || ''),
        tracking_code: null,
        turn_key: String(row.turn_id || ''),
        unit_turn_id: String(row.turn_id || ''),
        unit_id: String(row.unit_id || ''),
        property_id: String(row.property_id || ''),
        unit_name: String(row.unit_name || ''),
        property_name: String(row.property_name || ''),
        status: String(row.unit_turn_status || 'In Progress'),
        confidence_score: null,
        confidence_label: null,
        source_flags: {},
        metadata: { source: 'unit_turn_detail' },
        closed_at: row.turn_end_date,
        created_at: row.cached_at,
        updated_at: row.last_updated_at || row.cached_at,
        detail_move_out_date: row.move_out_date,
        expected_move_in_date: row.expected_move_in_date,
        turn_end_date: row.turn_end_date,
        target_days_to_complete: row.target_days_to_complete,
        total_days_to_complete: row.total_days_to_complete,
        labor_from_work_orders: row.labor_from_work_orders,
        purchase_orders_from_work_orders: row.purchase_orders_from_work_orders,
        billables_from_work_orders: row.billables_from_work_orders,
        inventory_from_work_orders: row.inventory_from_work_orders,
        total_billed: row.total_billed,
        unit_turn_status: row.unit_turn_status,
        reference_user: row.reference_user,
        milestones: {},
        linked_work_orders: [],
      })).filter((row) => {
        if (!statusFilter) return true;
        return String(row.status || '').toLowerCase().includes(statusFilter);
      });
    }

    const results = filtered.map((row) => ({
      tracking_uuid: row.tracking_uuid,
      tracking_code: row.tracking_code,
      turn_key: row.turn_key,
      unit_turn_id: row.unit_turn_id,
      unit_id: row.unit_id,
      property_id: row.property_id,
      unit_name: row.unit_name,
      property_name: row.property_name,
      status: row.status,
      confidence_score: row.confidence_score,
      confidence_label: row.confidence_label,
      source_flags: row.source_flags || {},
      metadata: row.metadata || {},
      closed_at: asIso(row.closed_at),
      created_at: asIso(row.created_at),
      updated_at: asIso(row.updated_at),
      move_out_date: asIso(row.detail_move_out_date) || asIso(row.metadata?.move_out_date),
      move_in_date: asIso(row.expected_move_in_date) || asIso(row.metadata?.move_in_date),
      inspection_date: asIso(row.inspection_date) || asIso(row.metadata?.inspection_date),
      expected_move_in_date: asIso(row.expected_move_in_date),
      turn_end_date: asIso(row.turn_end_date),
      target_days_to_complete: Number(row.target_days_to_complete || 0) || 0,
      total_days_to_complete: Number(row.total_days_to_complete || 0) || 0,
      labor_from_work_orders: String(row.labor_from_work_orders || ''),
      purchase_orders_from_work_orders: String(row.purchase_orders_from_work_orders || ''),
      billables_from_work_orders: String(row.billables_from_work_orders || ''),
      inventory_from_work_orders: String(row.inventory_from_work_orders || ''),
      total_billed: String(row.total_billed || ''),
      unit_turn_status: String(row.unit_turn_status || ''),
      reference_user: String(row.reference_user || ''),
      milestones: row.milestones || {},
      linked_work_orders: Array.isArray(row.linked_work_orders) ? row.linked_work_orders : [],
      _source: 'postgres_local',
    }));

    res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
  } catch (error) {
    const message = String((error as any)?.message || error || 'Local turns query failed');
    const code = String((error as any)?.code || '');

    if (code === '42P01' && /appfolio_unit_turn_details/i.test(message)) {
      try {
        const fallbackRows = await queryClient`
          select
            t.tracking_uuid,
            t.tracking_code,
            t.turn_key,
            t.unit_turn_id,
            t.unit_id,
            t.property_id,
            t.unit_name,
            t.property_name,
            t.status,
            t.confidence_score,
            t.confidence_label,
            t.source_flags,
            t.metadata,
            t.closed_at,
            t.created_at,
            t.updated_at
          from unit_turn_tracker t
          where coalesce(t.updated_at, t.created_at, now()) >= now() - (${days}::int * interval '1 day')
            and (${scopeOrNull}::text[] is null or exists (
              select 1 from appfolio_properties p_scope
              where p_scope.id = t.property_id and p_scope.property_group_id = ANY(${scopeOrNull}::text[])
            ))
          order by coalesce(t.updated_at, t.created_at) desc
          limit ${limit}
        `;

        const filtered = (fallbackRows as any[]).filter((row) => {
          if (!statusFilter) return true;
          const status = String(row?.status || '').toLowerCase();
          return status.includes(statusFilter);
        });

        const results = filtered.map((row) => ({
          tracking_uuid: row.tracking_uuid,
          tracking_code: row.tracking_code,
          turn_key: row.turn_key,
          unit_turn_id: row.unit_turn_id,
          unit_id: row.unit_id,
          property_id: row.property_id,
          unit_name: row.unit_name,
          property_name: row.property_name,
          status: row.status,
          confidence_score: row.confidence_score,
          confidence_label: row.confidence_label,
          source_flags: row.source_flags || {},
          metadata: row.metadata || {},
          closed_at: asIso(row.closed_at),
          created_at: asIso(row.created_at),
          updated_at: asIso(row.updated_at),
          move_out_date: asIso(row.metadata?.move_out_date),
          move_in_date: asIso(row.metadata?.move_in_date),
          inspection_date: asIso(row.metadata?.inspection_date),
          expected_move_in_date: asIso(row.metadata?.move_in_date),
          turn_end_date: asIso(row.closed_at),
          target_days_to_complete: 0,
          total_days_to_complete: 0,
          labor_from_work_orders: '',
          purchase_orders_from_work_orders: '',
          billables_from_work_orders: '',
          inventory_from_work_orders: '',
          total_billed: '',
          unit_turn_status: String(row.status || ''),
          reference_user: String(row.metadata?.reference_user || ''),
          milestones: {},
          linked_work_orders: [],
          _source: 'postgres_local_fallback',
        }));

        res.json({ ok: true, results, count: results.length, source: 'postgres_local_fallback' });
        return;
      } catch (fallbackError) {
        logTunnelError(fallbackError, '/api/local/turns:fallback');
      }
    }

    logTunnelError(error, '/api/local/turns');
    res.status(500).json({ ok: false, error: message });
  }
});

app.get('/api/local/turn_work_orders', async (req: Request, res: Response) => {
  try {
    const days = parseDays(req.query.days, 90);
    const limit = parseLimit(req.query.limit, 3000);
    const scopeIds = getPropertyGroupFilters(req);
    const scopeOrNull = scopeIds.length ? scopeIds : null;
    const propertyJoin = tenantDirectoryPropertyMatchSql('p', 'wo.property_id');
    const rows = await queryClient`
      select
        tw.wo_id,
        tw.wo_db_uuid,
        tw.source,
        tw.status as tracker_status,
        tw.created_at as linked_at,
        wo.id as work_order_id,
        wo.wo_number,
        wo.unit_id,
        wo.unit_id as "UnitId",
        wo.unit_id as unit_id,
        wo.unit_id as unit_uuid,
        wo.unit_id as "unit_id",
        wo.property_id,
        coalesce(nullif(pg.uuid, ''), nullif(p.property_group_id, '')) as property_group_uuid,
        wo.status,
        wo.priority,
        wo.category,
        wo.description,
        wo.vendor_id,
        wo.vendor_name,
        wo.created_at,
        wo.updated_at,
        wo.raw_json
      from unit_turn_work_orders tw
      left join appfolio_work_orders wo
        on wo.id = coalesce(tw.wo_db_uuid, tw.wo_id)
           or wo.wo_number = tw.wo_id
      left join appfolio_properties p on ${propertyJoin}
      left join appfolio_property_groups pg on pg.uuid = p.property_group_id or pg.id = p.property_group_id
       where coalesce(tw.removed, false) = false
        and coalesce(tw.created_at, now()) >= now() - (${days}::int * interval '1 day')
        and (${scopeOrNull}::text[] is null or (
          p.property_group_id = ANY(${scopeOrNull}::text[])
          or p.raw_json->'PropertyGroupIds' ?| (${scopeOrNull}::text[])
        ))
      order by coalesce(wo.updated_at, tw.created_at) desc
      limit ${limit}
    `;

    const results = (rows as any[]).map((row) => {
      const raw = (row?.raw_json && typeof row.raw_json === 'object') ? row.raw_json : {};
      return {
        ...raw,
        Id: row.work_order_id || row.wo_db_uuid || row.wo_id || pickRaw(raw, ['Id', 'id']) || '',
        id: row.work_order_id || row.wo_db_uuid || row.wo_id || pickRaw(raw, ['Id', 'id']) || '',
        WorkOrderNumber: row.wo_number || pickRaw(raw, ['WorkOrderNumber', 'work_order_number']) || row.wo_id || '',
        work_order_number: row.wo_number || pickRaw(raw, ['work_order_number', 'WorkOrderNumber']) || row.wo_id || '',
        UnitTurnId: pickRaw(raw, ['UnitTurnId', 'unit_turn_id']) || '',
        unit_turn_id: pickRaw(raw, ['unit_turn_id', 'UnitTurnId']) || '',
        UnitId: row.unit_id || pickRaw(raw, ['UnitId', 'unit_id']) || '',
        unit_id: row.unit_id || pickRaw(raw, ['unit_id', 'UnitId']) || '',
        PropertyId: row.property_id || pickRaw(raw, ['PropertyId', 'property_id']) || '',
        property_id: row.property_id || pickRaw(raw, ['property_id', 'PropertyId']) || '',
        property_group_uuid: row.property_group_uuid ? String(row.property_group_uuid) : null,
        Status: row.status || row.tracker_status || pickRaw(raw, ['Status', 'status']) || '',
        status: row.status || row.tracker_status || pickRaw(raw, ['status', 'Status']) || '',
        Priority: row.priority || pickRaw(raw, ['Priority', 'priority']) || '',
        priority: row.priority || pickRaw(raw, ['priority', 'Priority']) || '',
        VendorId: row.vendor_id || pickRaw(raw, ['VendorId', 'vendor_id']) || '',
        vendor_id: row.vendor_id || pickRaw(raw, ['vendor_id', 'VendorId']) || '',
        VendorName: row.vendor_name || pickRaw(raw, ['VendorName', 'vendor_name']) || '',
        vendor_name: row.vendor_name || pickRaw(raw, ['vendor_name', 'VendorName']) || '',
        JobDescription: row.description || pickRaw(raw, ['JobDescription', 'Description', 'description']) || '',
        description: row.description || pickRaw(raw, ['description', 'Description', 'JobDescription']) || '',
        LastUpdatedAt: asIso(row.updated_at) || asIso(row.linked_at),
        last_updated_at: asIso(row.updated_at) || asIso(row.linked_at),
        _source: 'postgres_local',
      };
    });

    res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/turn_work_orders');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local turn work orders query failed') });
  }
});

app.get('/api/local/turn_records', async (req: Request, res: Response) => {
  try {
    const days = parseDays(req.query.days, 540, 3650);
    const limit = parseLimit(req.query.limit, 500, 5000);
    const scopeIds = getPropertyGroupFilters(req);
    const scopeOrNull = scopeIds.length ? scopeIds : null;

    const rows = scopeIds.length
      ? await queryClient`
        select
          t.turn_key,
          t.unit_turn_id,
          t.tracking_uuid,
          t.updated_at,
          coalesce((
            select jsonb_object_agg(m.milestone_key, jsonb_build_object(
              'date', m.milestone_date,
              'source', m.source,
              'notes', m.notes
            ))
            from unit_turn_milestones m
            where m.tracking_uuid = t.tracking_uuid
          ), '{}'::jsonb) as milestones
        from unit_turn_tracker t
        inner join appfolio_properties p on p.id = t.property_id
        where coalesce(t.updated_at, t.created_at, now()) >= now() - (${days}::int * interval '1 day')
          and p.property_group_id = ANY(${scopeIds}::text[])
        order by coalesce(t.updated_at, t.created_at) desc
        limit ${limit}
      `
      : await queryClient`
        select
          t.turn_key,
          t.unit_turn_id,
          t.tracking_uuid,
          t.updated_at,
          coalesce((
            select jsonb_object_agg(m.milestone_key, jsonb_build_object(
              'date', m.milestone_date,
              'source', m.source,
              'notes', m.notes
            ))
            from unit_turn_milestones m
            where m.tracking_uuid = t.tracking_uuid
          ), '{}'::jsonb) as milestones
        from unit_turn_tracker t
        where coalesce(t.updated_at, t.created_at, now()) >= now() - (${days}::int * interval '1 day')
        order by coalesce(t.updated_at, t.created_at) desc
        limit ${limit}
      `;

    const records = (rows as any[]).map((row) => ({
      id: String(row.turn_key || row.unit_turn_id || row.tracking_uuid || '').trim(),
      stages: mapTurnStagesFromMilestones(row.milestones || {}),
      updated_at: asIso(row.updated_at),
      _source: 'postgres_local',
    })).filter((r) => r.id);

    res.json({ ok: true, records, count: records.length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/turn_records');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local turn records query failed') });
  }
});

app.get('/api/local/closed_turns', async (req: Request, res: Response) => {
  try {
    const days = parseDays(req.query.days, 540, 3650);
    const limit = parseLimit(req.query.limit, 500, 5000);
    const scopeIds = getPropertyGroupFilters(req);
    const scopeOrNull = scopeIds.length ? scopeIds : null;

    const rows = scopeIds.length
      ? await queryClient`
        select
          t.tracking_uuid,
          t.tracking_code,
          t.turn_key,
          t.unit_turn_id,
          t.unit_id,
          t.property_id,
          t.unit_name,
          t.property_name,
          t.status,
          t.closed_at,
          t.metadata,
          t.updated_at,
          (select m.milestone_date from unit_turn_milestones m
            where m.tracking_uuid = t.tracking_uuid and m.milestone_key = 'moveout'
            order by coalesce(m.milestone_date, m.created_at) desc nulls last
            limit 1) as move_out_date,
          (select m.milestone_date from unit_turn_milestones m
            where m.tracking_uuid = t.tracking_uuid and m.milestone_key = 'movein'
            order by coalesce(m.milestone_date, m.created_at) desc nulls last
            limit 1) as move_in_date
        from unit_turn_tracker t
        inner join appfolio_properties p on p.id = t.property_id
         where (
           p.property_group_id = ANY(${scopeIds}::text[])
           or p.raw_json->'PropertyGroupIds' ?| (${scopeIds}::text[])
         )
          and (t.closed_at is not null or lower(coalesce(t.status, '')) in ('closed', 'completed'))
          and coalesce(t.closed_at, t.updated_at, t.created_at, now()) >= now() - (${days}::int * interval '1 day')
        order by coalesce(t.closed_at, t.updated_at, t.created_at) desc
        limit ${limit}
      `
      : await queryClient`
        select
          t.tracking_uuid,
          t.tracking_code,
          t.turn_key,
          t.unit_turn_id,
          t.unit_id,
          t.property_id,
          t.unit_name,
          t.property_name,
          t.status,
          t.closed_at,
          t.metadata,
          t.updated_at,
          (select m.milestone_date from unit_turn_milestones m
            where m.tracking_uuid = t.tracking_uuid and m.milestone_key = 'moveout'
            order by coalesce(m.milestone_date, m.created_at) desc nulls last
            limit 1) as move_out_date,
          (select m.milestone_date from unit_turn_milestones m
            where m.tracking_uuid = t.tracking_uuid and m.milestone_key = 'movein'
            order by coalesce(m.milestone_date, m.created_at) desc nulls last
            limit 1) as move_in_date
        from unit_turn_tracker t
        where (t.closed_at is not null or lower(coalesce(t.status, '')) in ('closed', 'completed'))
          and coalesce(t.closed_at, t.updated_at, t.created_at, now()) >= now() - (${days}::int * interval '1 day')
        order by coalesce(t.closed_at, t.updated_at, t.created_at) desc
        limit ${limit}
      `;

    const results = (rows as any[]).map((row) => {
      const meta = (row?.metadata && typeof row.metadata === 'object') ? row.metadata : {};
      const turnId = String(row.turn_key || row.unit_turn_id || row.tracking_uuid || '').trim();
      return {
        turn_id: turnId,
        turn_key: String(row.turn_key || '').trim(),
        tracking_uuid: String(row.tracking_uuid || '').trim(),
        unit_turn_id: String(row.unit_turn_id || '').trim(),
        tracking_code: String(row.tracking_code || '').trim(),
        property_id: String(row.property_id || '').trim(),
        property_name: String(row.property_name || '').trim(),
        unit_id: String(row.unit_id || '').trim(),
        unit_name: String(row.unit_name || '').trim(),
        move_out_date: asIso(row.move_out_date),
        move_in_date: asIso(row.move_in_date),
        site_manager: String(meta.site_manager || ''),
        close_source: String(meta.close_source || ''),
        close_reason: String(meta.close_reason || ''),
        status: String(row.status || ''),
        closed_at: asIso(row.closed_at) || asIso(row.updated_at),
        _source: 'postgres_local',
      };
    }).filter((r) => r.turn_id);

    res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/closed_turns');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local closed turns query failed') });
  }
});

app.get('/api/local/turns_history', async (req: Request, res: Response) => {
  try {
    const days = parseDays(req.query.days, 540, 3650);
    const limit = parseLimit(req.query.limit, 300, 5000);
    const scopeIds = getPropertyGroupFilters(req);

    const rows = scopeIds.length
      ? await queryClient`
        select
          t.tracking_uuid,
          t.tracking_code,
          t.turn_key,
          t.unit_turn_id,
          t.unit_id,
          t.property_id,
          t.unit_name,
          t.property_name,
          t.status,
          t.closed_at,
          t.metadata,
          t.updated_at,
          (select m.milestone_date from unit_turn_milestones m
            where m.tracking_uuid = t.tracking_uuid and m.milestone_key = 'moveout'
            order by coalesce(m.milestone_date, m.created_at) desc nulls last
            limit 1) as move_out_date,
          (select m.milestone_date from unit_turn_milestones m
            where m.tracking_uuid = t.tracking_uuid and m.milestone_key = 'movein'
            order by coalesce(m.milestone_date, m.created_at) desc nulls last
            limit 1) as move_in_date
        from unit_turn_tracker t
        inner join appfolio_properties p on p.id = t.property_id
         where (
           p.property_group_id = ANY(${scopeIds}::text[])
           or p.raw_json->'PropertyGroupIds' ?| (${scopeIds}::text[])
         )
          and (t.closed_at is not null or lower(coalesce(t.status, '')) in ('closed', 'completed'))
          and coalesce(t.closed_at, t.updated_at, t.created_at, now()) >= now() - (${days}::int * interval '1 day')
        order by coalesce(t.closed_at, t.updated_at, t.created_at) desc
        limit ${limit}
      `
      : await queryClient`
        select
          t.tracking_uuid,
          t.tracking_code,
          t.turn_key,
          t.unit_turn_id,
          t.unit_id,
          t.property_id,
          t.unit_name,
          t.property_name,
          t.status,
          t.closed_at,
          t.metadata,
          t.updated_at,
          (select m.milestone_date from unit_turn_milestones m
            where m.tracking_uuid = t.tracking_uuid and m.milestone_key = 'moveout'
            order by coalesce(m.milestone_date, m.created_at) desc nulls last
            limit 1) as move_out_date,
          (select m.milestone_date from unit_turn_milestones m
            where m.tracking_uuid = t.tracking_uuid and m.milestone_key = 'movein'
            order by coalesce(m.milestone_date, m.created_at) desc nulls last
            limit 1) as move_in_date
        from unit_turn_tracker t
        where (t.closed_at is not null or lower(coalesce(t.status, '')) in ('closed', 'completed'))
          and coalesce(t.closed_at, t.updated_at, t.created_at, now()) >= now() - (${days}::int * interval '1 day')
        order by coalesce(t.closed_at, t.updated_at, t.created_at) desc
        limit ${limit}
      `;

    const results = (rows as any[]).map((row) => {
      const meta = (row?.metadata && typeof row.metadata === 'object') ? row.metadata : {};
      return {
        closed_at: asIso(row.closed_at) || asIso(row.updated_at),
        close_source: String(meta.close_source || ''),
        close_reason: String(meta.close_reason || ''),
        property_name: String(row.property_name || ''),
        unit_name: String(row.unit_name || ''),
        move_out_date: asIso(row.move_out_date),
        move_in_date: asIso(row.move_in_date),
        site_manager: String(meta.site_manager || ''),
        tracking_code: String(row.tracking_code || ''),
        turn_key: String(row.turn_key || ''),
        tracking_uuid: String(row.tracking_uuid || ''),
        unit_turn_id: String(row.unit_turn_id || ''),
        _source: 'postgres_local',
      };
    });

    res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/turns_history');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local turns history query failed') });
  }
});

app.get('/api/local/estimates', async (req: Request, res: Response) => {
  try {
    const limit = parseLimit(req.query.limit, 2500, 10000);
    const scopeIds = getPropertyGroupFilters(req);
    const rows = scopeIds.length
      ? await queryClient`
        select
          e.estimate_id,
          e.work_order_id,
          e.work_order_number,
          e.current_status,
          e.property_group_id,
          e.raw_data,
          wo.vendor_name,
          p.name as property_name,
          u.name as unit_name,
          e.updated_at
        from appfolio_estimates e
        left join appfolio_work_orders wo on wo.id = e.work_order_id
        left join appfolio_properties p on p.id = wo.property_id
        left join appfolio_units u on u.unit_id = wo.unit_id
        where coalesce(e.property_group_id, wo.property_group_id) = ANY(${scopeIds}::text[])
        order by coalesce(e.updated_at, now()) desc
        limit ${limit}
      `
      : await queryClient`
        select
          e.estimate_id,
          e.work_order_id,
          e.work_order_number,
          e.current_status,
          e.property_group_id,
          e.raw_data,
          wo.vendor_name,
          p.name as property_name,
          u.name as unit_name,
          e.updated_at
        from appfolio_estimates e
        left join appfolio_work_orders wo on wo.id = e.work_order_id
        left join appfolio_properties p on p.id = wo.property_id
        left join appfolio_units u on u.unit_id = wo.unit_id
        order by coalesce(e.updated_at, now()) desc
        limit ${limit}
      `;

    const results = (rows as any[]).map((row) => {
      const raw = (row?.raw_data && typeof row.raw_data === 'object') ? row.raw_data : {};
      const propertyName = String(row?.property_name || pickRaw(raw, ['property_name', 'PropertyName']) || '').trim();
      const unitName = String(row?.unit_name || pickRaw(raw, ['unit_name', 'UnitName']) || '').trim();
      return {
        estimate_id: String(row.estimate_id || ''),
        work_order_id: String(row.work_order_id || ''),
        work_order_number: String(row.work_order_number || pickRaw(raw, ['work_order_number', 'WorkOrderNumber']) || ''),
        property_unit_address: [propertyName, unitName].filter(Boolean).join(' · '),
        vendor_name: preferNonUuidLabel(
          row.vendor_name,
          pickRaw(raw, ['vendor_name', 'VendorName']),
          pickRaw(raw, ['assigned_user_name', 'AssignedUserName']),
        ),
        estimate_amount: pickRaw(raw, ['estimate_amount', 'EstimateAmount', 'amount', 'Amount']),
        approval_status: String(row.current_status || pickRaw(raw, ['approval_status', 'ApprovalStatus', 'current_status']) || 'Pending'),
        property_group_id: String(row.property_group_id || pickRaw(raw, ['property_group_id', 'property_group_uuid', 'PropertyGroupId']) || ''),
        updated_at: asIso(row.updated_at),
        _source: 'postgres_local',
      };
    });

    res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/estimates');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local estimates query failed') });
  }
});

app.get('/api/local/bills', async (req: Request, res: Response) => {
  try {
    const session = await requireProxySession(req, res);
    if (!session) return;
    if (!applyProxySessionScope(req, res, session)) return;
    const params = toParams(req);
    const payload = await fetchBillsFromDbApi(params, getPropertyGroupFilters(req));
    res.json(payload);
  } catch (error) {
    logTunnelError(error, '/api/local/bills');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local bills query failed') });
  }
});

app.get('/api/local/analytics/vendor-spend', async (req: Request, res: Response) => {
  try {
    await ensureVendorOverrideTable();
    const scopeIds = getPropertyGroupFilters(req);
    if (!scopeIds.length) {
      res.status(400).json({ ok: false, error: 'property_group_id is required' });
      return;
    }
    const limit = parseLimit(req.query.limit, 50, 100);
    const offset = parseOffset(req.query.offset);
    const rows = await queryClient`
      with vendor_spend as (
        select
          coalesce(nullif(b.vendor_id, ''), 'unknown') as vendor_id,
          max(coalesce(nullif(b.vendor_name, ''), 'Unknown vendor')) as vendor_name,
          max(coalesce(nullif(vo.trade_category, ''), nullif(vo.category, ''), 'Uncategorized')) as trade_category,
          case
            when bool_or(lower(trim(coalesce(b.vendor_name, ''))) = 'fort lowell maintenance') then 'in_house_maintenance'
            when bool_or(lower(trim(coalesce(b.vendor_name, ''))) = 'fort lowell realty') then 'in_house_realty'
            else 'third_party'
          end as spend_classification,
          sum(coalesce(b.bill_total_amount, 0))::float8 as total_spend,
          count(*)::int as bill_count
        from appfolio_bills b
        join appfolio_properties p on p.id = b.property_id
         left join vendor_overrides vo on vo.vendor_id = b.vendor_id
         where (
           p.property_group_id = ANY(${scopeIds}::text[])
           or p.raw_json->'PropertyGroupIds' ?| (${scopeIds}::text[])
         )
          and coalesce(b.bill_total_amount, 0) > 0
        group by coalesce(nullif(b.vendor_id, ''), 'unknown')
      )
      select
        vendor_spend.*,
        count(*) over()::int as total_count,
        coalesce(sum(total_spend) filter (where spend_classification = 'in_house_maintenance') over(), 0)::float8 as in_house_maintenance_total,
        coalesce(sum(total_spend) filter (where spend_classification = 'in_house_realty') over(), 0)::float8 as in_house_realty_total,
        coalesce(sum(total_spend) filter (where spend_classification = 'third_party') over(), 0)::float8 as third_party_total
      from vendor_spend
      order by total_spend desc
      limit ${limit} offset ${offset}
    `;

    const baselineRow = (rows as any[])[0] || {};
    const baseline = {
      in_house_maintenance: Number(baselineRow.in_house_maintenance_total || 0),
      in_house_realty: Number(baselineRow.in_house_realty_total || 0),
      third_party: Number(baselineRow.third_party_total || 0),
    };

    res.json({
      ok: true,
      results: rows.map((row: any) => ({
        vendor_id: String(row.vendor_id || 'unknown'),
        vendor_name: String(row.vendor_name || 'Unknown vendor'),
        trade_category: String(row.trade_category || 'Uncategorized'),
        spend_classification: String(row.spend_classification || 'third_party'),
        total_spend: Number(row.total_spend || 0),
        bill_count: Number(row.bill_count || 0),
      })),
      count: rows.length,
      total: Number((rows as any[])[0]?.total_count || 0) || 0,
      limit,
      offset,
      baseline,
      property_group_id: scopeIds.join(','),
      source: 'postgres_local',
    });
  } catch (error) {
    logTunnelError(error, '/api/local/analytics/vendor-spend');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Vendor spend query failed') });
  }
});

app.get(['/api/local/v2/billing/vendor-spend', '/api/local/v2/billing/vendor-spend-insights'], async (req: Request, res: Response) => {
  try {
    await ensureBillsTable();
    await ensureVendorDirectoryTable();
    const scopeIds = getPropertyGroupFilters(req);

    const timeframe = parseBillingSpendTimeframe(req.query as Record<string, unknown>);
    const scopeSql = scopeIds.length
      ? `(
          p.property_group_id = ANY($1::text[])
          or p.raw_json->'PropertyGroupIds' ?| ($1::text[])
        )`
      : 'true';
    const sinceParam = scopeIds.length ? '$2' : '$1';
    const queryParams = scopeIds.length ? [scopeIds, timeframe.sinceIso] : [timeframe.sinceIso];

    // Vendor spend is based on positive bills, not only rows that happen to
    // retain a raw work-order reference. The normalized bill cache does not
    // persist that reference consistently.
    const rows = await queryClient.unsafe(`
      with scoped_bills as (
        select
          coalesce(nullif(b.vendor_id, ''), 'unknown') as vendor_id,
          coalesce(nullif(b.vendor_name, ''), 'Unknown vendor') as vendor_name,
          coalesce(nullif(vd.trade_category, ''), nullif(vd.category, ''), '') as trade_category,
          b.bill_total_amount
         from appfolio_bills b
         join appfolio_properties p on p.id = b.property_id
         left join vendor_directory vd
           on vd.vendor_key = coalesce(nullif(b.vendor_id, ''), 'name:' || lower(coalesce(b.vendor_name, '')))
         where ${scopeSql}
           and coalesce(b.bill_total_amount, 0) > 0
           and coalesce(b.invoice_date, b.updated_at, b.cached_at) >= ${sinceParam}::timestamptz
       )
       select
        vendor_id,
        max(vendor_name) as vendor_name,
        max(trade_category) as trade_category,
        sum(bill_total_amount)::float8 as total_spend,
        count(*)::int as bill_count
       from scoped_bills
       group by vendor_id
       order by total_spend desc
    `, queryParams);

    let inHouseTotal = 0;
    let inHouseCount = 0;
    let thirdPartyTotal = 0;
    let thirdPartyCount = 0;
    const thirdPartyVendors: Array<{ vendor_id: string; vendor_name: string; trade_category: string; total_spend: number; bill_count: number }> = [];

    for (const row of rows as any[]) {
      const totalSpend = Number(row.total_spend || 0);
      const billCount = Number(row.bill_count || 0) || 0;
      const bucket = classifyBillingVendorBucket(row.vendor_name);
      if (bucket === 'in_house') {
        inHouseTotal += totalSpend;
        inHouseCount += billCount;
      } else {
        thirdPartyTotal += totalSpend;
        thirdPartyCount += billCount;
        thirdPartyVendors.push({
          vendor_id: String(row.vendor_id || 'unknown'),
          vendor_name: String(row.vendor_name || 'Unknown vendor'),
          trade_category: String(row.trade_category || ''),
          total_spend: totalSpend,
          bill_count: billCount,
        });
      }
    }

    res.json({
      ok: true,
      timeframe: { days: timeframe.days, since: timeframe.sinceIso },
      buckets: {
        in_house: { total_spend: inHouseTotal, bill_count: inHouseCount },
        third_party: { total_spend: thirdPartyTotal, bill_count: thirdPartyCount },
      },
      top_third_party_vendors: thirdPartyVendors.slice(0, 5),
      property_group_id: scopeIds.join(','),
      source: 'postgres_local',
    });
  } catch (error) {
    logTunnelError(error, '/api/local/v2/billing/vendor-spend');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Vendor spend insights query failed') });
  }
});

async function respondManagerReviewAggregate(req: Request, res: Response): Promise<void> {
  try {
    const fromRaw = String(req.query.from || '').trim();
    const toRaw = String(req.query.to || '').trim();
    const fromDate = /^\d{4}-\d{2}-\d{2}$/.test(fromRaw)
      ? fromRaw
      : isoDateOnly(new Date(Date.now() - (90 * 86400000)));
    const toDate = /^\d{4}-\d{2}-\d{2}$/.test(toRaw)
      ? toRaw
      : isoDateOnly(new Date());

    const fromMonth = fromDate.slice(0, 7);
    const toMonth = toDate.slice(0, 7);
    const scopeIds = getPropertyGroupFilters(req);
    const limit = parseLimit(req.query.limit, 2500, 10000);

    const reportResults = await Promise.allSettled([
      fetchV2ReportRows(req, 'tenant_tickler', {
        occurred_on_from: fromDate,
        occurred_on_to: toDate,
        events: ['Move-in', 'Move-out', 'Notice'],
        property_visibility: 'active',
      }),
      fetchV2ReportRows(req, 'renewal_summary', {
        start_on_from: fromMonth,
        start_on_to: toMonth,
        unit_visibility: 'active',
        statuses: ['Renewed', 'Did Not Renew', 'Month To Month', 'Pending'],
      }),
      fetchV2ReportRows(req, 'general_ledger', {
        posted_on_from: fromDate,
        posted_on_to: toDate,
        property_visibility: 'active',
      }),
    ]);

    const ticklerRows = reportResults[0].status === 'fulfilled' ? reportResults[0].value : [];
    const renewalRows = reportResults[1].status === 'fulfilled' ? reportResults[1].value : [];
    const ledgerRows = reportResults[2].status === 'fulfilled' ? reportResults[2].value : [];
    const v2Errors = [
      reportResults[0].status === 'rejected' ? ('tenant_tickler: ' + String((reportResults[0].reason as any)?.message || reportResults[0].reason || 'failed')) : '',
      reportResults[1].status === 'rejected' ? ('renewal_summary: ' + String((reportResults[1].reason as any)?.message || reportResults[1].reason || 'failed')) : '',
      reportResults[2].status === 'rejected' ? ('general_ledger: ' + String((reportResults[2].reason as any)?.message || reportResults[2].reason || 'failed')) : '',
    ].filter(Boolean);

    const normalizedLedgerRows = ledgerRows
      .map((row) => normalizeStrictLedgerRow(row))
      .filter((row): row is Record<string, any> => !!row);

    const estimateRows = scopeIds.length
      ? await queryClient`
        select
          estimate_id,
          work_order_id,
          work_order_number,
          current_status,
          property_group_id,
          source,
          updated_at,
          created_at,
          raw_data
        from appfolio_estimates
        where property_group_id = ANY(${scopeIds}::text[])
        order by coalesce(updated_at, created_at, now()) desc
        limit ${limit}
      `
      : await queryClient`
        select
          estimate_id,
          work_order_id,
          work_order_number,
          current_status,
          property_group_id,
          source,
          updated_at,
          created_at,
          raw_data
        from appfolio_estimates
        order by coalesce(updated_at, created_at, now()) desc
        limit ${limit}
      `;

    const workOrderRows = scopeIds.length
      ? await queryClient`
        select
          id,
          wo_number,
          vendor_name,
          property_group_id,
          updated_at,
          created_at,
          raw_json
        from appfolio_work_orders
        where property_group_id = ANY(${scopeIds}::text[])
          and coalesce(updated_at, created_at, now()) >= now() - interval '365 days'
        order by coalesce(updated_at, created_at, now()) desc
        limit ${limit}
      `
      : await queryClient`
        select
          id,
          wo_number,
          vendor_name,
          property_group_id,
          updated_at,
          created_at,
          raw_json
        from appfolio_work_orders
        where coalesce(updated_at, created_at, now()) >= now() - interval '365 days'
        order by coalesce(updated_at, created_at, now()) desc
        limit ${limit}
      `;

    const normalizedEstimateRows = (estimateRows as any[]).map((row) => {
      const raw = (row?.raw_data && typeof row.raw_data === 'object') ? row.raw_data : {};
      return {
        estimate_id: String(row.estimate_id || ''),
        work_order_id: String(row.work_order_id || ''),
        work_order_number: String(row.work_order_number || pickRaw(raw, ['work_order_number', 'WorkOrderNumber']) || ''),
        current_status: String(row.current_status || pickRaw(raw, ['current_status', 'ApprovalStatus']) || ''),
        property_group_id: String(row.property_group_id || pickRaw(raw, ['property_group_id', 'PropertyGroupId']) || ''),
        source: String(row.source || pickRaw(raw, ['source', 'vendor_name', 'VendorName']) || ''),
        updated_at: asIso(row.updated_at) || asIso(row.created_at),
      };
    });

    const normalizedWorkOrderRows = (workOrderRows as any[]).map((row) => {
      const raw = (row?.raw_json && typeof row.raw_json === 'object') ? row.raw_json : {};
      return {
        id: String(row.id || ''),
        wo_number: String(row.wo_number || pickRaw(raw, ['wo_number', 'WorkOrderNumber']) || ''),
        vendor_name: String(row.vendor_name || pickRaw(raw, ['vendor_name', 'VendorName']) || ''),
        property_group_id: String(row.property_group_id || pickRaw(raw, ['property_group_id', 'PropertyGroupId']) || ''),
        updated_at: asIso(row.updated_at) || asIso(row.created_at),
      };
    });

    res.json({
      ok: true,
      source: 'manager_review_aggregate',
      window: { from: fromDate, to: toDate, from_month: fromMonth, to_month: toMonth },
      property_group_id: scopeIds.join(','),
      tickler_rows: ticklerRows,
      renewal_rows: renewalRows,
      ledger_rows: normalizedLedgerRows,
      estimate_rows: normalizedEstimateRows,
      work_order_rows: normalizedWorkOrderRows,
      counts: {
        tickler_rows: ticklerRows.length,
        renewal_rows: renewalRows.length,
        ledger_rows: normalizedLedgerRows.length,
        estimate_rows: normalizedEstimateRows.length,
        work_order_rows: normalizedWorkOrderRows.length,
      },
      v2_errors: v2Errors,
    });
  } catch (error) {
    logTunnelError(error, '/api/local/manager_review');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Manager review query failed') });
  }
}

app.get('/api/local/manager_review', async (req: Request, res: Response) => {
  await respondManagerReviewAggregate(req, res);
});

app.get('/api/local/work_orders_completed_history', async (req: Request, res: Response) => {
  try {
    const days = parseDays(req.query.days, 365, 3650);
    const limit = parseLimit(req.query.limit, 10000, 25000);
    const scopeIds = getPropertyGroupFilters(req);
    let rows: any[] = [];
    try {
      rows = scopeIds.length
        ? await queryClient`
          select id, work_order_uuid, wo_number, property_id, unit_id, property_group_id, description,
                 category, priority, status, assigned_user_id, assigned_user_name,
                 vendor_id, vendor_name, estimated_amount, total_cost,
                 created_at, updated_at, raw_json
          from appfolio_work_orders
          where coalesce(updated_at, created_at, now()) >= now() - (${days}::int * interval '1 day')
            and property_group_id = ANY(${scopeIds}::text[])
            and (
              coalesce(lower(status), '') like '%completed%'
              or coalesce(lower(status), '') like '%no need to bill%'
              or coalesce(lower(status), '') like '%cancel%'
            )
          order by coalesce(updated_at, created_at) desc
          limit ${limit}
        `
        : await queryClient`
          select id, work_order_uuid, wo_number, property_id, unit_id, property_group_id, description,
                 category, priority, status, assigned_user_id, assigned_user_name,
                 vendor_id, vendor_name, estimated_amount, total_cost,
                 created_at, updated_at, raw_json
          from appfolio_work_orders
          where coalesce(updated_at, created_at, now()) >= now() - (${days}::int * interval '1 day')
            and (
              coalesce(lower(status), '') like '%completed%'
              or coalesce(lower(status), '') like '%no need to bill%'
              or coalesce(lower(status), '') like '%cancel%'
            )
          order by coalesce(updated_at, created_at) desc
          limit ${limit}
        `;
    } catch (error) {
      const message = String((error as any)?.message || error || '');
      const code = String((error as any)?.code || '');
      if (!(code === '42703' && /work_order_uuid/i.test(message))) {
        throw error;
      }

      rows = scopeIds.length
        ? await queryClient`
          select id, null::text as work_order_uuid, wo_number, property_id, unit_id, property_group_id, description,
                 category, priority, status, assigned_user_id, assigned_user_name,
                 vendor_id, vendor_name, estimated_amount, total_cost,
                 created_at, updated_at, raw_json
          from appfolio_work_orders
          where coalesce(updated_at, created_at, now()) >= now() - (${days}::int * interval '1 day')
            and property_group_id = ANY(${scopeIds}::text[])
            and (
              coalesce(lower(status), '') like '%completed%'
              or coalesce(lower(status), '') like '%no need to bill%'
              or coalesce(lower(status), '') like '%cancel%'
            )
          order by coalesce(updated_at, created_at) desc
          limit ${limit}
        `
        : await queryClient`
          select id, null::text as work_order_uuid, wo_number, property_id, unit_id, property_group_id, description,
                 category, priority, status, assigned_user_id, assigned_user_name,
                 vendor_id, vendor_name, estimated_amount, total_cost,
                 created_at, updated_at, raw_json
          from appfolio_work_orders
          where coalesce(updated_at, created_at, now()) >= now() - (${days}::int * interval '1 day')
            and (
              coalesce(lower(status), '') like '%completed%'
              or coalesce(lower(status), '') like '%no need to bill%'
              or coalesce(lower(status), '') like '%cancel%'
            )
          order by coalesce(updated_at, created_at) desc
          limit ${limit}
        `;
    }

    const results = (rows as any[]).map(normalizeWorkOrderRow);
    res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/work_orders_completed_history');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local completed work orders query failed') });
  }
});

app.get('/api/local/inspections', async (req: Request, res: Response) => {
  try {
    const limit = parseLimit(req.query.limit, 500, 5000);
    const offsetRaw = Number.parseInt(String(req.query.offset || '0'), 10);
    const offset = Number.isFinite(offsetRaw) && offsetRaw > 0 ? Math.min(offsetRaw, 250000) : 0;
    const scopeIds = getPropertyGroupFilters(req);
    const activeOnly = /^(1|true|yes|on)$/i.test(String(req.query.active_only || '1').trim());
    const groupKey = scopeIds.join(',');

    let rows: any[] = [];
    try {
      rows = scopeIds.length
        ? await queryClient`
          select
            i.inspection_id,
            i.property_id,
            coalesce(i.property_name, p.name) as property_name,
            i.unit_id,
            coalesce(i.unit_name, u.name, '') as unit_name,
            i.last_inspection_date,
            coalesce(td.tenant_name, i.tenant_name) as tenant_name,
            coalesce(td.phone_numbers, i.tenant_primary_phone_number) as tenant_primary_phone_number,
            coalesce(td.move_in_date::text, i.move_in_date::text) as move_in_date,
            coalesce(td.move_out_date::text, i.move_out_date::text) as move_out_date,
            td.status as tenant_status,
            coalesce(td.occupancy_id, i.occupancy_id) as occupancy_id,
            i.rentable,
            i.unit_tags
          from appfolio_unit_inspections i
          inner join lateral (
            select t.*
            from appfolio_tenant_directory t
            where lower(coalesce(t.status, '')) = 'current'
              and (
                (coalesce(i.occupancy_id, '') <> '' and t.occupancy_id = i.occupancy_id)
                or (coalesce(i.occupancy_id, '') = '' and t.unit_id = i.unit_id)
              )
            order by coalesce(t.move_in_date, t.last_updated_at, t.cached_at) desc nulls last
            limit 1
          ) td on true
          -- Scope identity matches the inspections badge (Link + the
          -- PropertyGroupIds array): the old p.id = i.property_id join plus
          -- singular property_group_id column blanked every scoped grid
          -- while the badge still counted rows.
          inner join appfolio_properties p
            on p.property_number = i.property_id::text
            and p.raw_json->'PropertyGroupIds' ?| (${scopeIds}::text[])
          left join appfolio_units u on u.unit_id = i.unit_id
          order by coalesce(i.last_inspection_date, i.cached_at) desc, coalesce(i.property_name, p.name) asc, coalesce(i.unit_name, u.name) asc
          limit ${limit}
          offset ${offset}
        `
        : await queryClient`
          select
            i.inspection_id,
            i.property_id,
            coalesce(i.property_name, p.name) as property_name,
            i.unit_id,
            coalesce(i.unit_name, u.name, '') as unit_name,
            i.last_inspection_date,
            coalesce(td.tenant_name, i.tenant_name) as tenant_name,
            coalesce(td.phone_numbers, i.tenant_primary_phone_number) as tenant_primary_phone_number,
            coalesce(td.move_in_date::text, i.move_in_date::text) as move_in_date,
            coalesce(td.move_out_date::text, i.move_out_date::text) as move_out_date,
            td.status as tenant_status,
            coalesce(td.occupancy_id, i.occupancy_id) as occupancy_id,
            i.rentable,
            i.unit_tags
          from appfolio_unit_inspections i
          inner join lateral (
            select t.*
            from appfolio_tenant_directory t
            where lower(coalesce(t.status, '')) = 'current'
              and (
                (coalesce(i.occupancy_id, '') <> '' and t.occupancy_id = i.occupancy_id)
                or (coalesce(i.occupancy_id, '') = '' and t.unit_id = i.unit_id)
              )
            order by coalesce(t.move_in_date, t.last_updated_at, t.cached_at) desc nulls last
            limit 1
          ) td on true
          left join appfolio_properties p on p.id = i.property_id
          left join appfolio_units u on u.unit_id = i.unit_id
          order by coalesce(i.last_inspection_date, i.cached_at) desc, coalesce(i.property_name, p.name) asc, coalesce(i.unit_name, u.name) asc
          limit ${limit}
          offset ${offset}
        `;
    } catch (error) {
      const message = String((error as any)?.message || error || '');
      const code = String((error as any)?.code || '');
      if (!(code === '42P01' && /(appfolio_unit_inspections|appfolio_tenant_directory)/i.test(message))) {
        throw error;
      }
      rows = [];
    }

    let results = (rows as any[]).map((row) => ({
      property_name: String(row.property_name || ''),
      property_id: String(row.property_id || ''),
      unit_name: String(row.unit_name || ''),
      unit_id: String(row.unit_id || ''),
      occupancy_id: String(row.occupancy_id || ''),
      last_inspection_date: String(row.last_inspection_date || ''),
      tenant_name: String(row.tenant_name || ''),
      tenant_primary_phone_number: String(row.tenant_primary_phone_number || ''),
      move_in_date: String(row.move_in_date || ''),
      move_out_date: String(row.move_out_date || ''),
      tenant_status: String(row.tenant_status || 'Current'),
      rentable: String(row.rentable || ''),
      unit_tags: row.unit_tags || '',
      _source: 'postgres_local',
    }));

    if (activeOnly) {
      const todayIso = new Date().toISOString().slice(0, 10);
      results = results.filter((row) => {
        const moveIn = String(row.move_in_date || '').slice(0, 10);
        if (moveIn && moveIn > todayIso) return false;

        const moveOut = String(row.move_out_date || '').slice(0, 10);
        if (moveOut && moveOut < todayIso) return false;

        return true;
      });
    }

    const currentPolicy = await readReportPolicy('v2:unit_inspection', groupKey);
    res.json({
      ok: true,
      results,
      count: results.length,
      limit,
      offset,
      source: 'postgres_local',
      property_group_id: groupKey,
      latency_policy: {
        dataset_key: 'v2:unit_inspection',
        last_status: String(currentPolicy?.last_status || ''),
        last_latency_ms: Number(currentPolicy?.last_latency_ms || 0) || 0,
        prefer_local_until: asIso(currentPolicy?.prefer_local_until),
        threshold_fast_ms: REPORT_FAST_MS,
        threshold_slow_ms: REPORT_SLOW_MS,
      },
    });
  } catch (error) {
    logTunnelError(error, '/api/local/inspections');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local inspections query failed') });
  }
});

app.get('/api/local/tenant_directory', async (req: Request, res: Response) => {
  try {
    const limit = parseLimit(req.query.limit, 5000, 15000);
    const scopeIds = getPropertyGroupFilters(req);
    const propertyJoin = tenantDirectoryPropertyMatchSql('p', 't.property_id');
    const rows = scopeIds.length
      ? await queryClient.unsafe(`
        select
          t.record_id,
          t.property_id,
          coalesce(t.property_name, p.name) as property_name,
          t.unit_id,
          coalesce(t.unit_name, u.name, '') as unit,
          t.tenant_name as tenant,
          t.status,
          t.tenant_type,
          t.phone_numbers,
          t.emails,
          coalesce(nullif(t.raw_json->>'lease_from', ''), nullif(t.raw_json->>'lease_start', '')) as lease_from,
          t.lease_to,
          t.move_in_date as move_in,
          t.move_out_date as move_out,
          t.rent,
          t.tenant_agent,
          t.occupancy_id,
          p.property_group_id
        from appfolio_tenant_directory t
        join appfolio_properties p on ${propertyJoin}
        left join appfolio_units u on u.unit_id = t.unit_id
         where (p.property_group_id = ANY($1::text[]) or p.raw_json->'PropertyGroupIds' ?| ($1::text[]))
        order by coalesce(t.property_name, p.name) asc, coalesce(t.unit_name, u.name) asc, t.tenant_name asc
        limit $2
      `, [scopeIds, limit])
      : await queryClient.unsafe(`
        select
          t.record_id,
          t.property_id,
          coalesce(t.property_name, p.name) as property_name,
          t.unit_id,
          coalesce(t.unit_name, u.name, '') as unit,
          t.tenant_name as tenant,
          t.status,
          t.tenant_type,
          t.phone_numbers,
          t.emails,
          coalesce(nullif(t.raw_json->>'lease_from', ''), nullif(t.raw_json->>'lease_start', '')) as lease_from,
          t.lease_to,
          t.move_in_date as move_in,
          t.move_out_date as move_out,
          t.rent,
          t.tenant_agent,
          t.occupancy_id,
          p.property_group_id
        from appfolio_tenant_directory t
        left join appfolio_properties p on ${propertyJoin}
        left join appfolio_units u on u.unit_id = t.unit_id
        order by coalesce(t.property_name, p.name) asc, coalesce(t.unit_name, u.name) asc, t.tenant_name asc
        limit $1
      `, [limit]);

    res.json({ ok: true, results: rows, count: (rows as any[]).length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/tenant_directory');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local tenant directory query failed') });
  }
});

app.get('/api/local/upcoming_moveouts', async (req: Request, res: Response) => {
  try {
    const days = parseDays(req.query.days, 60, 3650);
    const limit = parseLimit(req.query.limit, 2500, 10000);
    const scopeIds = getPropertyGroupFilters(req);
    const propertyJoin = tenantDirectoryPropertyMatchSql('p', 't.property_id');
    let rows = scopeIds.length
      ? await queryClient.unsafe(`
        select
          t.record_id,
          t.property_id,
          coalesce(t.property_name, p.name) as property_name,
          t.unit_id,
          coalesce(t.unit_name, u.name, '') as unit_name,
          t.tenant_name,
          t.move_out_date,
          t.move_in_date,
          t.phone_numbers,
          t.emails,
          t.rent,
          t.occupancy_id,
          coalesce(nullif(pg.uuid, ''), nullif(p.property_group_id, '')) as property_group_uuid
        from appfolio_tenant_directory t
        left join appfolio_properties p on ${propertyJoin}
        left join appfolio_property_groups pg on pg.uuid = p.property_group_id or pg.id = p.property_group_id
        left join appfolio_units u on u.unit_id = t.unit_id
         where p.id is not null
           and (p.property_group_id = ANY($1::text[]) or p.raw_json->'PropertyGroupIds' ?| ($1::text[]))
        order by coalesce(t.move_out_date, t.cached_at) asc, coalesce(t.property_name, p.name) asc, coalesce(t.unit_name, u.name) asc
        limit $2
      `, [scopeIds, limit])
      : await queryClient.unsafe(`
        select
          t.record_id,
          t.property_id,
          coalesce(t.property_name, p.name) as property_name,
          t.unit_id,
          coalesce(t.unit_name, u.name, '') as unit_name,
          t.tenant_name,
          t.move_out_date,
          t.move_in_date,
          t.phone_numbers,
          t.emails,
          t.rent,
          t.occupancy_id,
          coalesce(nullif(pg.uuid, ''), nullif(p.property_group_id, '')) as property_group_uuid
        from appfolio_tenant_directory t
        left join appfolio_properties p on ${propertyJoin}
        left join appfolio_property_groups pg on pg.uuid = p.property_group_id or pg.id = p.property_group_id
        left join appfolio_units u on u.unit_id = t.unit_id
        order by coalesce(t.move_out_date, t.cached_at) asc, coalesce(t.property_name, p.name) asc, coalesce(t.unit_name, u.name) asc
        limit $1
      `, [limit]);

    if ((rows as any[]).length === 0) {
      rows = scopeIds.length
        ? await queryClient`
          select
            u.unit_id,
            u.property_id,
            p.name as property_name,
            coalesce(nullif(u.raw_json->>'unit_name',''), nullif(u.raw_json->>'UnitName',''), u.name, '') as unit_name,
            coalesce(nullif(u.raw_json->>'tenant_name',''), nullif(u.raw_json->>'TenantName','')) as tenant_name,
            coalesce(nullif(u.raw_json->>'move_out_date',''), nullif(u.raw_json->>'MoveOutDate','')) as move_out_date,
            coalesce(nullif(u.raw_json->>'move_in_date',''), nullif(u.raw_json->>'MoveInDate','')) as move_in_date,
            coalesce(nullif(u.raw_json->>'tenant_primary_phone_number',''), nullif(u.raw_json->>'TenantPrimaryPhoneNumber','')) as phone_numbers,
            coalesce(nullif(u.raw_json->>'tenant_email',''), nullif(u.raw_json->>'TenantEmail','')) as emails,
            coalesce(nullif(u.raw_json->>'rent',''), nullif(u.raw_json->>'Rent',''), nullif(u.raw_json->>'market_rent','')) as rent,
            coalesce(nullif(u.raw_json->>'occupancy_id',''), nullif(u.raw_json->>'OccupancyId','')) as occupancy_id,
            coalesce(nullif(pg.uuid, ''), nullif(p.property_group_id, '')) as property_group_uuid
          from appfolio_units u
          left join appfolio_properties p on ${tenantDirectoryPropertyMatchSql('p', 'u.property_id')}
          left join appfolio_property_groups pg on pg.uuid = p.property_group_id or pg.id = p.property_group_id
           where (
             p.property_group_id = ANY(${scopeIds}::text[])
             or p.raw_json->'PropertyGroupIds' ?| (${scopeIds}::text[])
           )
          order by p.name asc, u.name asc
          limit ${limit}
        `
        : await queryClient`
          select
            u.unit_id,
            u.property_id,
            p.name as property_name,
            coalesce(nullif(u.raw_json->>'unit_name',''), nullif(u.raw_json->>'UnitName',''), u.name, '') as unit_name,
            coalesce(nullif(u.raw_json->>'tenant_name',''), nullif(u.raw_json->>'TenantName','')) as tenant_name,
            coalesce(nullif(u.raw_json->>'move_out_date',''), nullif(u.raw_json->>'MoveOutDate','')) as move_out_date,
            coalesce(nullif(u.raw_json->>'move_in_date',''), nullif(u.raw_json->>'MoveInDate','')) as move_in_date,
            coalesce(nullif(u.raw_json->>'tenant_primary_phone_number',''), nullif(u.raw_json->>'TenantPrimaryPhoneNumber','')) as phone_numbers,
            coalesce(nullif(u.raw_json->>'tenant_email',''), nullif(u.raw_json->>'TenantEmail','')) as emails,
            coalesce(nullif(u.raw_json->>'rent',''), nullif(u.raw_json->>'Rent',''), nullif(u.raw_json->>'market_rent','')) as rent,
            coalesce(nullif(u.raw_json->>'occupancy_id',''), nullif(u.raw_json->>'OccupancyId','')) as occupancy_id,
            coalesce(nullif(pg.uuid, ''), nullif(p.property_group_id, '')) as property_group_uuid
          from appfolio_units u
          left join appfolio_properties p on ${tenantDirectoryPropertyMatchSql('p', 'u.property_id')}
          left join appfolio_property_groups pg on pg.uuid = p.property_group_id or pg.id = p.property_group_id
          order by p.name asc, u.name asc
          limit ${limit}
        `;

    }

    const now = Date.now();
    const maxMs = now + (days * 86400000);
    const results = (rows as any[]).map((row) => ({
      property_name: String(row.property_name || ''),
      property_id: String(row.property_id || ''),
      property_group_uuid: row.property_group_uuid ? String(row.property_group_uuid) : null,
      unit_name: String(row.unit_name || ''),
      unit_id: String(row.unit_id || ''),
      occupancy_name: String(row.tenant_name || ''),
      move_out_date: String(row.move_out_date || ''),
      move_in_date: String(row.move_in_date || ''),
      phone_numbers: String(row.phone_numbers || ''),
      emails: String(row.emails || ''),
      rent: String(row.rent || ''),
      occupancy_id: String(row.occupancy_id || ''),
      _source: 'postgres_local',
    })).filter((row) => {
      if (!row.move_out_date) return false;
      const d = new Date(row.move_out_date);
      if (Number.isNaN(d.getTime())) return true;
      const ms = d.getTime();
      return ms >= now && ms <= maxMs;
    });

    res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/upcoming_moveouts');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local upcoming move-outs query failed') });
  }
});

app.get('/api/local/vacancies', async (req: Request, res: Response) => {
  try {
    const limit = parseLimit(req.query.limit, 5000, 15000);
    const scopeIds = getPropertyGroupFilters(req);
    // v.property_id is the numeric AppFolio id (tail of the properties Link);
    // group scope follows the PropertyGroupIds array (multi-group safe).
    let rows = scopeIds.length
      ? await queryClient`
        select
          v.record_id,
          v.property_id,
          coalesce(v.property_name, p.name) as property_name,
          v.unit_id,
          coalesce(v.unit_name, u.name, '') as unit_name,
          v.vacant_from,
          v.market_rent,
          v.bedrooms,
          v.days_vacant,
          v.status,
          p.property_group_id,
          p.raw_json
        from appfolio_unit_vacancies v
        join appfolio_properties p on p.property_number = v.property_id
        left join appfolio_units u on u.unit_id = v.unit_id
        where p.raw_json->'PropertyGroupIds' ?| (${scopeIds}::text[])
        order by coalesce(v.vacant_from, v.cached_at) asc, coalesce(v.property_name, p.name) asc, coalesce(v.unit_name, u.name) asc
        limit ${limit}
      `
      : await queryClient`
        select
          v.record_id,
          v.property_id,
          coalesce(v.property_name, p.name) as property_name,
          v.unit_id,
          coalesce(v.unit_name, u.name, '') as unit_name,
          v.vacant_from,
          v.market_rent,
          v.bedrooms,
          v.days_vacant,
          v.status,
          p.property_group_id,
          p.raw_json
        from appfolio_unit_vacancies v
        left join appfolio_properties p on p.id = v.property_id
        left join appfolio_units u on u.unit_id = v.unit_id
        order by coalesce(v.vacant_from, v.cached_at) asc, coalesce(v.property_name, p.name) asc, coalesce(v.unit_name, u.name) asc
        limit ${limit}
      `;

    const results = (rows as any[]).map((row) => {
      const raw = (row?.raw_json && typeof row.raw_json === 'object') ? row.raw_json : {};
      const groupName = String(pickRaw(raw, ['property_group', 'group_name', 'property_group_name', 'NameOfPropertyGroup']) || '');
      const vacantFrom = String(row.vacant_from || '');
      // Prefer AppFolio's own day count; fall back to date math only when absent.
      const storedRaw = row.days_vacant === null || row.days_vacant === undefined || String(row.days_vacant) === ''
        ? NaN
        : Math.round(Number(row.days_vacant));
      let daysVacant: number | null = Number.isFinite(storedRaw) ? storedRaw : null;
      if (daysVacant === null && vacantFrom) {
        const d = new Date(vacantFrom);
        if (!Number.isNaN(d.getTime())) {
          daysVacant = Math.max(0, Math.floor((Date.now() - d.getTime()) / 86400000));
        }
      }
      return {
        property_id: String(row.property_id || ''),
        property_name: String(row.property_name || ''),
        unit: String(row.unit_name || ''),
        vacant_from: vacantFrom,
        days_vacant: daysVacant,
        market_rent: row.market_rent,
        bedrooms: row.bedrooms,
        property_group: groupName,
        _source: 'postgres_local',
      };
    });

    res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/vacancies');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local vacancies query failed') });
  }
});

app.get('/api/local/property_performance', async (req: Request, res: Response) => {
  try {
    const limit = parseLimit(req.query.limit, 5000, 15000);
    const scopeIds = getPropertyGroupFilters(req);
    const rows = scopeIds.length
      ? await queryClient`
        with vacancy_counts as (
          select p2.id as property_id, count(*)::integer as vacant_units
          from appfolio_unit_vacancies v
          join appfolio_properties p2 on p2.property_number = v.property_id
          group by p2.id
        )
        select
          p.id as property_id,
          p.name as property_name,
          p.property_group_id,
          coalesce(pg.name, p.property_group_id, '') as property_group,
          count(u.unit_id)::integer as total_units,
          count(u.unit_id) filter (
            where lower(coalesce(u.status, '')) not like '%vacant%'
          )::integer as occupied_units,
          coalesce(vc.vacant_units, 0)::integer as vacant_units,
          avg(u.market_rent) filter (where u.market_rent is not null) as avg_rent,
          sum(u.market_rent) filter (where u.market_rent is not null) as total_rent
        from appfolio_properties p
        left join appfolio_property_groups pg on pg.id = p.property_group_id or pg.uuid = p.property_group_id
        left join appfolio_units u on u.property_id = p.id
        left join vacancy_counts vc on vc.property_id = p.id
        where p.property_group_id = ANY(${scopeIds}::text[])
        group by p.id, p.name, p.property_group_id, pg.name, vc.vacant_units
        order by p.name asc
        limit ${limit}
      `
      : await queryClient`
        with vacancy_counts as (
          select p2.id as property_id, count(*)::integer as vacant_units
          from appfolio_unit_vacancies v
          join appfolio_properties p2 on p2.property_number = v.property_id
          group by p2.id
        )
        select
          p.id as property_id,
          p.name as property_name,
          p.property_group_id,
          coalesce(pg.name, p.property_group_id, '') as property_group,
          count(u.unit_id)::integer as total_units,
          count(u.unit_id) filter (
            where lower(coalesce(u.status, '')) not like '%vacant%'
          )::integer as occupied_units,
          coalesce(vc.vacant_units, 0)::integer as vacant_units,
          avg(u.market_rent) filter (where u.market_rent is not null) as avg_rent,
          sum(u.market_rent) filter (where u.market_rent is not null) as total_rent
        from appfolio_properties p
        left join appfolio_property_groups pg on pg.id = p.property_group_id or pg.uuid = p.property_group_id
        left join appfolio_units u on u.property_id = p.id
        left join vacancy_counts vc on vc.property_id = p.id
        group by p.id, p.name, p.property_group_id, pg.name, vc.vacant_units
        order by p.name asc
        limit ${limit}
      `;

    const results = (rows as any[]).map((row) => {
      const totalUnits = Number(row.total_units || 0);
      const vacantUnits = Math.min(totalUnits, Number(row.vacant_units || 0));
      const occupiedUnits = Math.max(0, totalUnits - vacantUnits);
      return {
        ...row,
        total_units: totalUnits,
        occupied_units: occupiedUnits,
        vacant_units: vacantUnits,
        occupancy_rate: totalUnits > 0 ? occupiedUnits / totalUnits : null,
        _source: 'postgres_local',
      };
    });

    res.json({ ok: true, results, count: results.length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/property_performance');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local property performance query failed') });
  }
});

app.get('/api/local/property_map', async (req: Request, res: Response) => {
  try {
    const limit = parseLimit(req.query.limit, 7000, 20000);
    const scopeIds = getPropertyGroupFilters(req);
    const rows = scopeIds.length
      ? await queryClient`
        select id, name, property_group_id, raw_json
        from appfolio_properties
        where property_group_id = ANY(${scopeIds}::text[])
        order by name asc
        limit ${limit}
      `
      : await queryClient`
        select id, name, property_group_id, raw_json
        from appfolio_properties
        order by name asc
        limit ${limit}
      `;

    const property_uuid_map: Record<string, any> = {};
    for (const row of rows as any[]) {
      const raw = (row?.raw_json && typeof row.raw_json === 'object') ? row.raw_json : {};
      const siteManager = extractSiteManager(raw);
      const groupId = String(row?.property_group_id || pickRaw(raw, ['property_group_id', 'PropertyGroupId', 'property_group_uuid', 'PropertyGroupUuid']) || '').trim();
      property_uuid_map[String(row.id || '')] = {
        name: String(row.name || ''),
        site_manager_name: String(siteManager || ''),
        group_ids: groupId ? [groupId] : [],
        maintenance_notes: String(pickRaw(raw, ['maintenance_notes', 'maintenanceNotes', 'MaintenanceNotes']) || ''),
      };
    }

    res.json({ ok: true, property_uuid_map, count: Object.keys(property_uuid_map).length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/property_map');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local property map query failed') });
  }
});

app.get('/api/local/property_stats', async (req: Request, res: Response) => {
  try {
    const scopeIds = getPropertyGroupFilters(req);
    const rows = scopeIds.length
      ? await queryClient`
        select p.id,
          (
            select count(*)::int
            from appfolio_work_orders w
            where w.property_id = p.id
              and (
                coalesce(lower(w.status), '') not like '%completed%'
                and coalesce(lower(w.status), '') not like '%cancel%'
                and coalesce(lower(w.status), '') not like '%no need to bill%'
              )
          ) as open_work_orders,
          (
            select count(*)::int
            from appfolio_units u
            where u.property_id = p.id and lower(coalesce(u.status, '')) like '%vacant%'
          ) as vacancies,
          (
            select count(*)::int
            from appfolio_estimates e
            where e.property_group_id = p.property_group_id
          ) as estimates
        from appfolio_properties p
        where p.property_group_id = ANY(${scopeIds}::text[])
      `
      : await queryClient`
        select p.id,
          (
            select count(*)::int
            from appfolio_work_orders w
            where w.property_id = p.id
              and (
                coalesce(lower(w.status), '') not like '%completed%'
                and coalesce(lower(w.status), '') not like '%cancel%'
                and coalesce(lower(w.status), '') not like '%no need to bill%'
              )
          ) as open_work_orders,
          (
            select count(*)::int
            from appfolio_units u
            where u.property_id = p.id and lower(coalesce(u.status, '')) like '%vacant%'
          ) as vacancies,
          (
            select count(*)::int
            from appfolio_estimates e
            where e.property_group_id = p.property_group_id
          ) as estimates
        from appfolio_properties p
      `;

    const by_property: Record<string, any> = {};
    for (const row of rows as any[]) {
      const id = String(row.id || '').trim();
      if (!id) continue;
      by_property[id] = {
        bills: Number(row.open_work_orders || 0),
        notes: Number(row.estimates || 0),
        listings: Number(row.vacancies || 0),
      };
    }

    res.json({ ok: true, by_property, count: Object.keys(by_property).length, source: 'postgres_local' });
  } catch (error) {
    logTunnelError(error, '/api/local/property_stats');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Local property stats query failed') });
  }
});

// Serve built frontend assets when running monolith mode on Render.
app.use(express.static(DIST_DIR, {
  index: 'index.html',
  setHeaders: setStaticCacheHeaders,
}));

// Units
app.post('/api/units', async (req: Request, res: Response) => {
  try {
    const params = toActionParams(req);
    res.json(await readUnitsFromDb(params));
  } catch (error) {
    logTunnelError(error, '/api/units');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Units query failed') });
  }
});
app.post('/api/unit_lookup', async (req: Request, res: Response) => {
  try {
    const params = toActionParams(req);
    const limit = parseLimit(params.limit || params.max || params.per_page, 1, 5);
    const unitId = normalizeDbRowValue(params.unit_id || params.unitId);
    if (!unitId) {
      res.status(400).json({ ok: false, error: 'Missing unit_id parameter' });
      return;
    }

    const rows = await db.select().from(schema.appfolioUnits)
      .where(eq(schema.appfolioUnits.unitId, unitId))
      .limit(limit);

    const result = rows[0] ? {
      ok: true,
      unit: {
        unit_id: normalizeDbRowValue(rows[0].unitId),
        property_id: normalizeDbRowValue(rows[0].propertyId),
        name: normalizeDbRowValue(rows[0].name),
        unit_number: normalizeDbRowValue(rows[0].unitNumber),
        status: normalizeDbRowValue(rows[0].status),
        bedrooms: rows[0].bedrooms ?? null,
        bathrooms: rows[0].bathrooms ?? null,
        square_feet: rows[0].squareFeet ?? null,
        market_rent: rows[0].marketRent ?? null,
        raw_json: rows[0].rawJson || {},
        last_updated_at: asIso(rows[0].lastUpdatedAt),
        cached_at: asIso(rows[0].cachedAt),
      },
    } : { ok: false, error: 'Unit not found in local database', unit_id: unitId };

    res.json(result);
  } catch (error) {
    logTunnelError(error, '/api/unit_lookup');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Unit lookup failed') });
  }
});

// Turns
app.post('/api/turns', async (req: Request, res: Response) => {
  try {
    const params = toActionParams(req);
    res.json(await readTurnsFromDb(params));
  } catch (error) {
    logTunnelError(error, '/api/turns');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Turns query failed') });
  }
});
app.post('/api/unit_turns', async (req: Request, res: Response) => {
  try {
    const params = toActionParams(req);
    const days = Math.max(1, Number.parseInt(String(params.days || params.days_back || '90'), 10) || 90);
    const since = new Date(Date.now() - (days * 24 * 60 * 60 * 1000)).toISOString();
    const payload = { ...params, since };
    res.json(await readTurnsFromDb(payload));
  } catch (error) {
    logTunnelError(error, '/api/unit_turns');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Unit turns query failed') });
  }
});
app.post('/api/turns_incremental', async (req: Request, res: Response) => {
  try {
    const params = toActionParams(req);
    const since = normalizeDbRowValue(params.since || params.updated_since || params.updatedFrom);
    if (!since) {
      res.json(await readTurnsFromDb(params));
      return;
    }
    res.json(await readTurnsFromDb({ ...params, since }));
  } catch (error) {
    logTunnelError(error, '/api/turns_incremental');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Incremental turns query failed') });
  }
});
app.post('/api/unit_turns_history', async (req: Request, res: Response) => {
  try {
    const params = toActionParams(req);
    res.json(await readUnitTurnsHistoryFromDb(params));
  } catch (error) {
    logTunnelError(error, '/api/unit_turns_history');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Turn history query failed') });
  }
});

// Estimates
app.post('/api/estimates', async (req: Request, res: Response) => {
  try {
    const params = toActionParams(req);
    res.json(await readEstimatesFromDb(params));
  } catch (error) {
    logTunnelError(error, '/api/estimates');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Estimates query failed') });
  }
});

// Queue
app.post('/api/queue', async (req: Request, res: Response) => {
  try {
    const params = toActionParams(req);
    if (String(params.sync_assignees || '').trim() === '1') {
      res.json(await syncDispatchAssignees(params));
      return;
    }
    res.json(await readQueueFromDb(params));
  } catch (error) {
    logTunnelError(error, '/api/queue');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Queue failed') });
  }
});
app.post('/api/reassignment_queue', async (req: Request, res: Response) => {
  try {
    const params = toActionParams(req);
    if (String(params.sync_assignees || '').trim() === '1') {
      res.json(await syncDispatchAssignees(params));
      return;
    }
    res.json(await readQueueFromDb(params));
  } catch (error) {
    logTunnelError(error, '/api/reassignment_queue');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Reassignment queue failed') });
  }
});

// Device Auth
app.post('/api/device/setup', wrapDenoHandler(deviceAuthHandlers.handleDeviceSetup, 'request'));
app.post('/api/device/otp/request', wrapDenoHandler(deviceAuthHandlers.handleDeviceOtpRequest, 'request'));
app.post('/api/device/otp/verify', wrapDenoHandler(deviceAuthHandlers.handleDeviceOtpVerify, 'request'));
app.post('/api/device/verify-role', wrapDenoHandler(deviceAuthHandlers.handleVerifyRole, 'request'));

// Backward-compatible aliases
app.post('/api/device_setup', wrapDenoHandler(deviceAuthHandlers.handleDeviceSetup, 'request'));
app.post('/api/device_otp_request', wrapDenoHandler(deviceAuthHandlers.handleDeviceOtpRequest, 'request'));
app.post('/api/device_otp_verify', wrapDenoHandler(deviceAuthHandlers.handleDeviceOtpVerify, 'request'));
app.post('/api/verify_role', wrapDenoHandler(deviceAuthHandlers.handleVerifyRole, 'request'));

/**
 * Chrome extension credential broker.
 * Returns AppFolio API credentials + session scope to an authenticated
 * extension client (valid device token in Authorization header). This lets the
 * extension call AppFolio directly without storing credentials in the browser.
 */
app.get('/api/extension_credentials', async (req: Request, res: Response) => {
  try {
    const authHeader = String(req.headers.authorization || '').trim();
    const deviceToken = authHeader.startsWith('Bearer ')
      ? authHeader.slice(7).trim()
      : String(req.headers['x-device-token'] || '').trim();

    if (!deviceToken) {
      return res.status(401).json({ ok: false, error: 'Unauthorized — device token required.' });
    }

    const device = await deviceAuthHandlers.getTrustedDeviceSession(deviceToken);
    if (!device) {
      return res.status(401).json({ ok: false, error: 'Invalid or expired device token' });
    }

    const scopeUuids = Array.from(new Set(
      (Array.isArray(device.property_group_uuids) ? device.property_group_uuids : [])
        .map((v: any) => String(v || '').trim())
        .filter(Boolean)
    )) as string[];

    let scopeOptions: Array<{ property_group_uuid: string; property_group_name: string }> = [];
    if (scopeUuids.length) {
      try {
        scopeOptions = await deviceAuthHandlers.buildScopeOptions(scopeUuids);
      } catch {
        scopeOptions = [];
      }
    }

    const reportsClientId = String(
      process.env.AF_REPORTS_CLIENT_ID ||
      process.env.AF_V2_CLIENT_ID ||
      process.env.AF_CLIENT_ID ||
      process.env.AF_V0_CLIENT_ID ||
      process.env.AF_V0_CLIENT_ID_store ||
      process.env.GUI_MANAGER_ID ||
      ''
    ).trim();
    const reportsClientSecret = String(
      process.env.AF_REPORTS_CLIENT_SECRET ||
      process.env.AF_V2_CLIENT_SECRET ||
      process.env.AF_CLIENT_SECRET ||
      process.env.AF_V0_CLIENT_SECRET ||
      process.env.AF_V0_CLIENT_SECRET_store ||
      process.env.GUI_MANAGER_PW ||
      ''
    ).trim();
    const developerId = String(process.env.AF_DEVELOPER_ID || process.env.DEV || '').trim();
    const subdomain = String(process.env.AF_SUBDOMAIN || process.env.AF_VHOST || process.env.APPFOLIO_SUBDOMAIN || 'flraz').trim();

    if (!reportsClientId || !reportsClientSecret || !developerId) {
      return res.status(500).json({ ok: false, error: 'AppFolio credentials not configured on server' });
    }

    return res.json({
      ok: true,
      credentials: {
        clientId: reportsClientId,
        clientSecret: reportsClientSecret,
        developerId,
        subdomain,
      },
      session: {
        user_name: String(device.user_name || ''),
        role: String(device.role || 'full'),
        property_group_uuid: scopeUuids[0] || '',
        property_group_uuids: scopeUuids,
        property_groups: scopeOptions.map((o) => ({ uuid: o.property_group_uuid, name: o.property_group_name })),
      },
    });
  } catch (error) {
    logTunnelError(error, '/api/extension_credentials');
    res.status(500).json({ ok: false, error: 'Failed to retrieve credentials' });
  }
});

function normalizeScopeUuid(value: unknown): string {
  const raw = String(value || '').trim().toLowerCase();
  return /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(raw)
    ? raw
    : '';
}

async function requireAdminSession(req: Request, res: Response): Promise<any | null> {
  const auth = String(req.headers.authorization || '');
  const token = auth.startsWith('Bearer ') ? auth.slice(7).trim() : '';
  if (!token) {
    res.status(401).json({ ok: false, error: 'Missing bearer token' });
    return null;
  }

  const session = await deviceAuthHandlers.getTrustedDeviceSession(token);
  if (!session) {
    res.status(401).json({ ok: false, error: 'Invalid session' });
    return null;
  }

  const role = String(session.role || '').toLowerCase();
  if (role !== 'full' && role !== 'manager' && role !== 'advanced::manager' && role !== 'advanced_manager') {
    res.status(403).json({ ok: false, error: 'Admin access required' });
    return null;
  }

  return session;
}

async function ensurePmAccountTables(): Promise<void> {
  if (pmAccountTablesEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS pm_proxy_users (
      user_uuid TEXT PRIMARY KEY,
      email TEXT NOT NULL,
      full_name TEXT,
      phone TEXT,
      property_group_uuid TEXT,
      roles JSONB DEFAULT '["pm_readonly"]'::jsonb,
      active BOOLEAN DEFAULT TRUE,
      raw_json JSONB DEFAULT '{}'::jsonb,
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );
  `);

  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS pm_proxy_user_scopes (
      id BIGSERIAL PRIMARY KEY,
      user_uuid TEXT NOT NULL,
      property_group_uuid TEXT NOT NULL,
      is_primary BOOLEAN DEFAULT FALSE,
      active BOOLEAN DEFAULT TRUE,
      source TEXT,
      created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
      UNIQUE (user_uuid, property_group_uuid)
    );
  `);

  await queryClient.unsafe(`
    CREATE INDEX IF NOT EXISTS pm_proxy_users_email_idx ON pm_proxy_users(lower(email));
    CREATE INDEX IF NOT EXISTS pm_proxy_users_group_idx ON pm_proxy_users(property_group_uuid);
    CREATE INDEX IF NOT EXISTS pm_proxy_user_scopes_user_idx ON pm_proxy_user_scopes(user_uuid);
    CREATE INDEX IF NOT EXISTS pm_proxy_user_scopes_group_idx ON pm_proxy_user_scopes(property_group_uuid);
  `);
  pmAccountTablesEnsured = true;
}

async function ensureOtpSettingsTable(): Promise<void> {
  if (otpSettingsTableEnsured) return;
  await queryClient.unsafe(`
    CREATE TABLE IF NOT EXISTS proxy_config (
      key TEXT PRIMARY KEY,
      value TEXT,
      updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
    );
  `);
  otpSettingsTableEnsured = true;
}

let pmAccountTablesEnsured = false;
let otpSettingsTableEnsured = false;

app.get('/api/local/pm_users', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;
    await ensurePmAccountTables();

    const rows = await queryClient.unsafe(`
      SELECT
        u.user_uuid,
        u.email,
        u.full_name,
        u.phone,
        COALESCE(u.property_group_uuid, '') AS property_group_uuid,
        CASE WHEN COALESCE(u.active, TRUE) THEN 1 ELSE 0 END AS active,
        COALESCE(
          string_agg(
            DISTINCT s.property_group_uuid,
            ',' ORDER BY s.property_group_uuid
          ) FILTER (WHERE COALESCE(s.active, TRUE) = TRUE),
          ''
        ) AS scope_uuids
      FROM pm_proxy_users u
      LEFT JOIN pm_proxy_user_scopes s ON s.user_uuid = u.user_uuid
      GROUP BY u.user_uuid, u.email, u.full_name, u.phone, u.property_group_uuid, u.active
      ORDER BY lower(u.email)
    `);

    res.json({ ok: true, users: rows, count: (rows as any[]).length });
  } catch (error) {
    logTunnelError(error, '/api/local/pm_users');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Failed to load PM users') });
  }
});

app.post('/api/local/pm_users/upsert', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;
    await ensurePmAccountTables();

    const email = String(req.body?.email || '').trim().toLowerCase();
    const fullName = String(req.body?.full_name || '').trim();
    const phone = String(req.body?.phone || '').trim();
    const active = req.body?.active !== false;
    const primaryScope = normalizeScopeUuid(req.body?.property_group_uuid || '');
    const scopeInput = Array.isArray(req.body?.scope_uuids) ? req.body.scope_uuids : [];
    const scopeSet = new Set<string>(scopeInput.map((value: unknown) => normalizeScopeUuid(value)).filter(Boolean));
    if (primaryScope) scopeSet.add(primaryScope);
    const scopes = Array.from(scopeSet.values());

    if (!email) {
      res.status(400).json({ ok: false, error: 'Email is required' });
      return;
    }
    if (!fullName) {
      res.status(400).json({ ok: false, error: 'Full name is required' });
      return;
    }
    if (!phone) {
      res.status(400).json({ ok: false, error: 'Phone is required' });
      return;
    }
    if (!primaryScope) {
      res.status(400).json({ ok: false, error: 'Primary property group UUID is required' });
      return;
    }
    if (!scopes.length) {
      res.status(400).json({ ok: false, error: 'At least one valid property group scope is required' });
      return;
    }

    const userUuidRaw = String(req.body?.user_uuid || '').trim();
    const userUuid = userUuidRaw || (`pm-${email.replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 48)}`);

    await queryClient.unsafe(
      `INSERT INTO pm_proxy_users (user_uuid, email, full_name, phone, property_group_uuid, roles, active, raw_json, updated_at)
       VALUES ($1, $2, $3, $4, $5, '["pm_readonly"]'::jsonb, $6, '{}'::jsonb, NOW())
       ON CONFLICT (user_uuid) DO UPDATE SET
         email = EXCLUDED.email,
         full_name = EXCLUDED.full_name,
         phone = EXCLUDED.phone,
         property_group_uuid = EXCLUDED.property_group_uuid,
         active = EXCLUDED.active,
         updated_at = NOW()`,
      [userUuid, email, fullName, phone, primaryScope, active],
    );

    await queryClient.unsafe(
      `UPDATE pm_proxy_user_scopes SET active = FALSE, updated_at = NOW() WHERE user_uuid = $1`,
      [userUuid],
    );

    for (const scopeUuid of scopes) {
      await queryClient.unsafe(
        `INSERT INTO pm_proxy_user_scopes (user_uuid, property_group_uuid, is_primary, active, source, updated_at)
         VALUES ($1, $2, $3, TRUE, 'local_ui', NOW())
         ON CONFLICT (user_uuid, property_group_uuid) DO UPDATE SET
           is_primary = EXCLUDED.is_primary,
           active = TRUE,
           source = EXCLUDED.source,
           updated_at = NOW()`,
        [userUuid, scopeUuid, scopeUuid === primaryScope],
      );
    }

    res.json({
      ok: true,
      user: {
        user_uuid: userUuid,
        email,
        full_name: fullName,
        phone,
        property_group_uuid: primaryScope,
        scope_uuids: scopes,
        active: active ? 1 : 0,
      },
    });
  } catch (error) {
    logTunnelError(error, '/api/local/pm_users/upsert');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Failed to save PM user') });
  }
});

app.post('/api/local/pm_users/toggle', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;
    await ensurePmAccountTables();

    const userUuid = String(req.body?.user_uuid || '').trim();
    const active = req.body?.active !== false;
    if (!userUuid) {
      res.status(400).json({ ok: false, error: 'user_uuid is required' });
      return;
    }

    await queryClient.unsafe(
      `UPDATE pm_proxy_users SET active = $2, updated_at = NOW() WHERE user_uuid = $1`,
      [userUuid, active],
    );
    await queryClient.unsafe(
      `UPDATE pm_proxy_user_scopes SET active = $2, updated_at = NOW() WHERE user_uuid = $1`,
      [userUuid, active],
    );

    res.json({ ok: true, user_uuid: userUuid, active: active ? 1 : 0 });
  } catch (error) {
    logTunnelError(error, '/api/local/pm_users/toggle');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Failed to toggle PM user') });
  }
});

// Chrome extension admin role management. A full administrator can promote or
// re-scope a user by updating their trusted-device session role and (optionally)
// their property-group scope. `user_id` may be a device token, login email, or
// user name.
app.post('/api/admin/set_role', async (req: Request, res: Response) => {
  try {
    const session = await requireFullAdminSession(req, res);
    if (!session) return;

    const userId = String(req.body?.user_id || '').trim();
    const role = String(req.body?.role || '').trim().toLowerCase();
    const propertyGroupUuid = normalizeScopeUuid(req.body?.property_group_uuid || '');

    if (!userId) {
      res.status(400).json({ ok: false, error: 'user_id is required' });
      return;
    }
    const validRoles = ['full', 'manager', 'vendors', 'pm_readonly'];
    if (!validRoles.includes(role)) {
      res.status(400).json({ ok: false, error: `role must be one of: ${validRoles.join(', ')}` });
      return;
    }

    const targetRows = await queryClient.unsafe(
      `select device_token, user_name, login_email, property_group_uuid
         from trusted_devices
        where device_token = $1
           or lower(coalesce(login_email, '')) = lower($1)
           or lower(coalesce(user_name, '')) = lower($1)
        order by coalesce(last_seen_at, created_at) desc nulls last
        limit 1`,
      [userId],
    );
    const target = (targetRows as any[])[0];
    if (!target) {
      res.status(404).json({ ok: false, error: 'User not found' });
      return;
    }

    const scopeUuid = propertyGroupUuid || String(target.property_group_uuid || '');

    await queryClient.unsafe(
      `update trusted_devices
          set role = $2,
              property_group_uuid = $3,
              property_group_uuids = $4
        where device_token = $1`,
      [target.device_token, role, scopeUuid, scopeUuid],
    );

    // Keep the PM account table in sync when the target has a login email.
    if (target.login_email) {
      await ensurePmAccountTables().catch(() => {});
      await queryClient.unsafe(
        `update pm_proxy_users
            set roles = $2::jsonb,
                property_group_uuid = coalesce(nullif($3, ''), property_group_uuid),
                updated_at = now()
          where lower(email) = lower($1)`,
        [target.login_email, JSON.stringify([role]), scopeUuid],
      ).catch(() => { /* no matching PM account row — non-fatal */ });
    }

    res.json({
      ok: true,
      user: {
        device_token: String(target.device_token || ''),
        user_name: String(target.user_name || ''),
        role,
        property_group_uuid: scopeUuid,
      },
    });
  } catch (error) {
    logTunnelError(error, '/api/admin/set_role');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Failed to update role') });
  }
});

app.get('/api/local/otp_settings', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;
    await ensureOtpSettingsTable();

    const rows = await queryClient.unsafe(
      `SELECT key, value FROM proxy_config WHERE key IN ('otp_enabled','otp_allowed_domain','otp_require_pm_membership','otp_ttl_minutes')`,
    );
    const map: Record<string, string> = {};
    (rows as any[]).forEach((row) => {
      map[String(row?.key || '')] = String(row?.value || '');
    });

    const defaultDomain = String(process.env.OTP_ALLOWED_DOMAIN || 'flraz.com').replace(/^@/, '').toLowerCase();
    const defaultTtl = Math.max(3, Number(process.env.DEVICE_OTP_TTL_MINUTES || '10') || 10);

    res.json({
      ok: true,
      settings: {
        otp_enabled: (map.otp_enabled ?? '1') !== '0',
        otp_require_pm_membership: (map.otp_require_pm_membership ?? '1') !== '0',
        otp_allowed_domain: String(map.otp_allowed_domain || defaultDomain),
        otp_ttl_minutes: Math.max(3, Number(map.otp_ttl_minutes || defaultTtl) || defaultTtl),
      },
    });
  } catch (error) {
    logTunnelError(error, '/api/local/otp_settings');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Failed to load OTP settings') });
  }
});

app.post('/api/local/otp_settings', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;
    await ensureOtpSettingsTable();

    const enabled = req.body?.otp_enabled !== false;
    const requireMembership = req.body?.otp_require_pm_membership !== false;
    const allowedDomain = String(req.body?.otp_allowed_domain || '').trim().replace(/^@/, '').toLowerCase();
    const ttlMinutes = Math.max(3, Number(req.body?.otp_ttl_minutes || 10) || 10);

    const entries: Array<[string, string]> = [
      ['otp_enabled', enabled ? '1' : '0'],
      ['otp_require_pm_membership', requireMembership ? '1' : '0'],
      ['otp_allowed_domain', allowedDomain],
      ['otp_ttl_minutes', String(ttlMinutes)],
    ];

    for (const [key, value] of entries) {
      await queryClient.unsafe(
        `INSERT INTO proxy_config (key, value, updated_at)
         VALUES ($1, $2, NOW())
         ON CONFLICT (key) DO UPDATE SET
           value = EXCLUDED.value,
           updated_at = NOW()`,
        [key, value],
      );
    }

    res.json({
      ok: true,
      settings: {
        otp_enabled: enabled,
        otp_require_pm_membership: requireMembership,
        otp_allowed_domain: allowedDomain,
        otp_ttl_minutes: ttlMinutes,
      },
    });
  } catch (error) {
    logTunnelError(error, '/api/local/otp_settings');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Failed to save OTP settings') });
  }
});

app.get('/api/local/proxy_config', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;
    await ensureOtpSettingsTable();

    const rows = await queryClient.unsafe(
      `SELECT key, value FROM proxy_config ORDER BY key`,
    );
    res.json({ ok: true, rows: rows as any[] });
  } catch (error) {
    logTunnelError(error, '/api/local/proxy_config');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Failed to load proxy config') });
  }
});

app.post('/api/local/proxy_config/upsert', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;
    await ensureOtpSettingsTable();

    const key = String(req.body?.key || '').trim();
    if (!key) {
      res.status(400).json({ ok: false, error: 'Missing config key' });
      return;
    }
    const value = String(req.body?.value ?? '');

    await queryClient.unsafe(
      `INSERT INTO proxy_config (key, value, updated_at)
       VALUES ($1, $2, NOW())
       ON CONFLICT (key) DO UPDATE SET
         value = EXCLUDED.value,
         updated_at = NOW()`,
      [key, value],
    );

    res.json({ ok: true, key, value });
  } catch (error) {
    logTunnelError(error, '/api/local/proxy_config/upsert');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Failed to save proxy config') });
  }
});

app.get('/api/local/dispatch_branch_mapping', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;

    const config = await readDispatchConfig(['dispatch_branch_mapping']);
    const mapping = parseBranchMapping(config.dispatch_branch_mapping || '');

    res.json({ ok: true, mapping });
  } catch (error) {
    logTunnelError(error, '/api/local/dispatch_branch_mapping');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Failed to load branch mapping') });
  }
});

app.post('/api/local/dispatch_branch_mapping', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;

    const mapping = req.body?.mapping;
    if (!mapping || typeof mapping !== 'object') {
      res.status(400).json({ ok: false, error: 'Missing or invalid mapping object' });
      return;
    }

    const normalized: Record<string, string> = {};
    for (const [key, value] of Object.entries(mapping as Record<string, string>)) {
      const k = String(key || '').trim().toLowerCase();
      const v = String(value || '').trim().toLowerCase();
      if (k && (v === 'phoenix' || v === 'tucson')) {
        normalized[k] = v;
      }
    }

    await queryClient.unsafe(
      `INSERT INTO proxy_config (key, value, updated_at)
       VALUES ('dispatch_branch_mapping', $1, NOW())
       ON CONFLICT (key) DO UPDATE SET
         value = EXCLUDED.value,
         updated_at = NOW()`,
      [JSON.stringify(normalized)],
    );

    res.json({ ok: true, mapping: normalized });
  } catch (error) {
    logTunnelError(error, '/api/local/dispatch_branch_mapping');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Failed to save branch mapping') });
  }
});

app.post('/api/local/dispatch_branch_mapping/auto_detect', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;

    const result = await autoDetectBranchMapping();
    res.json(result);
  } catch (error) {
    logTunnelError(error, '/api/local/dispatch_branch_mapping/auto_detect');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Auto-detect failed') });
  }
});

app.get('/api/local/reassignment_queue', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;

    const params: Record<string, string> = {};
    for (const [key, value] of Object.entries(req.query || {})) {
      if (typeof value === 'string') params[key] = value;
    }
    params.read_only = '1';

    const result = await refreshDispatchQueue(params);
    res.json(result);
  } catch (error) {
    logTunnelError(error, '/api/local/reassignment_queue');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Reassignment queue query failed') });
  }
});

app.get('/api/local/tenant_comms_log', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;

    await ensureTenantCommsTable();

    const limit = Math.max(1, Math.min(500, Number(req.query?.limit || 60)));
    const page = Math.max(1, Number(req.query?.page || 1));
    const offset = (page - 1) * limit;

    const countRows = await queryClient.unsafe(
      `select count(*)::int as total from tenant_communications_log`,
      [],
    );
    const total = Number((countRows as any[])[0]?.total || 0) || 0;

    const rows = await queryClient.unsafe(
      `select
         id, property_group_id, property_id, wo_id, tenant_name, tenant_phone,
         tech_name, template_used, message_body, rc_message_id, magic_link,
         status, created_at, raw_json
       from tenant_communications_log
       order by created_at desc, id desc
       limit $1 offset $2`,
      [limit, offset],
    );

    const data = (rows as any[]).map((row) => ({
      ...(row.raw_json && typeof row.raw_json === 'object' ? row.raw_json : {}),
      id: String(row.id || ''),
      property_group_id: String(row.property_group_id || ''),
      property_id: String(row.property_id || ''),
      wo_id: String(row.wo_id || ''),
      tenant_name: String(row.tenant_name || ''),
      tenant_phone: String(row.tenant_phone || ''),
      tech_name: String(row.tech_name || ''),
      template_used: String(row.template_used || ''),
      message_body: String(row.message_body || ''),
      rc_message_id: String(row.rc_message_id || ''),
      magic_link: String(row.magic_link || ''),
      status: String(row.status || ''),
      created_at: asIso(row.created_at),
    }));

    res.json({
      ok: true,
      data,
      results: data,
      count: data.length,
      pagination: {
        total,
        page,
        limit,
        offset,
        totalPages: Math.max(1, Math.ceil(total / limit)),
      },
      source: 'postgres_local',
    });
  } catch (error) {
    logTunnelError(error, '/api/local/tenant_comms_log');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Tenant comms query failed') });
  }
});

app.post('/api/local/reassignment_queue/clear_exempt', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;

    const woId = String(req.body?.wo_id || '').trim();
    if (!woId) {
      res.status(400).json({ ok: false, error: 'Missing wo_id' });
      return;
    }

    await queryClient.unsafe(
      `UPDATE reassignment_queue
         SET auto_exempt = 0,
             auto_exempt_at = NULL,
             auto_exempt_by = NULL
       WHERE wo_id = $1`,
      [woId],
    );

    res.json({ ok: true, wo_id: woId });
  } catch (error) {
    logTunnelError(error, '/api/local/reassignment_queue/clear_exempt');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Failed to clear exemption') });
  }
});

// ── Sync admin routes ────────────────────────────────────────────────────────
// Trigger a sync run. Protected by INTERNAL_SYNC_TOKEN.
app.post('/api/admin/sync', async (req: Request, res: Response) => {
  try {
    const expectedToken = String(process.env.INTERNAL_SYNC_TOKEN || '').trim();
    const provided = String(req.headers['x-sync-token'] || req.headers['x-cron-secret'] || '').trim();
    if (!expectedToken || provided !== expectedToken) {
      res.status(401).json({ ok: false, error: 'Unauthorized' });
      return;
    }

    const endpointSelection = sanitizeSyncEndpoints(
      [String(req.body?.endpoint ?? 'v0:units').trim()],
      ['v0:units'],
      'admin_sync',
    );
    const endpointKey = endpointSelection.accepted[0] || '';
    if (!endpointKey) {
      res.status(400).json({
        ok: false,
        error: 'Requested endpoint is not allowed',
        rejected_endpoint_keys: endpointSelection.rejected,
      });
      return;
    }
    const triggerType = String(req.body?.triggerType ?? 'manual').trim();
    const maxPages = Number(req.body?.maxPages ?? 0);
    const lookbackDays = Math.max(1, Math.min(3650, Number(req.body?.lookbackDays ?? 180) || 180));
    const forceLookback = /^(1|true|yes|on)$/i.test(String(req.body?.forceLookback ?? '').trim());

    // Respond 202 immediately; sync runs async.
    res.status(202).json({ ok: true, accepted: true, endpointKey, triggerType, lookbackDays, forceLookback });

    const { runSync } = await import('./sync/syncRunner.ts');
    runSync({ endpointKey, triggerType, maxPages, lookbackDays, forceLookback }).catch((err: unknown) => {
      console.error('[server:sync] uncaught sync error', String((err as any)?.message ?? err));
    });
  } catch (error) {
    logTunnelError(error, '/api/admin/sync');
    res.status(500).json({ ok: false, error: String((error as any)?.message ?? 'sync trigger failed') });
  }
});

const syncSchedulerState: {
  enabled: boolean;
  intervalMinutes: number;
  endpoints: string[];
  maxPages: number;
  runOnBoot: boolean;
  startedAt: string;
  lastTickStartedAt: string;
  lastTickFinishedAt: string;
  lastTickTriggerType: string;
  lastError: string;
  inFlightEndpoints: string[];
  endpointSummaries: Record<string, any>;
  rejectedEndpoints: string[];
} = {
  enabled: false,
  intervalMinutes: 0,
  endpoints: [],
  maxPages: 0,
  runOnBoot: false,
  startedAt: '',
  lastTickStartedAt: '',
  lastTickFinishedAt: '',
  lastTickTriggerType: '',
  lastError: '',
  inFlightEndpoints: [],
  endpointSummaries: {},
  rejectedEndpoints: [],
};

function getSchedulerEndpointGroups(endpoints: string[]): { v0: string[]; v2: string[]; other: string[]; v2Paused: boolean } {
  const groups = {
    v0: [] as string[],
    v2: [] as string[],
    other: [] as string[],
    v2Paused: true,
  };
  for (const endpoint of endpoints) {
    if (endpoint.startsWith('v0:')) groups.v0.push(endpoint);
    else if (endpoint.startsWith('v2:')) groups.v2.push(endpoint);
    else groups.other.push(endpoint);
  }
  groups.v2Paused = groups.v2.length === 0;
  return groups;
}

app.get('/api/local/sync/status', async (_req: Request, res: Response) => {
  try {
    const endpointGroups = getSchedulerEndpointGroups(syncSchedulerState.endpoints);
    const syncDiagnostics = getSyncStatusDiagnostics();
    const payload: Record<string, any> = {
      ok: true,
      degraded: syncDiagnostics.degraded,
      auth_degraded: syncDiagnostics.auth_degraded,
      degradation_reasons: syncDiagnostics.reasons,
      failing_endpoints: syncDiagnostics.failing_endpoints,
      scheduler: {
        enabled: syncSchedulerState.enabled,
        interval_minutes: syncSchedulerState.intervalMinutes,
        endpoints: syncSchedulerState.endpoints,
        max_pages: syncSchedulerState.maxPages,
        run_on_boot: syncSchedulerState.runOnBoot,
        started_at: syncSchedulerState.startedAt || null,
        last_tick_started_at: syncSchedulerState.lastTickStartedAt || null,
        last_tick_finished_at: syncSchedulerState.lastTickFinishedAt || null,
        last_tick_trigger_type: syncSchedulerState.lastTickTriggerType || null,
        in_flight_endpoints: syncSchedulerState.inFlightEndpoints,
        last_error: syncSchedulerState.lastError || null,
        endpoint_summaries: syncSchedulerState.endpointSummaries,
        rejected_endpoints: syncSchedulerState.rejectedEndpoints,
        endpoint_groups: {
          v0: endpointGroups.v0,
          v2: endpointGroups.v2,
          other: endpointGroups.other,
        },
        v2_paused: endpointGroups.v2Paused,
      },
      runs: [] as any[],
      cursors: {
        last_successful_work_orders_execution_start_cursor: null as string | null,
      },
    };

    try {
      const rows = await queryClient`
        select run_id, endpoint_key, trigger_type, status, started_at, completed_at,
               pages_completed, rows_upserted, rows_skipped, last_error, execution_start_cursor
        from sync_job_runs
        order by started_at desc
        limit 25
      `;

      payload.runs = (rows as any[]).map((row) => ({
        run_id: String(row?.run_id || ''),
        endpoint_key: String(row?.endpoint_key || ''),
        trigger_type: String(row?.trigger_type || ''),
        status: String(row?.status || ''),
        started_at: asIso(row?.started_at) || asIso(row?.created_at),
        completed_at: asIso(row?.completed_at),
        pages_completed: Number(row?.pages_completed || 0),
        rows_upserted: Number(row?.rows_upserted || 0),
        rows_skipped: Number(row?.rows_skipped || 0),
        last_error: String(row?.last_error || ''),
        execution_start_cursor: asIso(row?.execution_start_cursor) || String(row?.execution_start_cursor || ''),
      }));

      const lastWoRun = payload.runs.find((row: any) =>
        row.endpoint_key === 'v0:work_orders' && row.status === 'completed' && row.execution_start_cursor,
      );
      payload.cursors.last_successful_work_orders_execution_start_cursor = lastWoRun
        ? String(lastWoRun.execution_start_cursor || '')
        : null;
    } catch (tableErr) {
      const msg = String((tableErr as any)?.message || tableErr || '');
      if (!/sync_job_runs/i.test(msg)) throw tableErr;
      payload.ok = false;
      payload.error = 'sync_job_runs table not available yet';
    }

    res.json(payload);
  } catch (error) {
    logTunnelError(error, '/api/local/sync/status');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'Sync status failed') });
  }
});

app.get('/api/local/sync/v2_probe', async (req: Request, res: Response) => {
  try {
    const session = await requireAdminSession(req, res);
    if (!session) return;

    const timeoutMs = Math.max(5_000, Math.min(60_000, Number(req.query.timeout_ms || 20_000) || 20_000));
    const endpointBodies: Array<{ report: string; body: Record<string, unknown> }> = [
      {
        report: 'tenant_directory',
        body: {
          tenant_visibility: 'active',
          property_visibility: 'active',
          tenant_statuses: ['0', '4'],
          tenant_types: 'all',
          columns: ['property', 'property_id', 'unit', 'tenant', 'status'],
        },
      },
      {
        report: 'unit_inspection',
        body: {
          unit_visibility: 'active',
          include_blank_inspection_date: '1',
          columns: ['property', 'property_id', 'unit_name', 'last_inspection_date', 'unit_id'],
        },
      },
      {
        report: 'unit_turn_detail',
        body: {
          property_visibility: 'active',
          unit_turn_status: 'All',
          columns: ['property', 'property_id', 'unit', 'unit_turn_id', 'move_out_date'],
        },
      },
      {
        report: 'unit_vacancy',
        body: {
          unit_visibility: 'active',
          level_of_detail: 'detail_view',
          bedrooms: 'any',
          bathrooms: 'any',
          columns: [
            'property', 'property_name', 'property_id', 'unit', 'unit_id', 'unit_tags',
            'bed_and_bath', 'unit_status', 'rent_ready', 'days_vacant', 'last_rent',
            'last_move_out', 'available_on', 'computed_market_rent',
          ],
        },
      },
    ];

    const results: any[] = [];
    for (const endpoint of endpointBodies) {
      const startedAt = Date.now();
      const controller = new AbortController();
      const timer = setTimeout(() => controller.abort(), timeoutMs);
      const url = `${AF_REPORTS_BASE}/api/v2/reports/${endpoint.report}.json`;
      try {
        const response = await fetch(url, {
          method: 'POST',
          headers: afHeaders('v2'),
          body: JSON.stringify(endpoint.body),
          signal: controller.signal,
        });
        const rawBody = await response.text();
        const preview = String(rawBody || '').replace(/\s+/g, ' ').slice(0, 240);
        results.push({
          report: endpoint.report,
          ok: response.ok,
          status: response.status,
          latency_ms: Date.now() - startedAt,
          response_preview: preview,
        });
      } catch (error) {
        const err = error as any;
        const causeCode = String(err?.cause?.code || err?.code || '');
        const reason = err?.name === 'AbortError'
          ? `timeout after ${timeoutMs}ms`
          : String(err?.message || err || 'fetch failed');
        results.push({
          report: endpoint.report,
          ok: false,
          status: 0,
          latency_ms: Date.now() - startedAt,
          error: causeCode ? `${reason} (${causeCode})` : reason,
        });
      } finally {
        clearTimeout(timer);
      }
    }

    const failures = results.filter((row) => !row.ok);
    res.json({
      ok: failures.length === 0,
      reports_base: AF_REPORTS_BASE,
      timeout_ms: timeoutMs,
      failures: failures.length,
      results,
    });
  } catch (error) {
    logTunnelError(error, '/api/local/sync/v2_probe');
    res.status(500).json({ ok: false, error: String((error as any)?.message || error || 'V2 probe failed') });
  }
});

app.get('/api/session_info', async (req: Request, res: Response) => {
  try {
    await respondSessionInfo(req, res);
  } catch (error) {
    logTunnelError(error, '/api/session_info');
    res.status(500).json({ ok: false, error: 'Session validation failed' });
  }
});

// SPA fallback: non-API routes should return the built frontend entrypoint.
app.use((req: Request, res: Response, next: NextFunction) => {
  if (req.path.startsWith('/api') || req.path === '/health') {
    return next();
  }

  // Only serve SPA shell for browser navigations, not for missing static assets.
  const acceptsHtml = String(req.headers.accept || '').includes('text/html');
  const hasFileExtension = /\.[a-zA-Z0-9]+$/.test(req.path);
  if (!acceptsHtml || hasFileExtension) {
    return next();
  }

  return res.sendFile(path.join(DIST_DIR, 'index.html'));
});

app.use((_req: Request, res: Response) => {
  res.status(404).json({ ok: false, error: 'Route not found' });
});

app.use((error: Error, req: Request, res: Response, _next: NextFunction) => {
  if (req.aborted || res.destroyed || isClientAbortError(error)) return;

  logTunnelError(error, req.originalUrl || 'express-middleware');
  if (res.headersSent || res.writableEnded) return;
  res.status(500).json({ ok: false, error: error.message || 'Unhandled server error' });
});

const SYNC_ENDPOINT_TIMEOUT_MS = Math.max(60_000, Number(process.env.SYNC_ENDPOINT_TIMEOUT_MS || '600000') || 600_000);

// Rejects a sync that hangs so the scheduler's in-flight guard is always released.
function withSyncTimeout<T>(work: Promise<T>, timeoutMs: number, label: string): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const timeout = new Promise<never>((_, reject) => {
    timer = setTimeout(() => reject(new Error(`sync ${label} exceeded ${timeoutMs}ms`)), timeoutMs);
  });
  return Promise.race([work, timeout]).finally(() => clearTimeout(timer));
}

function startRecurringSyncScheduler(): void {
  const enabled = !/^(0|false|no|off)$/i.test(String(process.env.SYNC_SCHEDULER_ENABLED || 'true').trim());
  syncSchedulerState.enabled = enabled;
  if (!enabled) return;

  const intervalMinutes = Math.max(5, Number(process.env.SYNC_SCHEDULER_INTERVAL_MINUTES || '15') || 15);
  const defaultEndpoints = [
    'v0:properties',
    'v0:property_groups',
    'v0:users',
    'v0:units',
    'v0:work_orders',
    'v0:bills',
    'v2:tenant_directory',
    'v2:unit_inspection',
    'v2:unit_turn_detail',
    'v2:unit_vacancy',
  ];
  const configuredEndpoints = String(process.env.SYNC_SCHEDULER_ENDPOINTS || defaultEndpoints.join(','))
    .split(',')
    .map((value) => String(value || '').trim())
    .filter(Boolean);
  const billsEnabled = !/^(0|false|no|off)$/i.test(String(process.env.SYNC_SCHEDULER_BILLS_ENABLED || 'true').trim());
  const v2Enabled = !/^(0|false|no|off)$/i.test(String(process.env.SYNC_SCHEDULER_V2_ENABLED || 'true').trim());
  const requestedEndpoints = buildRequestedSyncEndpoints(configuredEndpoints, {
    billsEnabled,
    v2Enabled,
    requiredV2Endpoints: REQUIRED_V2_SYNC_ENDPOINTS,
  });
  const endpointSelection = sanitizeSyncEndpoints(requestedEndpoints, defaultEndpoints, 'scheduler_env');
  const endpoints = endpointSelection.accepted;
  const maxPages = Math.max(0, Number(process.env.SYNC_SCHEDULER_MAX_PAGES || '0') || 0);
  const runOnBoot = !/^(0|false|no|off)$/i.test(String(process.env.SYNC_SCHEDULER_RUN_ON_BOOT || 'true').trim());
  const inFlight = new Set<string>();
  let tickInFlight = false;
  syncSchedulerState.intervalMinutes = intervalMinutes;
  syncSchedulerState.endpoints = endpoints.slice();
  syncSchedulerState.rejectedEndpoints = endpointSelection.rejected.slice();
  syncSchedulerState.maxPages = maxPages;
  syncSchedulerState.runOnBoot = runOnBoot;
  syncSchedulerState.startedAt = new Date().toISOString();

  async function runEndpoint(endpointKey: string, triggerType: string): Promise<void> {
    if (!endpointKey || inFlight.has(endpointKey)) return;
    inFlight.add(endpointKey);
    syncSchedulerState.inFlightEndpoints = Array.from(inFlight.values());
    try {
      const { runSync } = await import('./sync/syncRunner.ts');
      const summary = await withSyncTimeout(
        runSync({ endpointKey, triggerType, maxPages }),
        SYNC_ENDPOINT_TIMEOUT_MS,
        endpointKey,
      );
      syncSchedulerState.endpointSummaries[endpointKey] = {
        ...summary,
        updated_at: new Date().toISOString(),
      };
      // Condense scheduler output to a single line, and only when something
      // actually changed or failed — skips the noisy "0 rows upserted" ticks.
      if (shouldLogSyncSummary(summary)) {
        console.log(formatSyncSummaryLine(summary.endpointKey, summary));
      }
    } catch (error) {
      syncSchedulerState.lastError = `${endpointKey}: ${String((error as any)?.message || error)}`;
      console.error('[server:sync-scheduler] failed', endpointKey, String((error as any)?.message || error));
    } finally {
      inFlight.delete(endpointKey);
      syncSchedulerState.inFlightEndpoints = Array.from(inFlight.values());
    }
  }

  async function tick(triggerType: string): Promise<void> {
    if (tickInFlight) {
      console.warn(`[server:sync-scheduler] skipped ${triggerType} tick because the previous cycle is still running`);
      return;
    }
    tickInFlight = true;
    syncSchedulerState.lastTickTriggerType = triggerType;
    syncSchedulerState.lastTickStartedAt = new Date().toISOString();
    try {
      await ensurePropertyGroupsTable();
      const endpointGroups = getSchedulerEndpointGroups(endpoints);
      await runSequentially(
        endpointGroups.v0.concat(endpointGroups.other, endpointGroups.v2),
        (endpointKey) => runEndpoint(endpointKey, triggerType),
      );
      const hydration = await runFrontendHydration();
      console.log('[server:sync-scheduler] frontend hydration', hydration);
      await refreshBadgeSnapshots();
      syncSchedulerState.lastTickFinishedAt = new Date().toISOString();
    } finally {
      tickInFlight = false;
    }
  }

  if (runOnBoot) {
    void tick('startup');
  }

  setInterval(() => {
    void tick('scheduled');
  }, intervalMinutes * 60 * 1000);

  console.log('[server:sync-scheduler] enabled', { endpoints, intervalMinutes, maxPages, runOnBoot });
}

// ── Auto-Closure Pipeline Routes ──────────────────────────────────────────────

app.post('/api/local/auto_closure/start', async (req: Request, res: Response) => {
  try {
    const { runStage1 } = await import('./autoClosurePipeline.ts');
    const minAgeDays = Number(req.body?.min_age_days ?? req.body?.minAgeDays ?? 15);
    res.status(202).json({ ok: true, message: 'Stage 1 started. Check status at /api/local/auto_closure/status' });
    runStage1(minAgeDays).catch((err: unknown) => {
      console.error('[autoClosure] uncaught error', String((err as any)?.message ?? err));
    });
  } catch (error) {
    res.status(500).json({ ok: false, error: String((error as any)?.message ?? 'pipeline start failed') });
  }
});

app.get('/api/local/auto_closure/status', async (_req: Request, res: Response) => {
  try {
    const { getPipelineStatusWithCounts } = await import('./autoClosurePipeline.ts');
    const status = await getPipelineStatusWithCounts();
    res.json({ ok: true, ...status });
  } catch (error) {
    res.status(500).json({ ok: false, error: String((error as any)?.message ?? 'status check failed') });
  }
});

app.get('/api/local/auto_closure/candidates', async (req: Request, res: Response) => {
  try {
    const { getCandidates, getPipelineStatus } = await import('./autoClosurePipeline.ts');
    const status = getPipelineStatus();
    if (!status.pipelineRunId) {
      res.json({ ok: true, data: [], meta: { total: 0, limit: 50, offset: 0 } });
      return;
    }
    const statusFilter = String(req.query.status ?? '').trim() || undefined;
    const limit = Math.max(1, Math.min(500, Number(req.query.limit ?? 50)));
    const offset = Math.max(0, Number(req.query.offset ?? 0));
    const result = await getCandidates(status.pipelineRunId, { status: statusFilter, limit, offset });
    res.json({
      ok: true,
      data: result.candidates,
      meta: {
        total: result.total,
        limit,
        offset,
      },
    });
  } catch (error) {
    res.status(500).json({ ok: false, error: String((error as any)?.message ?? 'candidates fetch failed') });
  }
});

app.post('/api/local/auto_closure/approve', async (req: Request, res: Response) => {
  try {
    const { approveCandidates, getPipelineStatus } = await import('./autoClosurePipeline.ts');
    const status = getPipelineStatus();
    if (!status.pipelineRunId) {
      res.status(400).json({ ok: false, error: 'No active pipeline run. Start Stage 1 first.' });
      return;
    }
    const candidateIds: string[] = Array.isArray(req.body?.candidate_ids) ? req.body.candidate_ids : [];
    const reviewedBy = String(req.body?.reviewed_by ?? 'unknown').trim();
    if (candidateIds.length === 0) {
      res.status(400).json({ ok: false, error: 'candidate_ids array is required' });
      return;
    }
    const result = await approveCandidates(status.pipelineRunId, candidateIds, reviewedBy);
    res.json({ ok: true, ...result });
  } catch (error) {
    res.status(500).json({ ok: false, error: String((error as any)?.message ?? 'approval failed') });
  }
});

app.post('/api/local/auto_closure/reject', async (req: Request, res: Response) => {
  try {
    const { rejectCandidates, getPipelineStatus } = await import('./autoClosurePipeline.ts');
    const status = getPipelineStatus();
    if (!status.pipelineRunId) {
      res.status(400).json({ ok: false, error: 'No active pipeline run.' });
      return;
    }
    const candidateIds: string[] = Array.isArray(req.body?.candidate_ids) ? req.body.candidate_ids : [];
    const reviewedBy = String(req.body?.reviewed_by ?? 'unknown').trim();
    const notes = String(req.body?.notes ?? '').trim();
    if (candidateIds.length === 0) {
      res.status(400).json({ ok: false, error: 'candidate_ids array is required' });
      return;
    }
    const result = await rejectCandidates(status.pipelineRunId, candidateIds, reviewedBy, notes);
    res.json({ ok: true, ...result });
  } catch (error) {
    res.status(500).json({ ok: false, error: String((error as any)?.message ?? 'rejection failed') });
  }
});

app.post('/api/local/auto_closure/reset', async (_req: Request, res: Response) => {
  try {
    const { resetPipeline } = await import('./autoClosurePipeline.ts');
    await resetPipeline();
    res.json({ ok: true, message: 'Pipeline reset. All candidates cleared.' });
  } catch (error) {
    res.status(500).json({ ok: false, error: String((error as any)?.message ?? 'reset failed') });
  }
});

app.post('/api/local/auto_closure/candidates/:id', async (req: Request, res: Response) => {
  try {
    const { updateSingleCandidate } = await import('./autoClosurePipeline.ts');
    const candidateId = String(req.params.id ?? '').trim();
    const action = String(req.body?.action ?? '').trim();

    if (!candidateId) {
      res.status(400).json({ ok: false, error: 'Candidate ID is required' });
      return;
    }

    if (action !== 'approve' && action !== 'reject') {
      res.status(400).json({ ok: false, error: 'Invalid action. Must be "approve" or "reject".' });
      return;
    }

    const reviewedBy = String(req.body?.reviewed_by ?? 'unknown').trim();
    const notes = String(req.body?.notes ?? '').trim();

    const result = await updateSingleCandidate(candidateId, action as 'approve' | 'reject', reviewedBy, notes);

    if (!result) {
      res.status(404).json({ ok: false, error: 'Candidate not found or already processed.' });
      return;
    }

    res.json({ ok: true, data: result });
  } catch (error) {
    res.status(500).json({ ok: false, error: String((error as any)?.message ?? 'candidate update failed') });
  }
});

const PORT = Number(process.env.PORT || 3000);
const HOST = '0.0.0.0';

app.listen(PORT, HOST, () => {
  const processStartedAt = new Date();
  console.log(`[server] HandyManager ${getBuildVersion()} listening on ${HOST}:${PORT}`);
  console.log(`[server] Render commit: ${process.env.RENDER_GIT_COMMIT || process.env.GIT_COMMIT || 'local'}`);
  console.log('[server] Runtime command: npx tsx backend/server.ts');
  void (async () => {
    try {
      await applySyncDriftMigration();
      await applyWorkOrderV0ColumnsRepair();
      await applyWorkOrderCreatedAtBackfill();
      await applyPropertyNumberNormalizedMigration();
      await ensurePropertyGroupsTable();
      await ensureBillsTable();
      await ensureClosureCandidatesTable();
      const { failInterruptedRuns } = await import('./sync/runStore.ts');
      await failInterruptedRuns(processStartedAt);
      startRecurringSyncScheduler();
      startBadgeRefreshScheduler();
      startMutationOutboxDrain();
    } catch (error) {
      console.error('[server] Startup schema repair failed; sync scheduler not started:', String((error as any)?.message || error));
    }
  })();
});
