import 'dotenv/config';
import postgres from 'postgres';
import { drizzle } from 'drizzle-orm/postgres-js';
import * as schema from './schema';
import { buildPostgresResilienceOptions, isTransientDbError, withDbRetry } from './dbResiliencePolicy';
import { ensureDbSshTunnel, getSshDbTunnelTarget, isSshDbTunnelEnabled } from './sshTunnel';
import { ensureTailscaleBridge, getTailscaleBridgeTarget, isTailscaleEnabled } from './tailscaleBridge';

const SQL_SE = String(process.env.SQL_SE || '').trim();
const DBI = String(process.env.DBI || process.env.PGHOST || '127.0.0.1').trim();
const DB_PORT = Number(process.env.DB_PORT || process.env.PGPORT || 6432);
const DB_NAME = String(process.env.DB_NAME || process.env.PGDATABASE || '').trim();
const DB_USER = String(process.env.DB_USER || process.env.PGUSER || 'Administrator').trim();
const DB_PASSWORD = String(process.env.DB_PASSWORD || process.env.PGPASSWORD || '').trim();
const DB_SSL = String(process.env.DB_SSL || '').trim().toLowerCase();

type DbConfig = {
  host: string;
  port: number;
  database: string;
  username: string;
  password: string;
  ssl: 'require' | false;
};

function applyTunnelTarget(config: DbConfig): DbConfig {
  // Tailscale bridge takes precedence over the SSH tunnel when both could apply.
  const tailscaleTarget = getTailscaleBridgeTarget();
  if (tailscaleTarget) {
    return { ...config, host: tailscaleTarget.host, port: tailscaleTarget.port };
  }

  const tunnelTarget = getSshDbTunnelTarget();
  if (!tunnelTarget) {
    return config;
  }

  return {
    ...config,
    host: tunnelTarget.host,
    port: tunnelTarget.port,
  };
}

async function resolveDbConfig(): Promise<DbConfig> {
  if (isTailscaleEnabled()) {
    try {
      await ensureTailscaleBridge();
    } catch (err) {
      console.error('[db] ⚠️ Tailscale bridge failed to start — DB queries may fail:', String((err as Error).message || err));
    }
  }

  if (isSshDbTunnelEnabled()) {
    try {
      await ensureDbSshTunnel();
    } catch (err) {
      console.error('[db] ⚠️ SSH tunnel failed to start — app will run without tunnel (DB queries may fail):', String((err as Error).message || err));
    }
  }

  if (SQL_SE && /^postgres(ql)?:\/\//i.test(SQL_SE)) {
    try {
      const parsed = new URL(SQL_SE);
      return applyTunnelTarget({
        host: parsed.hostname || DBI,
        port: parsed.port ? Number(parsed.port) : DB_PORT,
        database: (parsed.pathname || '').replace(/^\//, '') || DB_NAME,
        username: decodeURIComponent(parsed.username || DB_USER),
        password: decodeURIComponent(parsed.password || DB_PASSWORD),
        ssl: DB_SSL === 'true' ? 'require' : false,
      });
    } catch (err) {
      console.warn('[db] SQL_SE is present but invalid; falling back to discrete env vars:', String((err as Error).message || err));
    }
  }

  if (!DB_NAME) {
    throw new Error('Missing DB_NAME (or valid SQL_SE) for PostgreSQL connection');
  }

  return applyTunnelTarget({
    host: DBI,
    port: DB_PORT,
    database: DB_NAME,
    username: DB_USER,
    password: DB_PASSWORD,
    ssl: DB_SSL === 'true' ? 'require' : false,
  });
}

const dbConfig = await resolveDbConfig();

console.log('[db] PostgreSQL config resolved:', {
  host: dbConfig.host,
  port: dbConfig.port,
  database: dbConfig.database,
  username: dbConfig.username,
  ssl: dbConfig.ssl,
  sshTunnel: isSshDbTunnelEnabled(),
  tailscale: isTailscaleEnabled(),
});

export const queryClient = postgres({
  host: dbConfig.host,
  port: dbConfig.port,
  database: dbConfig.database,
  username: dbConfig.username,
  password: dbConfig.password,
  ssl: dbConfig.ssl,
  ...buildPostgresResilienceOptions(),
  prepare: false,
  // Swallow non-critical schema notices (e.g. 42P07 "relation already exists")
  // emitted by idempotent migrations on every server restart.
  onnotice: () => {},
  // Safety nets so a runaway query or lock wait fails fast instead of hanging
  // the request (and the frontend) indefinitely.
  connection: {
    statement_timeout: 60000,          // 60s per statement (large raw_json payloads through the tunnel are slow)
    lock_timeout: 15000,               // 15s waiting on a lock
    idle_in_transaction_session_timeout: 30000,
  },
});

export const db = drizzle(queryClient, { schema });

export async function pingDatabase(): Promise<boolean> {
  try {
    await withDbRetry(() => queryClient`select 1 as ok`, {
      label: 'ping',
      attempts: 3,
      onRetry: ({ attempt, delayMs, error }) => console.warn(
        `[db] ping failed (${isTransientDbError(error) ? 'transient' : 'error'}), retry ${attempt} in ${delayMs}ms:`,
        String((error as Error)?.message || error),
      ),
    });
    return true;
  } catch (error) {
    console.error('[db] PostgreSQL/PgBouncer connection failure:', error);
    return false;
  }
}

export async function closeDatabase(): Promise<void> {
  await queryClient.end({ timeout: 5 });
}
