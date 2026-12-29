/**
 * tailscaleBridge.ts — Optional Tailscale "userspace" bridge to reach Postgres
 * over the tailnet, replacing the SSH tunnel when it is down.
 *
 * Render's container runtime has no TUN device, so tailscaled runs in
 * userspace-networking mode with a SOCKS5 proxy. We bridge the local Postgres
 * port (127.0.0.1:TS_LOCAL_PORT) through that proxy to TS_DB_HOST:TS_DB_PORT.
 *
 * Enabled only when TAILSCALE_ENABLED=true. Inert otherwise, so pushing this
 * code does not change production behavior until the env var is set.
 */

import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import net from 'node:net';
import path from 'node:path';

type TailscaleConfig = {
  authKey: string;
  dbHost: string;
  dbPort: number;
  localPort: number;
  socksPort: number;
  hostname: string;
  binDir: string;
  socketPath: string;
};

let tailscaled: ChildProcessWithoutNullStreams | null = null;
let bridgeServer: net.Server | null = null;
let startPromise: Promise<void> | null = null;

function envFlag(name: string): boolean {
  return /^(1|true|yes|on)$/i.test(String(process.env[name] || '').trim());
}

function readEnv(name: string): string {
  return String(process.env[name] || '').trim();
}

function resolveConfig(): TailscaleConfig {
  const authKey = readEnv('TS_AUTHKEY');
  const dbHost = readEnv('TS_DB_HOST');
  if (!authKey) throw new Error('TS_AUTHKEY is required when TAILSCALE_ENABLED=true');
  if (!dbHost) throw new Error('TS_DB_HOST is required when TAILSCALE_ENABLED=true');
  return {
    authKey,
    dbHost,
    dbPort: Number(readEnv('TS_DB_PORT') || 5432),
    localPort: Number(readEnv('TS_LOCAL_PORT') || 15432),
    socksPort: Number(readEnv('TS_SOCKS_PORT') || 1055),
    hostname: readEnv('TS_HOSTNAME') || 'handymgr2-render',
    binDir: path.resolve(process.cwd(), readEnv('TS_BIN_DIR') || '.tailscale'),
    socketPath: readEnv('TS_SOCKET') || '/tmp/tailscaled.sock',
  };
}

function waitForTcpPort(host: string, port: number, timeoutMs: number): Promise<void> {
  const startedAt = Date.now();
  return new Promise((resolve, reject) => {
    const tryConnect = () => {
      const socket = net.createConnection({ host, port });
      socket.once('connect', () => {
        socket.end();
        resolve();
      });
      socket.once('error', () => {
        socket.destroy();
        if (Date.now() - startedAt >= timeoutMs) {
          reject(new Error(`Timed out waiting for ${host}:${port}`));
          return;
        }
        setTimeout(tryConnect, 250);
      });
    };
    tryConnect();
  });
}

function installExitHooks(): void {
  process.once('exit', () => {
    if (tailscaled) {
      try {
        tailscaled.kill('SIGTERM');
      } catch {
        /* ignore */
      }
    }
  });
}

async function startBridge(config: TailscaleConfig): Promise<void> {
  bridgeServer = net.createServer((localSocket: net.Socket) => {
    connectViaSocks5(localSocket, config);
  });

  await new Promise<void>((resolve, reject) => {
    bridgeServer!.once('error', reject);
    bridgeServer!.listen(config.localPort, '127.0.0.1', () => resolve());
  });
  console.log(`[tailscale] TCP bridge ready: 127.0.0.1:${config.localPort} -> ${config.dbHost}:${config.dbPort} (via SOCKS5)`);
}

/**
 * Minimal SOCKS5 CONNECT client (no auth). We control the exact handshake
 * bytes because Tailscale's userspace SOCKS5 proxy rejects anything other
 * than a strict SOCKS5 greeting.
 */
function connectViaSocks5(localSocket: net.Socket, config: TailscaleConfig): void {
  const proxySocket = net.createConnection({ host: '127.0.0.1', port: config.socksPort });

  let stage: 0 | 1 = 0; // 0 = awaiting method selection, 1 = awaiting CONNECT reply
  let buf = Buffer.alloc(0);

  const cleanup = () => {
    proxySocket.destroy();
    localSocket.destroy();
  };

  const onData = (chunk: Buffer) => {
    buf = Buffer.concat([buf, chunk]);

    if (stage === 0) {
      if (buf.length < 2) return;
      if (buf[0] !== 0x05 || buf[1] !== 0x00) {
        console.error('[tailscale] SOCKS5 greeting rejected:', buf.subarray(0, 2).toString('hex'));
        cleanup();
        return;
      }
      buf = buf.subarray(2);
      stage = 1;
      proxySocket.write(buildSocks5ConnectRequest(config.dbHost, config.dbPort));
      return;
    }

    // stage === 1: CONNECT reply (VERSION, REP, RSV, ATYP, BND.ADDR, BND.PORT)
    if (buf.length < 4) return;
    const rep = buf[1];
    const atyp = buf[3];
    if (rep !== 0x00) {
      console.error('[tailscale] SOCKS5 CONNECT failed, REP=' + rep);
      cleanup();
      return;
    }
    let addrLen = 0;
    if (atyp === 0x01) addrLen = 4;       // IPv4
    else if (atyp === 0x04) addrLen = 16; // IPv6
    else if (atyp === 0x03) {
      if (buf.length < 5) return;
      addrLen = buf[4] + 1;               // domain: 1-byte len + bytes
    }
    const total = 4 + addrLen + 2;
    if (buf.length < total) return;

    // Success — tunnel raw Postgres traffic through the proxy socket.
    proxySocket.removeListener('data', onData);
    // Forward any bytes that arrived in the same TCP segment as the CONNECT
    // reply (e.g. the first Postgres protocol bytes) before piping, otherwise
    // they are dropped and the client hangs waiting for a response.
    if (buf.length > total) {
      localSocket.write(buf.subarray(total));
    }
    localSocket.pipe(proxySocket);
    proxySocket.pipe(localSocket);
    localSocket.on('error', () => proxySocket.destroy());
    proxySocket.on('error', () => localSocket.destroy());
  };

  proxySocket.on('data', onData);
  proxySocket.once('error', (err: any) => {
    console.error('[tailscale] proxy socket error:', String(err?.message || err));
    cleanup();
  });
  localSocket.once('error', () => proxySocket.destroy());
  localSocket.once('close', () => proxySocket.destroy());

  proxySocket.once('connect', () => {
    // Greeting: version 5, 1 auth method, no-auth (0x00)
    proxySocket.write(Buffer.from([0x05, 0x01, 0x00]));
  });
}

function buildSocks5ConnectRequest(host: string, port: number): Buffer {
  const parts: Buffer[] = [];
  if (/^\d{1,3}(\.\d{1,3}){3}$/.test(host)) {
    parts.push(Buffer.from([0x05, 0x01, 0x00, 0x01])); // version, CONNECT, reserved, ATYP=IPv4
    parts.push(Buffer.from(host.split('.').map((n) => parseInt(n, 10))));
  } else {
    const hostBuf = Buffer.from(host, 'utf8');
    parts.push(Buffer.from([0x05, 0x01, 0x00, 0x03, hostBuf.length])); // version, CONNECT, reserved, ATYP=domain, len
    parts.push(hostBuf);
  }
  const portBuf = Buffer.alloc(2);
  portBuf.writeUInt16BE(port, 0);
  parts.push(portBuf);
  return Buffer.concat(parts);
}

async function startTailscale(config: TailscaleConfig): Promise<void> {
  const tailscaledBin = path.join(config.binDir, 'tailscaled');
  const tailscaleBin = path.join(config.binDir, 'tailscale');

  // 1) Start tailscaled in userspace mode (no TUN device required on Render).
  tailscaled = spawn(
    tailscaledBin,
    [
      `--socket=${config.socketPath}`,
      '--tun=userspace-networking',
      `--socks5-server=127.0.0.1:${config.socksPort}`,
      '--state=mem:',
    ],
    { stdio: ['ignore', 'pipe', 'pipe'] },
  );

  let daemonErr = '';
  tailscaled.stdout.on('data', (c) => {
    const m = String(c).trim();
    if (m) console.log('[tailscale]', m);
  });
  tailscaled.stderr.on('data', (c) => {
    daemonErr += String(c);
    const m = String(c).trim();
    if (m) console.error('[tailscale]', m);
  });
  tailscaled.once('exit', (code, signal) => {
    console.error(`[tailscale] tailscaled exited unexpectedly (code=${String(code)} signal=${String(signal)}) ${daemonErr.trim()}`);
  });

  // 2) Join the tailnet as an ephemeral node.
  await new Promise<void>((resolve, reject) => {
    const up = spawn(
      tailscaleBin,
      [
        `--socket=${config.socketPath}`,
        'up',
        `--auth-key=${config.authKey}`,
        `--hostname=${config.hostname}`,
        '--accept-dns=false',
      ],
      { stdio: ['ignore', 'pipe', 'pipe'] },
    );
    let stderr = '';
    up.stderr.on('data', (c) => {
      stderr += String(c);
    });
    up.once('exit', (code) => {
      if (code === 0) resolve();
      else reject(new Error(`tailscale up failed (code=${String(code)}): ${stderr.trim()}`));
    });
  });

  // 3) Wait for the SOCKS5 proxy to be ready.
  await waitForTcpPort('127.0.0.1', config.socksPort, 20000);
  console.log(`[tailscale] joined tailnet as ephemeral node "${config.hostname}"`);
}

export function isTailscaleEnabled(): boolean {
  if (envFlag('SKIP_TUNNEL')) return false;
  return envFlag('TAILSCALE_ENABLED');
}

export function getTailscaleBridgeTarget(): { host: string; port: number } | null {
  if (!isTailscaleEnabled()) return null;
  return { host: '127.0.0.1', port: Number(readEnv('TS_LOCAL_PORT') || 15432) };
}

export async function ensureTailscaleBridge(): Promise<void> {
  if (!isTailscaleEnabled() || bridgeServer) return;
  if (!startPromise) {
    installExitHooks();
    const config = resolveConfig();
    console.log('[tailscale] Config resolved:', {
      dbHost: config.dbHost,
      dbPort: config.dbPort,
      localPort: config.localPort,
      socksPort: config.socksPort,
      hostname: config.hostname,
      binDir: config.binDir,
    });
    startPromise = startTailscale(config)
      .then(() => startBridge(config))
      .finally(() => {
        startPromise = null;
      });
  }
  await startPromise;
}
