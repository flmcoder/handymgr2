/**
 * fetch-tailscale.mjs — Download the Tailscale userspace binaries during the
 * Render build so the backend can spawn tailscaled at runtime.
 *
 * Runs as a `postinstall` hook. On non-Linux (dev machines) it is a no-op.
 * Only hard-fails the build when TAILSCALE_ENABLED is set (so a broken fetch
 * surfaces loudly instead of silently shipping without the bridge).
 */

import { execSync } from 'node:child_process';
import { existsSync, mkdirSync, rmSync } from 'node:fs';
import path from 'node:path';

if (process.platform !== 'linux') {
  console.log('[tailscale] skipping fetch — binaries only needed on Linux (Render)');
  process.exit(0);
}

const outDir = path.resolve(process.cwd(), '.tailscale');
const tailscaledBin = path.join(outDir, 'tailscaled');
const tailscaleBin = path.join(outDir, 'tailscale');

if (existsSync(tailscaledBin) && existsSync(tailscaleBin)) {
  console.log('[tailscale] binaries already present, skipping fetch');
  process.exit(0);
}

const version = process.env.TAILSCALE_VERSION || 'latest';
const arch = process.arch === 'arm64' ? 'arm64' : 'amd64';
const url = `https://pkgs.tailscale.com/stable/tailscale_${version}_${arch}.tgz`;
const tgz = path.join(outDir, 'tailscale.tgz');

mkdirSync(outDir, { recursive: true });
console.log(`[tailscale] fetching ${url}`);

try {
  execSync(`curl -fsSL --retry 3 "${url}" -o "${tgz}"`, { stdio: 'inherit' });
  execSync(`tar xzf "${tgz}" -C "${outDir}" --strip-components=1`, { stdio: 'inherit' });
  rmSync(tgz, { force: true });
  console.log('[tailscale] binaries ready at', outDir);
} catch (err) {
  const msg = '[tailscale] fetch failed: ' + String(err?.message || err);
  if (/^(1|true|yes|on)$/i.test(String(process.env.TAILSCALE_ENABLED || '').trim())) {
    console.error(msg);
    process.exit(1);
  }
  console.warn(msg + ' (TAILSCALE_ENABLED not set — continuing without Tailscale)');
  process.exit(0);
}
