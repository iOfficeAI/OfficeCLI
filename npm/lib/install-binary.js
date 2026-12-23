'use strict';

// Shared installer logic for the @officecli/officecli (and @aionui/officecli)
// npm packages. The wrapper package itself ships no native code. The binary may
// already be on disk — a per-platform package can carry it (see PLATFORMS
// below), in which case nothing is fetched. Otherwise the binary is downloaded
// from the SAME release mirror install.sh uses (d.officecli.ai primary, GitHub
// releases fallback), pinned to the IMMUTABLE versioned path so a
// freshly-published release never collides with a CDN-cached `latest`. Asset
// names and the mirror/fallback order mirror install.sh exactly.

const fs = require('fs');
const os = require('os');
const path = require('path');
const https = require('https');
const crypto = require('crypto');
const { execSync } = require('child_process');

const REPO = 'iOfficeAI/OfficeCLI';
const MIRROR_BASE = 'https://d.officecli.ai';
const GITHUB_BASE = 'https://github.com/' + REPO;

// The package version is set to the release version at publish time, so the
// release tag we download from is derived directly from it (immutable, never
// stale). A prerelease/build suffix (e.g. 1.0.122-test.1) maps to the same
// binary release v1.0.122 — strip everything after the first '-' or '+'.
const VERSION = require('../package.json').version;
const TAG = 'v' + VERSION.split('+')[0].split('-')[0];

const PKG_ROOT = path.join(__dirname, '..');
// Native binary lives under vendor/, NOT bin/: the repo's root .gitignore
// ignores `bin/`, and keeping the download target out of bin/ avoids any
// collision with the launcher shim.
const BIN_DIR = path.join(PKG_ROOT, 'vendor');

// Each release asset is also published as its own npm package, and the wrapper
// lists them as optionalDependencies: npm installs exactly the one whose
// os/cpu/libc match this machine, so the binary arrives WITH the package and
// nothing has to be downloaded — at install time or at first run. That is what
// makes an install work where the mirror and GitHub are unreachable. npm skips
// an optional dependency it cannot install, so this is additive: with no
// platform package present, everything below behaves exactly as it did before.
const PLATFORM_PACKAGE_PREFIX = '@officecli/officecli-';

// One row per release asset — the names build.yml publishes. `name` is the
// package suffix; os/cpu/libc are npm's own selection fields. `libc` needs
// npm >= 10.4: older npm ignores it and installs both Linux variants, which is
// harmless, because detectAsset() still picks the one this machine can run.
const PLATFORMS = {
  'officecli-mac-arm64': { name: 'darwin-arm64', os: 'darwin', cpu: 'arm64' },
  'officecli-mac-x64': { name: 'darwin-x64', os: 'darwin', cpu: 'x64' },
  'officecli-linux-x64': { name: 'linux-x64', os: 'linux', cpu: 'x64', libc: 'glibc' },
  'officecli-linux-arm64': { name: 'linux-arm64', os: 'linux', cpu: 'arm64', libc: 'glibc' },
  'officecli-linux-alpine-x64': { name: 'linux-x64-musl', os: 'linux', cpu: 'x64', libc: 'musl' },
  'officecli-linux-alpine-arm64': { name: 'linux-arm64-musl', os: 'linux', cpu: 'arm64', libc: 'musl' },
  'officecli-win-x64.exe': { name: 'win32-x64', os: 'win32', cpu: 'x64' },
  'officecli-win-arm64.exe': { name: 'win32-arm64', os: 'win32', cpu: 'arm64' }
};

// Written by npm/platforms/assemble.js, which reads this table rather than
// keeping a second copy of it.
const PLATFORMS_BY_NAME = {};
for (const asset of Object.keys(PLATFORMS)) {
  PLATFORMS_BY_NAME[PLATFORMS[asset].name] = PLATFORMS[asset];
}

// Where the bundled binary sits on this machine, or null when no platform
// package is installed for it.
function bundledBinaryPath() {
  let asset;
  try {
    asset = detectAsset();
  } catch (_) {
    return null; // unsupported platform: the download path reports it
  }
  const platform = PLATFORMS[asset];
  if (!platform) return null;
  const pkg = PLATFORM_PACKAGE_PREFIX + platform.name;
  let manifest;
  try {
    // Resolve the package's manifest rather than the executable: a file inside
    // a package is reachable by path only when the package declares it, and a
    // binary has no place in an `exports` map.
    manifest = require.resolve(pkg + '/package.json', { paths: [__dirname] });
  } catch (_) {
    return null;
  }
  const candidate = path.join(path.dirname(manifest), 'bin', binaryName());
  try {
    if (fs.statSync(candidate).size > 0) return candidate;
  } catch (_) { /* package present but empty */ }
  return null;
}

function log(msg) {
  // postinstall output goes to stderr so it never pollutes a command's stdout.
  process.stderr.write('[officecli] ' + msg + '\n');
}

// musl detection, mirroring install.sh's gnu-vs-musl branch. process.report
// exposes glibcVersionRuntime on a glibc system; its absence (plus the Alpine
// marker / `ldd` text) means musl.
function isMusl() {
  if (process.platform !== 'linux') return false;
  try {
    const report = process.report && process.report.getReport();
    const header = report && report.header;
    if (header && header.glibcVersionRuntime) return false;
    if (header && header.glibcVersionRuntime === undefined) {
      // No glibc runtime reported — treat as musl, but confirm below.
    }
  } catch (_) { /* fall through to filesystem/ldd probes */ }
  try {
    if (fs.existsSync('/etc/alpine-release')) return true;
  } catch (_) { /* ignore */ }
  try {
    const out = execSync('ldd --version 2>&1 || true', { encoding: 'utf8' });
    if (/musl/i.test(out)) return true;
  } catch (_) { /* ignore */ }
  // Default to glibc when nothing positively indicates musl.
  return false;
}

function detectAsset() {
  const platform = process.platform;
  const arch = process.arch;
  if (platform === 'darwin') {
    if (arch === 'arm64') return 'officecli-mac-arm64';
    if (arch === 'x64') return 'officecli-mac-x64';
  } else if (platform === 'linux') {
    const musl = isMusl();
    if (arch === 'x64') return musl ? 'officecli-linux-alpine-x64' : 'officecli-linux-x64';
    if (arch === 'arm64') return musl ? 'officecli-linux-alpine-arm64' : 'officecli-linux-arm64';
  } else if (platform === 'win32') {
    if (arch === 'x64') return 'officecli-win-x64.exe';
    if (arch === 'arm64') return 'officecli-win-arm64.exe';
  }
  throw new Error(
    'Unsupported platform: ' + platform + ' ' + arch +
    '. Download manually from ' + GITHUB_BASE + '/releases'
  );
}

function binaryName() {
  return process.platform === 'win32' ? 'officecli.exe' : 'officecli';
}

function binaryPath() {
  // Bundled first: when a platform package is installed there is nothing to
  // download, which is the whole point of it. The launcher shim calls this and
  // execs what it gets, so the two paths need no other difference.
  return bundledBinaryPath() || path.join(BIN_DIR, binaryName());
}

function assetUrls(asset) {
  // Mirror first (issues surface fast), GitHub fallback — same order as
  // install.sh. Both use the immutable /releases/download/<tag>/ path.
  return [
    MIRROR_BASE + '/releases/download/' + TAG + '/' + asset,
    GITHUB_BASE + '/releases/download/' + TAG + '/' + asset
  ];
}

function sumsUrls() {
  return [
    MIRROR_BASE + '/releases/download/' + TAG + '/SHA256SUMS',
    GITHUB_BASE + '/releases/download/' + TAG + '/SHA256SUMS'
  ];
}

function httpGet(url, onResponse, onError, redirects) {
  redirects = redirects || 0;
  if (redirects > 10) {
    onError(new Error('Too many redirects for ' + url));
    return;
  }
  const req = https.get(
    url,
    { headers: { 'User-Agent': 'officecli-npm-installer' } },
    function (res) {
      const code = res.statusCode;
      if (code >= 300 && code < 400 && res.headers.location) {
        res.resume();
        const next = new URL(res.headers.location, url).toString();
        httpGet(next, onResponse, onError, redirects + 1);
        return;
      }
      if (code !== 200) {
        res.resume();
        onError(new Error('HTTP ' + code + ' for ' + url));
        return;
      }
      onResponse(res);
    }
  );
  req.on('error', onError);
  req.setTimeout(300000, function () {
    req.destroy(new Error('Timeout downloading ' + url));
  });
}

function fetchToFile(url, dest) {
  return new Promise(function (resolve, reject) {
    httpGet(
      url,
      function (res) {
        const tmp = dest + '.download';
        const out = fs.createWriteStream(tmp);
        res.pipe(out);
        out.on('error', reject);
        out.on('finish', function () {
          out.close(function () {
            try {
              fs.renameSync(tmp, dest);
              resolve();
            } catch (e) {
              reject(e);
            }
          });
        });
      },
      reject
    );
  });
}

function fetchBuffer(url) {
  return new Promise(function (resolve, reject) {
    httpGet(
      url,
      function (res) {
        const chunks = [];
        res.on('data', function (c) { chunks.push(c); });
        res.on('end', function () { resolve(Buffer.concat(chunks)); });
        res.on('error', reject);
      },
      reject
    );
  });
}

async function verifyChecksum(asset, file) {
  let sums = null;
  for (const url of sumsUrls()) {
    try {
      sums = (await fetchBuffer(url)).toString('utf8');
      break;
    } catch (_) { /* try next source */ }
  }
  if (!sums) {
    log('  SHA256SUMS not available, skipping checksum verification.');
    return;
  }
  // SHA256SUMS rows are "<hex>  <name>" (sha256sum text mode). Match the
  // filename column EXACTLY (a leading '*' marks binary mode), never a
  // substring — same rule as install.sh / the C# self-updater.
  let expected = null;
  for (const line of sums.split('\n')) {
    const parts = line.trim().split(/\s+/);
    if (parts.length >= 2) {
      const name = parts[1].replace(/^\*/, '');
      if (name === asset) { expected = parts[0]; break; }
    }
  }
  if (!expected) {
    log('  ' + asset + ' not listed in SHA256SUMS, skipping verification.');
    return;
  }
  const actual = crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
  if (actual.toLowerCase() !== expected.toLowerCase()) {
    throw new Error('Checksum mismatch for ' + asset + ' (expected ' + expected + ', got ' + actual + ')');
  }
  log('  checksum verified.');
}

// Download the platform binary into bin/ if it is not already present.
// Idempotent: a non-empty binary is treated as already installed (the package
// version pins the release, so existence is sufficient).
async function ensureBinary() {
  const dest = binaryPath();
  if (fs.existsSync(dest) && fs.statSync(dest).size > 0) {
    return dest;
  }
  fs.mkdirSync(BIN_DIR, { recursive: true });
  const asset = detectAsset();
  let lastErr = null;
  for (const url of assetUrls(asset)) {
    try {
      log('Downloading ' + asset + ' (' + TAG + ') from ' + url + ' ...');
      await fetchToFile(url, dest);
      await verifyChecksum(asset, dest);
      if (process.platform !== 'win32') {
        fs.chmodSync(dest, 0o755);
      }
      log('OfficeCLI ' + VERSION + ' installed.');
      return dest;
    } catch (e) {
      lastErr = e;
      try { fs.rmSync(dest, { force: true }); } catch (_) { /* ignore */ }
      log('  failed: ' + e.message);
    }
  }
  throw new Error(
    'Could not download OfficeCLI binary (' + asset + ' @ ' + TAG + '). ' +
    'Last error: ' + (lastErr && lastErr.message) +
    '. Install manually from ' + GITHUB_BASE + '/releases'
  );
}

module.exports = {
  ensureBinary: ensureBinary,
  binaryPath: binaryPath,
  bundledBinaryPath: bundledBinaryPath,
  detectAsset: detectAsset,
  PLATFORMS: PLATFORMS,
  PLATFORMS_BY_NAME: PLATFORMS_BY_NAME,
  PLATFORM_PACKAGE_PREFIX: PLATFORM_PACKAGE_PREFIX,
  VERSION: VERSION,
  TAG: TAG
};
