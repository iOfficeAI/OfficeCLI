#!/usr/bin/env node
'use strict';

// Assembles one per-platform npm package out of a release asset: the binary
// under bin/, a package.json carrying npm's own os / cpu / libc fields, and
// nothing else.
//
//   node npm/platforms/assemble.js \
//     --platform darwin-arm64 \
//     --asset path/to/officecli-mac-arm64 \
//     --version 1.0.163 \
//     --out pkg
//
// Called by .github/workflows/publish-npm-platforms.yml. The platform table
// lives in lib/install-binary.js — the code that resolves these packages at
// install time — so this script cannot drift away from its reader.

const fs = require('fs');
const path = require('path');

const installer = require('../lib/install-binary');

function usage(msg) {
  if (msg) process.stderr.write('assemble: ' + msg + '\n');
  process.stderr.write(
    'usage: assemble.js --platform <name> --asset <file> --version <X.Y.Z> --out <dir>\n' +
    '       platforms: ' + Object.keys(installer.PLATFORMS_BY_NAME).join(', ') + '\n'
  );
  process.exit(2);
}

function parseArgs(argv) {
  const out = {};
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (!a.startsWith('--')) usage('unexpected argument ' + a);
    const key = a.slice(2);
    const value = argv[++i];
    if (value === undefined) usage('missing value for --' + key);
    out[key] = value;
  }
  return out;
}

const args = parseArgs(process.argv.slice(2));
for (const required of ['platform', 'asset', 'version', 'out']) {
  if (!args[required]) usage('missing --' + required);
}

const platform = installer.PLATFORMS_BY_NAME[args.platform];
if (!platform) usage('unknown platform ' + args.platform);
if (!/^\d+\.\d+\.\d+([.-].*)?$/.test(args.version)) {
  usage('invalid version ' + args.version);
}
if (!fs.existsSync(args.asset)) usage('asset not found: ' + args.asset);

// npm decides which one of these packages a machine installs from these three
// fields alone; `libc` is what keeps a glibc and a musl build from colliding on
// the same os/cpu pair.
const isWindows = platform.os === 'win32';
const binName = isWindows ? 'officecli.exe' : 'officecli';

const out = path.resolve(args.out);
fs.rmSync(out, { recursive: true, force: true });
fs.mkdirSync(path.join(out, 'bin'), { recursive: true });

const dest = path.join(out, 'bin', binName);
fs.copyFileSync(args.asset, dest);
if (!isWindows) fs.chmodSync(dest, 0o755);

const manifest = {
  name: installer.PLATFORM_PACKAGE_PREFIX + platform.name,
  version: args.version,
  description:
    'The OfficeCLI native binary for ' + platform.name +
    '. Installing @officecli/officecli picks this up automatically; nothing here is meant to be run directly.',
  license: 'Apache-2.0',
  homepage: 'https://github.com/iOfficeAI/OfficeCLI',
  repository: {
    type: 'git',
    url: 'git+https://github.com/iOfficeAI/OfficeCLI.git'
  },
  bugs: { url: 'https://github.com/iOfficeAI/OfficeCLI/issues' },
  os: [platform.os],
  cpu: [platform.cpu],
  files: ['bin/'],
  // Let the installer resolve this manifest to locate the binary.
  exports: { './package.json': './package.json' },
  // Yarn refuses to run native binaries out of the zip cache.
  preferUnplugged: true
};
if (platform.libc) manifest.libc = [platform.libc];

fs.writeFileSync(
  path.join(out, 'package.json'),
  JSON.stringify(manifest, null, 2) + '\n'
);

process.stdout.write(
  manifest.name + '@' + manifest.version + ' -> ' + dest +
  ' (' + fs.statSync(dest).size + ' bytes)\n'
);
