#!/usr/bin/env node
'use strict';
const { spawn } = require('node:child_process');
const { createHash } = require('node:crypto');
const { readFileSync } = require('node:fs');
const { join } = require('node:path');
const { binaries, version } = require('./package.json');
const target = process.platform + '-' + process.arch;
const expected = binaries[target];
function fail(message) {
  console.error('SharpCell MCP: ' + message);
  process.exit(2);
}
if (!expected) fail('unsupported platform ' + target);
if (process.platform === 'linux' && !process.report.getReport().header.glibcVersionRuntime)
  fail('this build requires glibc');
let executable;
try {
  const name = '@sharpcell/mcp-' + target;
  const manifest = require.resolve(name + '/package.json');
  const metadata = JSON.parse(readFileSync(manifest, 'utf8'));
  if (metadata.name !== name || metadata.version !== version) fail('platform package version mismatch');
  executable = join(manifest, '..', process.platform === 'win32' ? 'SharpCell.Mcp.exe' : 'SharpCell.Mcp');
  if (createHash('sha256').update(readFileSync(executable)).digest('hex') !== expected)
    fail('platform executable checksum mismatch');
} catch {
  fail('missing platform package for ' + target + '. Install with optional dependencies enabled.');
}
const server = spawn(executable, process.argv.slice(2), { stdio: 'inherit', shell: false });
server.once('error', () => fail('cannot start platform executable'));
for (const signal of ['SIGINT', 'SIGTERM']) process.on(signal, () => server.kill(signal));
server.once('exit', code => { process.exitCode = code ?? 1; });
