import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { chmodSync, copyFileSync, mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { resolve, join } from 'node:path';

const version = '0.4.0';
const targets = { 'darwin-arm64': 'osx-arm64', 'darwin-x64': 'osx-x64',
  'linux-x64': 'linux-x64', 'linux-arm64': 'linux-arm64', 'win32-x64': 'win-x64' };
const out = resolve('artifacts/mcp-0.4');
const temp = mkdtempSync(join(out, 'stage-'));
const packages = join(out, 'packages');
mkdirSync(packages, { recursive: true });
const optionalDependencies = {}, binaries = {};
const copy = (src, dir, file) => copyFileSync(src, join(dir, file));
function pack(dir, metadata) {
  copy('LICENSE', dir, 'LICENSE');
  copy('tools/SharpCell.Mcp/README.md', dir, 'README.md');
  writeFileSync(join(dir, 'package.json'), JSON.stringify({ ...metadata, license: 'MIT', version }, null, 2));
  execFileSync('npm', ['pack', '--offline', '--ignore-scripts', '--pack-destination', packages],
    { cwd: dir, stdio: 'inherit' });
}
for (const [platform, rid] of Object.entries(targets)) {
  const [os, cpu] = platform.split('-');
  const name = '@sharpcell/mcp-' + platform;
  const dir = join(temp, rid);
  mkdirSync(dir);
  const file = os === 'win32' ? 'SharpCell.Mcp.exe' : 'SharpCell.Mcp';
  copy(join(out, rid, file), dir, file);
  chmodSync(join(dir, file), 0o755);
  binaries[platform] = createHash('sha256').update(readFileSync(join(dir, file))).digest('hex');
  optionalDependencies[name] = version;
  const deps = JSON.parse(readFileSync(join(out, 'obj/bin/SharpCell.Mcp/release_net10.0_' + rid, 'SharpCell.Mcp.deps.json')));
  const runtime = 'microsoft.netcore.app.runtime.' + rid;
  const key = Object.keys(deps.libraries).find(k => k.toLowerCase().startsWith('runtimepack.' + runtime + '/'));
  const root = process.env.NUGET_PACKAGES || join(process.env.HOME, '.nuget/packages');
  const runtimeDir = join(root, runtime, key.split('/')[1]);
  for (const notice of ['LICENSE.TXT', 'THIRD-PARTY-NOTICES.TXT'])
    copy(join(runtimeDir, notice), dir, 'DOTNET-' + notice);
  copy('tests/corpus/excel/LICENSE-Apache-2.0', dir, 'LICENSE-APACHE-2.0');
  writeFileSync(join(dir, 'NOTICE'), 'ModelContextProtocol.Core © Model Context Protocol a Series of LF Projects, LLC. Apache-2.0.\nMicrosoft.Extensions and System.Diagnostics © Microsoft Corporation. MIT.\n');
  pack(dir, { name, os: [os], cpu: [cpu], ...(os === 'linux' ? { libc: ['glibc'] } : {}) });
}
const dir = join(temp, 'launcher');
mkdirSync(dir);
copy('tools/SharpCell.Mcp/npm/launcher.cjs', dir, 'launcher.cjs');
chmodSync(join(dir, 'launcher.cjs'), 0o755);
pack(dir, { name: '@sharpcell/mcp', bin: { 'sharpcell-mcp': 'launcher.cjs' },
  engines: { node: '>=22' }, optionalDependencies, binaries });
