import esbuild from 'esbuild';
import fs from 'fs';
import path from 'path';
import crypto from 'crypto';
import { execSync } from 'child_process';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, '..');
const outDir = path.join(rootDir, 'dist-server');

fs.mkdirSync(outDir, { recursive: true });

await esbuild.build({
  entryPoints: [
    path.join(rootDir, 'server.ts'),
    path.join(rootDir, 'server', 'worker.ts'),
  ],
  outdir: outDir,
  bundle: true,
  platform: 'node',
  target: 'node20',
  format: 'esm',
  outExtension: { '.js': '.mjs' },
  packages: 'external',
  sourcemap: false,
  logLevel: 'info',
});

// Write deterministic build metadata used by Desktop auto-updater
const pkg = JSON.parse(fs.readFileSync(path.join(rootDir, 'package.json'), 'utf8'));
const allDeps = { ...(pkg.dependencies || {}) };
const runtimePicked = {};
for (const name of ['express', 'archiver', 'xlsx']) {
  runtimePicked[name] = allDeps[name] || '';
}
const depsHash = crypto.createHash('sha256').update(JSON.stringify(runtimePicked)).digest('hex').slice(0, 16);

let commit = String(process.env.GITHUB_SHA || '').trim();
if (!commit) {
  try {
    commit = execSync('git rev-parse HEAD', { cwd: rootDir, stdio: ['ignore', 'pipe', 'ignore'] }).toString('utf8').trim();
  } catch {
    commit = `local-${Date.now().toString(36)}`;
  }
}

const buildMeta = {
  version: pkg.version || '1.0.0',
  commit,
  buildTime: new Date().toISOString(),
  depsHash,
};
fs.writeFileSync(path.join(outDir, 'build-meta.json'), JSON.stringify(buildMeta, null, 2), 'utf8');

console.log(`Bundled desktop server & worker into dist-server/ (commit=${commit.slice(0, 12)})`);
