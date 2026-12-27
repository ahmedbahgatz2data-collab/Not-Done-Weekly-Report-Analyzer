import fs from 'fs';
import path from 'path';
import crypto from 'crypto';
import { fileURLToPath } from 'url';
import { ZipArchive } from 'archiver';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, '..');

const distDir = path.join(rootDir, 'dist');
const distServerDir = path.join(rootDir, 'dist-server');
const buildMetaPath = path.join(distServerDir, 'build-meta.json');
const updateCfgPath = path.join(rootDir, 'electron', 'update-config.json');

if (!fs.existsSync(path.join(distDir, 'index.html'))) {
  throw new Error('dist/index.html is missing. Run "npm run build" first.');
}
if (!fs.existsSync(path.join(distServerDir, 'server.mjs'))) {
  throw new Error('dist-server/server.mjs is missing. Run "npm run build:server" first.');
}

const outDir = path.join(rootDir, 'release-update');
fs.rmSync(outDir, { recursive: true, force: true });
fs.mkdirSync(outDir, { recursive: true });

const bundlePath = path.join(outDir, 'app-bundle.zip');
const manifestPath = path.join(outDir, 'version.json');

function addDirFiltered(archive, absDir, zipPrefix, skipRelPrefix = '') {
  for (const entry of fs.readdirSync(absDir, { withFileTypes: true })) {
    const absPath = path.join(absDir, entry.name);
    const relPath = path.posix.join(zipPrefix, entry.name);
    if (skipRelPrefix && (relPath === skipRelPrefix || relPath.startsWith(`${skipRelPrefix}/`))) {
      continue;
    }
    if (entry.isDirectory()) {
      addDirFiltered(archive, absPath, relPath, skipRelPrefix);
    } else if (entry.isFile()) {
      archive.file(absPath, { name: relPath });
    }
  }
}

await new Promise((resolve, reject) => {
  const output = fs.createWriteStream(bundlePath);
  const archive = new ZipArchive({ zlib: { level: 9 } });

  output.on('close', resolve);
  output.on('error', reject);
  archive.on('error', reject);

  archive.pipe(output);
  addDirFiltered(archive, distDir, 'dist', 'dist/assets/aistudio');
  addDirFiltered(archive, distServerDir, 'dist-server');
  archive.finalize();
});

const zipBuffer = fs.readFileSync(bundlePath);
const sha256 = crypto.createHash('sha256').update(zipBuffer).digest('hex');

const meta = fs.existsSync(buildMetaPath)
  ? JSON.parse(fs.readFileSync(buildMetaPath, 'utf8'))
  : {
      version: JSON.parse(fs.readFileSync(path.join(rootDir, 'package.json'), 'utf8')).version || '1.0.0',
      commit: process.env.GITHUB_SHA || 'local',
      buildTime: new Date().toISOString(),
      depsHash: '',
    };

const updateCfg = fs.existsSync(updateCfgPath)
  ? JSON.parse(fs.readFileSync(updateCfgPath, 'utf8'))
  : {};

const manifestUrl = String(updateCfg.manifestUrl || '');
const bundleUrl = process.env.UPDATE_BUNDLE_URL || manifestUrl.replace(/version\.json(\?.*)?$/, 'app-bundle.zip');

const versionManifest = {
  version: meta.version,
  commit: meta.commit,
  buildTime: meta.buildTime,
  depsHash: meta.depsHash || '',
  sha256,
  sizeBytes: zipBuffer.length,
  bundleUrl,
  releasesUrl: updateCfg.releasesUrl || '',
};

fs.writeFileSync(manifestPath, JSON.stringify(versionManifest, null, 2), 'utf8');
console.log(`Packed app-bundle.zip (${(zipBuffer.length / 1024).toFixed(1)} KB, sha256=${sha256.slice(0, 12)}...)`);
console.log(`Wrote version.json (commit=${versionManifest.commit.slice(0, 12)}, buildTime=${versionManifest.buildTime})`);
