const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const zlib = require('zlib');

const REQUIRED_RUNTIME_DEPS = ['express', 'archiver', 'xlsx'];

function computeDepsHash(appRoot) {
  try {
    const pkgPath = path.join(appRoot, 'package.json');
    const pkg = JSON.parse(fs.readFileSync(pkgPath, 'utf8'));
    const allDeps = { ...(pkg.dependencies || {}) };
    const picked = {};
    for (const name of REQUIRED_RUNTIME_DEPS) {
      picked[name] = allDeps[name] || '';
    }
    return crypto.createHash('sha256').update(JSON.stringify(picked)).digest('hex').slice(0, 16);
  } catch {
    return '';
  }
}

function readJsonSafe(filePath) {
  try {
    if (!fs.existsSync(filePath)) return null;
    return JSON.parse(fs.readFileSync(filePath, 'utf8'));
  } catch {
    return null;
  }
}

function parseTimeMs(iso) {
  if (!iso || typeof iso !== 'string') return 0;
  const t = Date.parse(iso);
  return Number.isFinite(t) ? t : 0;
}

function isNewerManifest(candidate, baseline) {
  if (!candidate || typeof candidate !== 'object') return false;
  if (!baseline || typeof baseline !== 'object') return true;
  if (candidate.commit && baseline.commit && candidate.commit === baseline.commit) {
    return false;
  }
  const candTime = parseTimeMs(candidate.buildTime);
  const baseTime = parseTimeMs(baseline.buildTime);
  if (candTime > 0 && baseTime > 0) {
    return candTime > baseTime;
  }
  if (candidate.sha256 && baseline.sha256) {
    return candidate.sha256 !== baseline.sha256;
  }
  return Boolean(candidate.commit && baseline.commit && candidate.commit !== baseline.commit);
}

function safeRemoveDir(dirPath) {
  if (!fs.existsSync(dirPath)) return;
  // Unlink node_modules junction/symlink explicitly before recursive removal
  const nmLink = path.join(dirPath, 'node_modules');
  try {
    if (fs.existsSync(nmLink)) {
      const stat = fs.lstatSync(nmLink);
      if (stat.isSymbolicLink()) {
        fs.unlinkSync(nmLink);
      }
    }
  } catch {
    // proceed to rmSync
  }
  fs.rmSync(dirPath, { recursive: true, force: true });
}

function ensureNodeModulesLink(bundleDir, appRoot) {
  const sourceNm = path.join(appRoot, 'node_modules');
  if (!fs.existsSync(sourceNm)) return true;
  const targetNm = path.join(bundleDir, 'node_modules');
  if (fs.existsSync(targetNm)) return true;
  try {
    // 'junction' works on Windows without administrator privileges
    fs.symlinkSync(sourceNm, targetNm, process.platform === 'win32' ? 'junction' : 'dir');
    return true;
  } catch {
    return false;
  }
}

function isValidBundleDir(dirPath) {
  if (!dirPath) return false;
  return (
    fs.existsSync(path.join(dirPath, 'dist', 'index.html')) &&
    fs.existsSync(path.join(dirPath, 'dist-server', 'server.mjs')) &&
    fs.existsSync(path.join(dirPath, 'dist-server', 'server', 'worker.mjs'))
  );
}

/**
 * Pure-Node ZIP extractor reading strictly from the Central Directory.
 * Supports STORE (0) and DEFLATE (8), guards against Zip Slip, and only
 * extracts dist/ and dist-server/ entries.
 */
function extractBundleZip(zipBuffer, destDir) {
  const eocdSig = 0x06054b50;
  const cdSig = 0x02014b50;
  const localSig = 0x04034b50;

  let eocdOffset = -1;
  const minOffset = Math.max(0, zipBuffer.length - 65557);
  for (let i = zipBuffer.length - 22; i >= minOffset; i--) {
    if (zipBuffer.readUInt32LE(i) === eocdSig) {
      eocdOffset = i;
      break;
    }
  }
  if (eocdOffset === -1) {
    throw new Error('Downloaded update archive is invalid (missing ZIP directory).');
  }

  const totalEntries = zipBuffer.readUInt16LE(eocdOffset + 10);
  const cdOffset = zipBuffer.readUInt32LE(eocdOffset + 16);
  const destResolved = path.resolve(destDir);
  fs.mkdirSync(destResolved, { recursive: true });

  let cursor = cdOffset;
  let extractedCount = 0;

  for (let i = 0; i < totalEntries; i++) {
    if (cursor + 46 > zipBuffer.length || zipBuffer.readUInt32LE(cursor) !== cdSig) {
      throw new Error('Corrupted ZIP central directory.');
    }

    const method = zipBuffer.readUInt16LE(cursor + 10);
    const compSize = zipBuffer.readUInt32LE(cursor + 20);
    const nameLen = zipBuffer.readUInt16LE(cursor + 28);
    const extraLen = zipBuffer.readUInt16LE(cursor + 30);
    const commentLen = zipBuffer.readUInt16LE(cursor + 32);
    const localHeaderOffset = zipBuffer.readUInt32LE(cursor + 42);

    const rawName = zipBuffer.subarray(cursor + 46, cursor + 46 + nameLen).toString('utf8');
    cursor += 46 + nameLen + extraLen + commentLen;

    const normName = rawName.replace(/\\/g, '/').replace(/^\.\/+/, '');
    if (!normName || normName.endsWith('/')) continue;
    if (normName.includes('..') || path.isAbsolute(normName)) {
      throw new Error(`Unsafe path in update archive: ${normName}`);
    }
    if (!normName.startsWith('dist/') && !normName.startsWith('dist-server/')) {
      continue;
    }

    if (localHeaderOffset + 30 > zipBuffer.length || zipBuffer.readUInt32LE(localHeaderOffset) !== localSig) {
      throw new Error(`Corrupted local header for ${normName}`);
    }
    const localNameLen = zipBuffer.readUInt16LE(localHeaderOffset + 26);
    const localExtraLen = zipBuffer.readUInt16LE(localHeaderOffset + 28);
    const dataStart = localHeaderOffset + 30 + localNameLen + localExtraLen;
    const dataEnd = dataStart + compSize;
    if (dataEnd > zipBuffer.length) {
      throw new Error(`Truncated data for ${normName}`);
    }

    const compressed = zipBuffer.subarray(dataStart, dataEnd);
    let content;
    if (method === 0) {
      content = compressed;
    } else if (method === 8) {
      content = zlib.inflateRawSync(compressed);
    } else {
      throw new Error(`Unsupported ZIP compression method (${method}) for ${normName}`);
    }

    const outPath = path.resolve(destResolved, normName);
    if (!outPath.startsWith(destResolved + path.sep)) {
      throw new Error(`Blocked path traversal attempt: ${normName}`);
    }
    fs.mkdirSync(path.dirname(outPath), { recursive: true });
    fs.writeFileSync(outPath, content);
    extractedCount++;
  }

  if (extractedCount === 0) {
    throw new Error('Update archive did not contain dist/ or dist-server/ files.');
  }
  return extractedCount;
}

function getUpdateConfig(appRoot) {
  const cfg = readJsonSafe(path.join(appRoot, 'electron', 'update-config.json'));
  return {
    manifestUrl: (cfg && cfg.manifestUrl) || '',
    releasesUrl: (cfg && cfg.releasesUrl) || '',
  };
}

function getPaths(userDataDir) {
  return {
    activeDir: path.join(userDataDir, 'app-bundle'),
    pendingDir: path.join(userDataDir, 'app-bundle-pending'),
    updatesDir: path.join(userDataDir, 'updates'),
    badMarker: path.join(userDataDir, 'bad-bundle-commit.txt'),
  };
}

function readLocalMeta(appRoot) {
  const meta = readJsonSafe(path.join(appRoot, 'dist-server', 'build-meta.json'));
  if (meta) return meta;
  return {
    version: (readJsonSafe(path.join(appRoot, 'package.json')) || {}).version || '1.0.0',
    commit: '',
    buildTime: '',
    depsHash: computeDepsHash(appRoot),
  };
}

/**
 * Promotes a newly downloaded pending bundle (if valid) and selects which bundle
 * directory the Electron app should boot from.
 */
function resolveStartupBundle({ appRoot, userDataDir }) {
  const { activeDir, pendingDir, badMarker } = getPaths(userDataDir);
  const builtInMeta = readLocalMeta(appRoot);

  // Promote pending bundle atomically before launching the server
  if (fs.existsSync(pendingDir)) {
    const pendingMeta = readJsonSafe(path.join(pendingDir, 'version.json'));
    if (isValidBundleDir(pendingDir) && pendingMeta && isNewerManifest(pendingMeta, builtInMeta)) {
      try {
        safeRemoveDir(activeDir);
        fs.renameSync(pendingDir, activeDir);
      } catch {
        safeRemoveDir(pendingDir);
      }
    } else {
      safeRemoveDir(pendingDir);
    }
  }

  // Decide whether to use activeDir or built-in appRoot
  if (fs.existsSync(activeDir)) {
    const activeMeta = readJsonSafe(path.join(activeDir, 'version.json'));
    const badCommit = fs.existsSync(badMarker) ? fs.readFileSync(badMarker, 'utf8').trim() : '';

    const isBad = Boolean(badCommit && activeMeta && (activeMeta.commit === badCommit || activeMeta.buildTime === badCommit));
    const depsOk = !activeMeta || !activeMeta.depsHash || !builtInMeta.depsHash || activeMeta.depsHash === builtInMeta.depsHash;

    if (!isBad && depsOk && isValidBundleDir(activeDir) && activeMeta && isNewerManifest(activeMeta, builtInMeta)) {
      const linked = ensureNodeModulesLink(activeDir, appRoot);
      if (linked) {
        return {
          mode: 'updated',
          bundleDir: activeDir,
          distDir: path.join(activeDir, 'dist'),
          serverEntry: path.join(activeDir, 'dist-server', 'server.mjs'),
          meta: activeMeta,
        };
      }
    } else {
      // Installed app is newer/same or cached bundle was incompatible/bad -> clean it up
      safeRemoveDir(activeDir);
    }
  }

  return {
    mode: 'builtin',
    bundleDir: appRoot,
    distDir: path.join(appRoot, 'dist'),
    serverEntry: path.join(appRoot, 'dist-server', 'server.mjs'),
    meta: builtInMeta,
  };
}

function markBundleBadAndClear({ userDataDir, meta }) {
  const { activeDir, badMarker } = getPaths(userDataDir);
  try {
    const id = (meta && (meta.commit || meta.buildTime)) || '';
    if (id) fs.writeFileSync(badMarker, id, 'utf8');
  } catch {
    // ignore
  }
  safeRemoveDir(activeDir);
}

async function checkAndDownloadUpdate({ appRoot, userDataDir, activeMeta, fetchFn }) {
  const cfg = getUpdateConfig(appRoot);
  if (!cfg.manifestUrl) {
    return { status: 'disabled', message: 'Update URL is not configured.' };
  }

  const doFetch = fetchFn || global.fetch;
  if (typeof doFetch !== 'function') {
    return { status: 'error', message: 'Fetch API unavailable in this runtime.' };
  }

  const builtInMeta = readLocalMeta(appRoot);
  const currentMeta = activeMeta || builtInMeta;
  const cacheBust = cfg.manifestUrl.includes('?') ? `&_t=${Date.now()}` : `?_t=${Date.now()}`;

  let manifestResp;
  try {
    manifestResp = await doFetch(`${cfg.manifestUrl}${cacheBust}`, {
      headers: { Accept: 'application/json', 'Cache-Control': 'no-cache' },
    });
  } catch (err) {
    return {
      status: 'error',
      message: `Could not reach update server (${err instanceof Error ? err.message : String(err)}).`,
    };
  }

  if (manifestResp.status === 404) {
    return {
      status: 'error',
      message: 'No published update bundle found yet (check GitHub Releases or repository visibility).',
    };
  }
  if (!manifestResp.ok) {
    return {
      status: 'error',
      message: `Update check returned HTTP ${manifestResp.status}.`,
    };
  }

  let remote;
  try {
    remote = await manifestResp.json();
  } catch {
    return { status: 'error', message: 'Invalid update manifest format.' };
  }

  if (!remote || !remote.bundleUrl) {
    return { status: 'error', message: 'Update manifest is missing bundleUrl.' };
  }

  const { badMarker, pendingDir, updatesDir } = getPaths(userDataDir);
  const badId = fs.existsSync(badMarker) ? fs.readFileSync(badMarker, 'utf8').trim() : '';
  if (badId && (remote.commit === badId || remote.buildTime === badId)) {
    return { status: 'up_to_date', currentMeta };
  }

  // Also check if already staged
  const existingPending = readJsonSafe(path.join(pendingDir, 'version.json'));
  if (existingPending && isValidBundleDir(pendingDir) && !isNewerManifest(remote, existingPending)) {
    return {
      status: 'ready',
      version: remote.version || currentMeta.version,
      commit: remote.commit || '',
      buildTime: remote.buildTime || '',
      releasesUrl: remote.releasesUrl || cfg.releasesUrl,
    };
  }

  if (!isNewerManifest(remote, currentMeta)) {
    return {
      status: 'up_to_date',
      version: currentMeta.version || '1.0.0',
      commit: currentMeta.commit || '',
      buildTime: currentMeta.buildTime || '',
    };
  }

  // Check dependency compatibility with installed Desktop shell
  const builtInDeps = builtInMeta.depsHash || computeDepsHash(appRoot);
  if (remote.depsHash && builtInDeps && remote.depsHash !== builtInDeps) {
    return {
      status: 'major_update',
      version: remote.version || '',
      commit: remote.commit || '',
      releasesUrl: remote.releasesUrl || cfg.releasesUrl,
      message: 'A new Desktop installer is required for this update.',
    };
  }

  // Download app-bundle.zip
  let bundleResp;
  try {
    const dlUrl = remote.bundleUrl.includes('?') ? `${remote.bundleUrl}&_t=${Date.now()}` : `${remote.bundleUrl}?_t=${Date.now()}`;
    bundleResp = await doFetch(dlUrl, { headers: { 'Cache-Control': 'no-cache' } });
  } catch (err) {
    return {
      status: 'error',
      message: `Failed to download update (${err instanceof Error ? err.message : String(err)}).`,
    };
  }
  if (!bundleResp.ok) {
    return {
      status: 'error',
      message: `Update download failed with HTTP ${bundleResp.status}.`,
    };
  }

  const arrBuf = await bundleResp.arrayBuffer();
  const zipBuf = Buffer.from(arrBuf);

  if (remote.sha256) {
    const actualSha = crypto.createHash('sha256').update(zipBuf).digest('hex');
    if (actualSha.toLowerCase() !== String(remote.sha256).toLowerCase()) {
      return { status: 'error', message: 'Update checksum verification failed.' };
    }
  }

  fs.mkdirSync(updatesDir, { recursive: true });
  const stageDir = path.join(updatesDir, `stage_${Date.now()}`);
  try {
    extractBundleZip(zipBuf, stageDir);
    if (!isValidBundleDir(stageDir)) {
      throw new Error('Extracted update is missing required application files.');
    }
    fs.writeFileSync(path.join(stageDir, 'version.json'), JSON.stringify(remote, null, 2), 'utf8');

    safeRemoveDir(pendingDir);
    fs.renameSync(stageDir, pendingDir);
  } catch (err) {
    safeRemoveDir(stageDir);
    return {
      status: 'error',
      message: err instanceof Error ? err.message : String(err),
    };
  }

  return {
    status: 'ready',
    version: remote.version || currentMeta.version,
    commit: remote.commit || '',
    buildTime: remote.buildTime || '',
    releasesUrl: remote.releasesUrl || cfg.releasesUrl,
  };
}

module.exports = {
  computeDepsHash,
  extractBundleZip,
  resolveStartupBundle,
  markBundleBadAndClear,
  checkAndDownloadUpdate,
  isNewerManifest,
  readLocalMeta,
  getUpdateConfig,
};
