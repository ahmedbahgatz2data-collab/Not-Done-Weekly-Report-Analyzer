const { app, BrowserWindow, ipcMain, dialog, shell, net } = require('electron');
const path = require('path');
const fs = require('fs');
const netMod = require('net');
const crypto = require('crypto');
const { spawn } = require('child_process');
const {
  resolveStartupBundle,
  markBundleBadAndClear,
  checkAndDownloadUpdate,
  getUpdateConfig,
} = require('./updater.cjs');

let mainWindow = null;
let serverProc = null;
let activeBundle = null;
let latestUpdateState = { status: 'idle' };
let updateCheckInFlight = false;
const desktopToken = crypto.randomBytes(24).toString('hex');

function findFreePort() {
  return new Promise((resolve, reject) => {
    const srv = netMod.createServer();
    srv.unref();
    srv.on('error', reject);
    srv.listen(0, '127.0.0.1', () => {
      const addr = srv.address();
      const port = typeof addr === 'object' && addr ? addr.port : 34123;
      srv.close(() => resolve(port));
    });
  });
}

async function waitForServer(port, timeoutMs = 20000) {
  const start = Date.now();
  while (Date.now() - start < timeoutMs) {
    try {
      const res = await fetch(`http://127.0.0.1:${port}/api/health`);
      if (res.ok) return;
    } catch {
      // server still booting
    }
    await new Promise((r) => setTimeout(r, 150));
  }
  throw new Error('Local analytics server did not respond in time.');
}

function resolveAppRoot() {
  if (app.isPackaged) {
    return app.getAppPath();
  }
  return path.resolve(__dirname, '..');
}

function killServerProc() {
  if (serverProc && !serverProc.killed) {
    try {
      serverProc.kill();
    } catch {
      // ignore
    }
  }
  serverProc = null;
}

function broadcastUpdateStatus(state) {
  latestUpdateState = state;
  if (mainWindow && !mainWindow.isDestroyed()) {
    mainWindow.webContents.send('desktop:update-status', state);
  }
}

async function spawnAndWait(port, bundle, appRoot) {
  const hasDistHtml = fs.existsSync(path.join(bundle.distDir, 'index.html'));
  const env = {
    ...process.env,
    PORT: String(port),
    HOST: '127.0.0.1',
    NODE_ENV: hasDistHtml ? 'production' : 'development',
    DESKTOP_MODE: '1',
    DESKTOP_SECRET: desktopToken,
    APP_DIST_DIR: bundle.distDir,
  };

  if (fs.existsSync(bundle.serverEntry) && hasDistHtml) {
    // Run inside Electron's built-in Node runtime (no external Node required)
    serverProc = spawn(process.execPath, [bundle.serverEntry], {
      cwd: bundle.bundleDir,
      env: { ...env, ELECTRON_RUN_AS_NODE: '1' },
      stdio: ['ignore', 'pipe', 'pipe'],
    });
  } else {
    // Dev mode fallback via node/tsx
    const tsxCli = path.join(appRoot, 'node_modules', 'tsx', 'dist', 'cli.mjs');
    const serverTs = path.join(appRoot, 'server.ts');
    if (fs.existsSync(tsxCli)) {
      serverProc = spawn(process.execPath, [tsxCli, serverTs], {
        cwd: appRoot,
        env: { ...env, ELECTRON_RUN_AS_NODE: '1' },
        stdio: ['ignore', 'pipe', 'pipe'],
      });
    } else {
      serverProc = spawn('node', [serverTs], {
        cwd: appRoot,
        env,
        stdio: ['ignore', 'pipe', 'pipe'],
      });
    }
  }

  serverProc.stdout?.on('data', (d) => process.stdout.write(`[server] ${d}`));
  serverProc.stderr?.on('data', (d) => process.stderr.write(`[server] ${d}`));

  await waitForServer(port);
}

async function startBackend(port) {
  const appRoot = resolveAppRoot();
  const userDataDir = app.getPath('userData');
  const chosen = resolveStartupBundle({ appRoot, userDataDir });
  activeBundle = chosen;

  try {
    await spawnAndWait(port, chosen, appRoot);
  } catch (err) {
    if (chosen.mode === 'updated') {
      process.stderr.write(`[updater] Updated bundle failed to boot, rolling back to built-in: ${err.message}\n`);
      killServerProc();
      markBundleBadAndClear({ userDataDir, meta: chosen.meta });
      const fallback = {
        mode: 'builtin',
        bundleDir: appRoot,
        distDir: path.join(appRoot, 'dist'),
        serverEntry: path.join(appRoot, 'dist-server', 'server.mjs'),
        meta: null,
      };
      activeBundle = fallback;
      await spawnAndWait(port, fallback, appRoot);
    } else {
      throw err;
    }
  }
}

async function runUpdateCheck({ manual = false } = {}) {
  if (updateCheckInFlight) return latestUpdateState;
  updateCheckInFlight = true;
  if (manual) broadcastUpdateStatus({ status: 'checking' });

  try {
    const appRoot = resolveAppRoot();
    const userDataDir = app.getPath('userData');
    // Use Electron net.fetch so corporate Windows proxies & CA certs work automatically
    const fetchFn = net && typeof net.fetch === 'function' ? net.fetch.bind(net) : global.fetch;
    const result = await checkAndDownloadUpdate({
      appRoot,
      userDataDir,
      activeMeta: activeBundle ? activeBundle.meta : null,
      fetchFn,
    });
    if (manual || result.status === 'ready' || result.status === 'major_update') {
      broadcastUpdateStatus(result);
    }
    return result;
  } catch (err) {
    const state = {
      status: 'error',
      message: err instanceof Error ? err.message : String(err),
    };
    if (manual) broadcastUpdateStatus(state);
    return state;
  } finally {
    updateCheckInFlight = false;
  }
}

async function createWindow() {
  const port = await findFreePort();
  await startBackend(port);

  mainWindow = new BrowserWindow({
    width: 1420,
    height: 920,
    minWidth: 1024,
    minHeight: 700,
    title: 'Not Done Weekly Report Analyzer',
    backgroundColor: '#f8fafc',
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
  });

  await mainWindow.loadURL(`http://127.0.0.1:${port}/?desktopToken=${desktopToken}`);

  mainWindow.on('closed', () => {
    mainWindow = null;
  });

  // Check silently for updates shortly after window opens without delaying startup
  if (app.isPackaged || process.env.DESKTOP_AUTO_UPDATE === '1') {
    setTimeout(() => {
      runUpdateCheck({ manual: false }).catch(() => {});
    }, 2000);
  }
}

ipcMain.handle('desktop:open-path', async (_evt, targetPath) => {
  if (!targetPath || typeof targetPath !== 'string') return false;
  if (fs.existsSync(targetPath)) {
    const stat = fs.statSync(targetPath);
    if (stat.isDirectory()) {
      await shell.openPath(targetPath);
    } else {
      shell.showItemInFolder(targetPath);
    }
    return true;
  }
  return false;
});

ipcMain.handle('desktop:pick-dir', async () => {
  const res = await dialog.showOpenDialog(mainWindow, {
    title: 'Select Output Folder',
    properties: ['openDirectory', 'createDirectory'],
  });
  if (res.canceled || res.filePaths.length === 0) return null;
  return res.filePaths[0];
});

ipcMain.handle('desktop:open-external', async (_evt, targetUrl) => {
  if (!targetUrl || typeof targetUrl !== 'string') return false;
  if (!/^https?:\/\//i.test(targetUrl)) return false;
  await shell.openExternal(targetUrl);
  return true;
});

ipcMain.handle('desktop:check-update', async () => {
  return runUpdateCheck({ manual: true });
});

ipcMain.handle('desktop:get-update-status', async () => {
  const appRoot = resolveAppRoot();
  const cfg = getUpdateConfig(appRoot);
  return {
    ...latestUpdateState,
    releasesUrl: latestUpdateState.releasesUrl || cfg.releasesUrl || '',
  };
});

ipcMain.handle('desktop:apply-update', async () => {
  killServerProc();
  app.relaunch();
  app.exit(0);
  return true;
});

app.whenReady().then(async () => {
  try {
    await createWindow();
  } catch (err) {
    dialog.showErrorBox('Startup Error', err instanceof Error ? err.message : String(err));
    app.quit();
  }
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

app.on('before-quit', () => {
  killServerProc();
});
