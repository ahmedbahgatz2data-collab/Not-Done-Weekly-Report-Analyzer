const { app, BrowserWindow, ipcMain, dialog, shell } = require('electron');
const path = require('path');
const fs = require('fs');
const net = require('net');
const crypto = require('crypto');
const { spawn } = require('child_process');

let mainWindow = null;
let serverProc = null;
const desktopToken = crypto.randomBytes(24).toString('hex');

function findFreePort() {
  return new Promise((resolve, reject) => {
    const srv = net.createServer();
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

async function startBackend(port) {
  const appRoot = resolveAppRoot();
  const bundledServer = path.join(appRoot, 'dist-server', 'server.mjs');
  const hasDistHtml = fs.existsSync(path.join(appRoot, 'dist', 'index.html'));

  const env = {
    ...process.env,
    PORT: String(port),
    HOST: '127.0.0.1',
    NODE_ENV: hasDistHtml ? 'production' : 'development',
    DESKTOP_MODE: '1',
    DESKTOP_SECRET: desktopToken,
  };

  if (fs.existsSync(bundledServer) && hasDistHtml) {
    // Run inside Electron's built-in Node runtime (no external Node required)
    serverProc = spawn(process.execPath, [bundledServer], {
      cwd: appRoot,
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
  if (serverProc && !serverProc.killed) {
    try {
      serverProc.kill();
    } catch {
      // ignore
    }
  }
});
