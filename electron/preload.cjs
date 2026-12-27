const { contextBridge, ipcRenderer, webUtils } = require('electron');

contextBridge.exposeInMainWorld('electronAPI', {
  isDesktop: true,
  getFilePath: (file) => {
    try {
      if (webUtils && typeof webUtils.getPathForFile === 'function') {
        return webUtils.getPathForFile(file) || '';
      }
    } catch {
      // fallback below
    }
    return file && typeof file.path === 'string' ? file.path : '';
  },
  openPath: (targetPath) => ipcRenderer.invoke('desktop:open-path', targetPath),
  pickOutputDir: () => ipcRenderer.invoke('desktop:pick-dir'),
  openExternal: (url) => ipcRenderer.invoke('desktop:open-external', url),
  checkForUpdates: () => ipcRenderer.invoke('desktop:check-update'),
  getUpdateStatus: () => ipcRenderer.invoke('desktop:get-update-status'),
  applyUpdate: () => ipcRenderer.invoke('desktop:apply-update'),
  onUpdateStatus: (callback) => {
    if (typeof callback !== 'function') return () => {};
    const handler = (_evt, state) => callback(state);
    ipcRenderer.on('desktop:update-status', handler);
    return () => ipcRenderer.removeListener('desktop:update-status', handler);
  },
});
