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
});
