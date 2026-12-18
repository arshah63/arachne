// Safe bridge between the page and the main process (the page gets only these functions).
const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('desk', {
  loadSync: () => ipcRenderer.sendSync('load'),
  save: s => ipcRenderer.invoke('save', s),
  saveSync: s => ipcRenderer.sendSync('save-sync', s),
  info: () => ipcRenderer.sendSync('info'),
  openDir: () => ipcRenderer.send('open-dir'),
  clip: () => ipcRenderer.invoke('clip')
});
