// Safe bridge between the page and the main process (the page gets only these functions).
const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('desk', {
  loadSync: () => ipcRenderer.sendSync('load'),
  save: s => ipcRenderer.invoke('save', s),
  saveSync: s => ipcRenderer.sendSync('save-sync', s),
  info: () => ipcRenderer.sendSync('info'),
  openDir: () => ipcRenderer.send('open-dir'),
  clip: () => ipcRenderer.invoke('clip'),
  resumeAdd: (name, bytes) => ipcRenderer.invoke('resume-add', name, bytes),
  resumeOpen: f => ipcRenderer.invoke('resume-open', f),
  resumeReveal: f => ipcRenderer.send('resume-reveal', f),
  resumesDir: () => ipcRenderer.send('resumes-dir'),
  readUrl: url => ipcRenderer.invoke('read-url', url),
  readUrlSignIn: url => ipcRenderer.invoke('read-url-signin', url),
  // Follow-ups: the Excel outreach tracker (main process holds the path; the page never names files)
  nx: {
    path: () => ipcRenderer.invoke('nx-path'),
    find: () => ipcRenderer.invoke('nx-find'),
    use: p => ipcRenderer.invoke('nx-use', p),
    pick: () => ipcRenderer.invoke('nx-pick'),
    stat: () => ipcRenderer.invoke('nx-stat'),
    read: () => ipcRenderer.invoke('nx-read'),
    write: bytes => ipcRenderer.invoke('nx-write', bytes),
    snap: () => ipcRenderer.invoke('nx-snap'),
    versions: () => ipcRenderer.invoke('nx-versions'),
    restore: name => ipcRenderer.invoke('nx-restore', name),
    open: name => ipcRenderer.invoke('nx-open', name),
    folder: () => ipcRenderer.send('nx-folder')
  }
});
