// Arachne desktop shell: opens index.html and stores your data as a file in the app's data folder.
const { app, BrowserWindow, ipcMain, shell, clipboard, Menu } = require('electron');
const fs = require('fs'), path = require('path');

const dir = app.getPath('userData');
const FILE = path.join(dir, 'arachne-data.json');
const BK = path.join(dir, 'backups');
let lastBk = 0, win = null;

// One-time move from the old "JobHunt" data folder (before the rename to Arachne).
// Copies only: the old folder is left untouched as a safety net.
const OLD = path.join(app.getPath('appData'), 'JobHunt');
function migrateOld() {
  try {
    if (fs.existsSync(FILE)) return;
    const oldFile = path.join(OLD, 'jobhunt-data.json');
    if (!fs.existsSync(oldFile) || !parseOk(fs.readFileSync(oldFile, 'utf8'))) return;
    fs.mkdirSync(dir, { recursive: true });
    fs.copyFileSync(oldFile, FILE);
    const ob = path.join(OLD, 'backups');
    if (fs.existsSync(ob)) fs.cpSync(ob, BK, { recursive: true });
  } catch (e) {}
}

const parseOk = t => { try { const d = JSON.parse(t); return d && Array.isArray(d.cols) && Array.isArray(d.jobs); } catch (e) { return false; } };

function snap() { // copy the current data file into backups/, keep the newest 40
  try {
    fs.mkdirSync(BK, { recursive: true });
    lastBk = Date.now();
    fs.copyFileSync(FILE, path.join(BK, 'arachne-' + new Date().toISOString().replace(/[:.]/g, '-') + '.json'));
    const all = fs.readdirSync(BK).filter(f => f.endsWith('.json')).sort();
    while (all.length > 40) fs.unlinkSync(path.join(BK, all.shift()));
  } catch (e) {}
}

function loadData() {
  let t; try { t = fs.readFileSync(FILE, 'utf8'); } catch (e) { return null; }
  if (parseOk(t)) return t;
  // Data file is damaged: keep a copy of it and fall back to the newest good backup.
  try { fs.copyFileSync(FILE, path.join(dir, 'corrupt-' + Date.now() + '.json')); } catch (e) {}
  try {
    for (const f of fs.readdirSync(BK).filter(f => f.endsWith('.json')).sort().reverse()) {
      const b = fs.readFileSync(path.join(BK, f), 'utf8');
      if (parseOk(b)) return b;
    }
  } catch (e) {}
  return null;
}

function saveData(s) {
  if (!parseOk(s)) return false;
  try {
    fs.mkdirSync(dir, { recursive: true });
    let old = null; try { old = fs.readFileSync(FILE, 'utf8'); } catch (e) {}
    if (old && parseOk(old)) {
      const oj = JSON.parse(old).jobs.length, nj = JSON.parse(s).jobs.length;
      if (Date.now() - lastBk > 10 * 60 * 1000 || oj >= nj + 3) snap(); // periodic backup, and before big deletions
    }
    const tmp = FILE + '.tmp';
    fs.writeFileSync(tmp, s);
    fs.renameSync(tmp, FILE); // atomic replace so a crash can't leave half a file
    return true;
  } catch (e) { return false; }
}

ipcMain.on('load', e => { e.returnValue = loadData(); });
ipcMain.handle('save', (e, s) => saveData(s));
ipcMain.on('save-sync', (e, s) => { e.returnValue = saveData(s); });
ipcMain.on('info', e => { e.returnValue = { dir, file: FILE, backups: BK }; });
ipcMain.on('open-dir', () => shell.openPath(dir));

// ---- Resume files: copies are kept in <data folder>/resumes. Files are never deleted by the app.
const RES = path.join(dir, 'resumes');
const RES_EXT = ['.pdf', '.doc', '.docx', '.rtf', '.txt', '.odt', '.pages'];
const safeRes = n => (typeof n === 'string' && /^[a-z0-9]+\.[a-z0-9]+$/i.test(n)) ? path.join(RES, n) : null; // no path tricks
ipcMain.handle('resume-add', (e, name, bytes) => {
  try {
    const ext = path.extname(String(name || '')).toLowerCase();
    if (!RES_EXT.includes(ext) || !bytes || !bytes.length || bytes.length > 25 * 1024 * 1024) return null;
    fs.mkdirSync(RES, { recursive: true });
    const file = Date.now().toString(36) + Math.random().toString(36).slice(2, 8) + ext;
    fs.writeFileSync(path.join(RES, file), Buffer.from(bytes));
    return { file };
  } catch (err) { return null; }
});
ipcMain.handle('resume-open', async (e, f) => {
  const p = safeRes(f);
  if (!p || !fs.existsSync(p)) return false;
  return (await shell.openPath(p)) === '';
});
ipcMain.on('resume-reveal', (e, f) => { const p = safeRes(f); if (p && fs.existsSync(p)) shell.showItemInFolder(p); });
ipcMain.on('resumes-dir', () => { fs.mkdirSync(RES, { recursive: true }); shell.openPath(RES); });
ipcMain.handle('clip', () => clipboard.readText());

if (!app.requestSingleInstanceLock()) app.quit(); // two copies writing one file would clash
app.on('second-instance', () => { if (win) { if (win.isMinimized()) win.restore(); win.focus(); } });

app.whenReady().then(() => {
  migrateOld(); // must run before the first backup/snapshot below
  if (fs.existsSync(FILE) && parseOk(fs.readFileSync(FILE, 'utf8'))) snap(); // one backup per launch
  // Custom menu WITHOUT Undo/Redo so Ctrl/Cmd+Z reaches the app's own undo.
  Menu.setApplicationMenu(Menu.buildFromTemplate([
    ...(process.platform === 'darwin' ? [{ role: 'appMenu' }] : []),
    { label: 'Edit', submenu: [{ role: 'cut' }, { role: 'copy' }, { role: 'paste' }, { role: 'selectAll' }] },
    { label: 'View', submenu: [{ role: 'zoomIn' }, { role: 'zoomOut' }, { role: 'resetZoom' }, { role: 'togglefullscreen' }] }
  ]));
  win = new BrowserWindow({
    width: 1280, height: 850, minWidth: 900, minHeight: 600, backgroundColor: '#F3F5FB', title: 'Arachne',
    autoHideMenuBar: true, icon: path.join(__dirname, 'icon.png'),
    webPreferences: { preload: path.join(__dirname, 'preload.js'), contextIsolation: true, nodeIntegration: false }
  });
  win.loadFile('index.html');
  win.webContents.setWindowOpenHandler(({ url }) => { if (/^https?:/.test(url)) shell.openExternal(url); return { action: 'deny' }; });
  win.webContents.on('will-navigate', (e, url) => { if (url !== win.webContents.getURL()) { e.preventDefault(); if (/^https?:/.test(url)) shell.openExternal(url); } });
});
app.on('window-all-closed', () => app.quit());
