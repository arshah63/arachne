// Arachne desktop shell: opens index.html and stores your data as a file in the app's data folder.
const { app, BrowserWindow, ipcMain, shell, clipboard, Menu, dialog, session } = require('electron');
const ATS = require('./ats');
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

// ---- Read a job posting from its link: load it in a hidden, sandboxed window (so pages built with
// JavaScript render), then hand back the title, visible text and any schema.org JobPosting data.
// Sessions persist in their own partition, so a site you sign in to once (LinkedIn, a company portal) stays signed in.
const sleep = ms => new Promise(r => setTimeout(r, ms));
const READ_PART = 'persist:arachne-read';
const readerPrefs = { sandbox: true, contextIsolation: true, nodeIntegration: false, partition: READ_PART, backgroundThrottling: false };
function prepReader(w) {
  w.webContents.setAudioMuted(true);
  w.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  w.webContents.session.on('will-download', (e, item) => item.cancel());
  return w.webContents.getUserAgent().replace(/\s*(Electron|arachne)\/\S+/gi, '');
}
// Some sites hide the posting behind sign-in or render it slowly but publish it at a public address.
function readTarget(href) {
  const u = new URL(href);
  if (/(^|\.)linkedin\.com$/i.test(u.hostname)) { // LinkedIn's public job page needs no sign-in
    const id = u.searchParams.get('currentJobId') || (u.pathname.match(/\/jobs\/view\/(?:[^/]*?-)?(\d{6,})/) || [])[1];
    if (id) return { href: `https://www.linkedin.com/jobs-guest/jobs/api/jobPosting/${id}`, kind: 'linkedin', orig: href };
  }
  return { href, kind: '', orig: href };
}
const GRAB = `(async () => {
  const q = s => document.querySelector(s), txt = s => (q(s) || {}).innerText || '';
  const ld = [...document.querySelectorAll('script[type="application/ld+json"]')].map(s => s.textContent).slice(0, 20);
  const og = n => (q('meta[property="og:' + n + '"],meta[name="og:' + n + '"]') || {}).content || '';
  const out = { title: document.title || og('title'), ogTitle: og('title'), site: og('site_name'), text: (document.body ? document.body.innerText : '').slice(0, 60000), ld, url: location.href,
    pw: !!q('input[type=password]'), hint: null };
  // The posting's own heading, and the page text without menus, footers and cookie banners (they pollute every guess)
  const h1 = [...document.querySelectorAll('h1')].map(h => h.innerText.trim()).find(t => t.length >= 4 && t.length <= 120 && !/^(job details?|careers?|jobs?|search|apply)$/i.test(t));
  out.h1 = h1 || '';
  const JUNK = 'nav,footer,[role=navigation],[role=contentinfo],[aria-modal=true],[id*=cookie i],[class*=cookie i],[id*=consent i],[class*=consent i],[id*=onetrust i],[class*=related i],[class*=similar-jobs i],[class*=recommended i]';
  const hidden = [];
  if (document.body) { for (const e of document.querySelectorAll(JUNK)) if (!e.querySelector('h1') && e.style.display !== 'none') { hidden.push([e, e.style.display]); e.style.display = 'none'; }
    out.clean = document.body.innerText.slice(0, 60000);
    // the block that holds the description: score text blocks and credit their parents (a small version of what reader views do)
    const SIG = /responsibilit|qualification|requirement|what you.?ll|you will|about the (role|job|position)|job description|experience|degree/i;
    const sc = new Map();
    for (const b of document.body.querySelectorAll('p,li,h2,h3,h4,div,span,td')) {
      if (b.children.length && b.tagName !== 'P' && b.tagName !== 'LI') { const own = [...b.childNodes].filter(n => n.nodeType === 3).map(n => n.textContent).join('').trim(); if (own.length < 40) continue; }
      const t = (b.innerText || '').trim(); if (t.length < 30) continue;
      const v = Math.min(t.length, 600) * (SIG.test(t) ? 1.5 : 1) * (b.closest('a') ? 0.2 : 1);
      let p = b.parentElement, k = 1; for (let d = 0; p && d < 4; d++, p = p.parentElement, k *= 0.5) sc.set(p, (sc.get(p) || 0) + v * k);
    }
    let best = null, bv = 0; for (const [e, v] of sc) if (v > bv && e !== document.body && e !== document.documentElement) { best = e; bv = v; }
    out.main = best ? best.innerText.slice(0, 40000) : '';
    for (const [e, d] of hidden) e.style.display = d;
  }
  out.frames = [...document.querySelectorAll('iframe[src]')].map(f => f.src).filter(u => /^https?:/.test(u)).slice(0, 10);
  out.ghBoard = (document.documentElement.innerHTML.match(/greenhouse\\.io\\/embed\\/job_(?:board(?:\\/js)?|app)\\?for=([\\w-]+)/) || [])[1] || '';
  out.sig = (out.text.match(/responsibilit|qualification|requirement|what you.?ll|you will|job description|apply/gi) || []).length;
  // LinkedIn public job page
  if (q('.top-card-layout__title, .topcard__title')) out.hint = { title: txt('.top-card-layout__title, .topcard__title'), company: txt('.topcard__org-name-link, .topcard__flavor'),
    location: txt('.topcard__flavor--bullet'), desc: txt('.show-more-less-html__markup, .description__text'), type: [...document.querySelectorAll('.description__job-criteria-item')].filter(li => /employment|seniority/i.test(li.innerText)).map(li => ((li.querySelector('span') || li).innerText || '').replace(/^(employment type|seniority level)\\s*/i, '').trim()).filter(Boolean).join(' · ') };
  // Eightfold career sites (…/careers?pid=…, …/careers/job/…): ask the site's own job API from inside the page
  const pid = new URLSearchParams(location.search).get('pid') || (location.pathname.match(/\\/careers\\/job\\/(\\d+)/) || [])[1];
  if (pid && /eightfold/i.test(document.documentElement.innerHTML.slice(0, 400000))) {
    const html = document.documentElement.innerHTML, dm = new URLSearchParams(location.search).get('domain') || (html.match(/"domain"\\s*:\\s*"([^"]+)"/) || [])[1] || location.hostname.replace(/^(careers|jobs|apply)\\./, '');
    try {
      const r = await fetch('/api/apply/v2/jobs/' + pid + '?domain=' + encodeURIComponent(dm), { credentials: 'include' });
      if (r.ok) { const j = await r.json(); out.hint = { title: j.name || j.posting_name || '', company: j.display_company || j.company || '', location: [].concat(j.locations || j.location || []).slice(0, 3).join(' / '),
        descHtml: j.job_description || j.description || '', type: j.type || '', posted: j.t_create ? new Date(j.t_create * 1000).toISOString().slice(0, 10) : '' }; }
    } catch (e) {}
  }
  return out;
})()`;
async function getJSON(url) {
  const ac = new AbortController(), tm = setTimeout(() => ac.abort(), 12000);
  try {
    const res = await session.fromPartition(READ_PART).fetch(url, { signal: ac.signal, headers: { accept: 'application/json' } });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    return await res.json();
  } finally { clearTimeout(tm); }
}
const looksLikeLogin = r => !r.hint && !r.ld.some(x => /JobPosting/.test(x)) && r.text.length < 2500 && (r.pw || /sign ?in|log ?in|authwall|login|checkpoint/i.test(r.title + ' ' + r.url));
async function readUrl(url) {
  let u; try { u = new URL(String(url)); } catch (e) { return { error: 'That link does not look like a web address.' }; }
  if (!/^https?:$/.test(u.protocol)) return { error: 'Only http and https links can be read.' };
  const t = readTarget(ATS.rewrite(u.href));
  const viaAts = await ATS.read(u.href, getJSON); // known job systems publish the posting as data: exact, and no page load
  if (viaAts) return { ...viaAts, url: u.href, title: viaAts.job.title, text: '', ld: [] };
  const w = new BrowserWindow({ show: false, width: 1280, height: 900, webPreferences: readerPrefs });
  const ua = prepReader(w);
  const grab = () => w.webContents.executeJavaScript(GRAB, true);
  try {
    await Promise.race([w.loadURL(t.href, { userAgent: ua }), sleep(30000).then(() => { throw new Error('The page took too long to load.'); })]);
    let r = await grab();
    // App-style pages fill in after load, and their menus alone can be long. Wait (up to ~15 s) until the page
    // has job-posting words and its text has stopped growing, unless structured job data is already there.
    const done = x => x.hint || x.ld.some(y => /JobPosting/.test(y));
    for (let i = 0, last = -1; i < 20 && !done(r); i++) {
      if (r.sig >= 2 && r.text.length === last) break;
      last = r.text.length; await sleep(750); r = await grab();
    }
    // Postings inside a frame (iCIMS, embedded Greenhouse, some Workday and Taleo sites): read the frame too.
    if (!done(r)) {
      for (const f of w.webContents.mainFrame.framesInSubtree) {
        if (f === w.webContents.mainFrame) continue;
        try {
          const x = await f.executeJavaScript(GRAB, true); // the same reading as the page itself, menus and cookie banners left out
          if (x.sig > r.sig || x.ld.some(y => /JobPosting/.test(y))) r = { ...x, title: x.h1 ? x.title : r.title, frames: r.frames, ghBoard: r.ghBoard || x.ghBoard, frameUrl: x.url };
        } catch (e) {}
      }
    }
    if (looksLikeLogin(r)) return { needsLogin: true, url: u.href, host: u.hostname };
    // A company page that embeds a known job system (iframe, or Greenhouse's ?gh_jid=): ask that system for the data.
    for (const cand of [u.href, r.frameUrl, ...(r.frames || [])].filter(Boolean)) {
      const a = await ATS.read(cand, getJSON, r);
      if (a) { r.ats = a.ats; r.job = a.job; break; }
    }
    r.url = t.orig;
    return r;
  } catch (e) {
    const m = String(e && e.message || '');
    return { error: /ERR_|net::/.test(m) ? "Couldn't open that link. Check it, or your internet connection." : m || "Couldn't open the page." };
  } finally { if (!w.isDestroyed()) w.destroy(); }
}
// A site that insists on sign-in: show the page in a normal window, let the person sign in, then read it once they close the window.
function signInThenRead(url) {
  return new Promise(resolve => {
    let u; try { u = new URL(String(url)); } catch (e) { return resolve({ error: 'That link does not look like a web address.' }); }
    const w = new BrowserWindow({ width: 1100, height: 820, parent: win, title: 'Sign in, then close this window', webPreferences: readerPrefs });
    const ua = prepReader(w);
    w.setMenuBarVisibility(false);
    w.on('page-title-updated', e => { e.preventDefault(); });
    w.loadURL(u.href, { userAgent: ua }).catch(() => {});
    w.on('closed', async () => resolve(await readUrl(u.href)));
  });
}
ipcMain.handle('read-url', (e, url) => readUrl(url));
ipcMain.handle('read-url-signin', (e, url) => signInThenRead(url));

// ---- Follow-ups (Nudge): your Excel outreach tracker stays the master copy.
// The page only ever touches the one .xlsx you picked. Backup copies live in Arachne's own data folder, not next to
// the workbook, so OneDrive doesn't sync dozens of copies. (Copies made by older builds next to the file still show.)
const NCFG = path.join(dir, 'followups.json');
const nPath = () => { try { return JSON.parse(fs.readFileSync(NCFG, 'utf8')).path || null; } catch (e) { return null; } };
const nSetPath = p => { fs.mkdirSync(dir, { recursive: true }); fs.writeFileSync(NCFG, JSON.stringify({ path: p })); };
const nStem = p => path.basename(p).replace(/\.xlsx$/i, '');
const nVdirOld = p => path.join(path.dirname(p), nStem(p) + ' versions');
const nVdir = p => path.join(dir, 'tracker versions', nStem(p) + ' ' + require('crypto').createHash('sha1').update(path.resolve(p)).digest('hex').slice(0, 8));
const KEEP_VERSIONS = 50;
const nLocked = p => { try { const b = path.basename(p); return fs.readdirSync(path.dirname(p)).some(n => n.startsWith('~$') && (n.slice(2) === b || b.endsWith(n.slice(2)))); } catch (e) { return false; } };
const nOk = p => typeof p === 'string' && /\.xlsx$/i.test(p) && fs.existsSync(p);
const pad = n => String(n).padStart(2, '0');
function nSnap(p) {
  const d = new Date(), v = nVdir(p);
  const name = `${nStem(p)} ${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}.${pad(d.getMinutes())}.${pad(d.getSeconds())}.xlsx`;
  fs.mkdirSync(v, { recursive: true });
  fs.copyFileSync(p, path.join(v, name));
  const old = nVersions(p).filter(o => o.dir === v).slice(KEEP_VERSIONS); // keep the newest 50; older ones go to the Trash, not deleted
  for (const o of old) shell.trashItem(path.join(v, o.name)).catch(() => {});
  return name;
}
function nVersions(p) {
  const re = /(\d{4})-(\d{2})-(\d{2}) (\d{2})\.(\d{2})\.(\d{2})\.xlsx$/;
  const out = [];
  for (const d of [nVdir(p), nVdirOld(p)]) { let es = []; try { es = fs.readdirSync(d); } catch (e) { continue; }
    for (const n of es) { const m = re.exec(n); if (m && !out.some(o => o.name === n)) out.push({ name: n, dir: d, when: new Date(+m[1], m[2] - 1, +m[3], +m[4], +m[5], +m[6]).getTime() }); } }
  return out.sort((a, b) => b.when - a.when);
}
const nVer = (p, name) => { if (!(typeof name === 'string' && name === path.basename(name) && /\.xlsx$/i.test(name))) return null; const v = nVersions(p).find(o => o.name === name); return v ? path.join(v.dir, name) : null; };

function nFind() { // look for tracker workbooks (e.g. Job_Tracker.xlsx, Outreach_Tracker.xlsx) in OneDrive, Desktop, Documents, Downloads
  const home = app.getPath('home'), roots = [], found = [], want = /(tracker|outreach|network).*\.xlsx$/i, seen = new Set();
  const add = (r, where, depth) => { try { if (r && fs.existsSync(r) && !roots.some(x => x[0] === r)) roots.push([r, where, depth]); } catch (e) {} };
  for (const v of [process.env.OneDrive, process.env.OneDriveConsumer, process.env.OneDriveCommercial]) add(v, 'OneDrive', 3);
  for (const b of [path.join(home, 'Library', 'CloudStorage'), home]) { try { for (const n of fs.readdirSync(b)) if (/^OneDrive/i.test(n)) add(path.join(b, n), 'OneDrive', 3); } catch (e) {} }
  for (const [n, w] of [['desktop', 'Desktop'], ['documents', 'Documents'], ['downloads', 'Downloads']]) { try { add(app.getPath(n), w, 3); } catch (e) {} }
  const walk = (d, depth, where) => {
    let real; try { real = fs.realpathSync(d); } catch (e) { return; }
    if (seen.has(real)) return; seen.add(real);
    let es; try { es = fs.readdirSync(d, { withFileTypes: true }); } catch (e) { return; }
    for (const e of es) {
      if (e.name.startsWith('.') || e.name.startsWith('~$') || e.name === 'node_modules' || e.name === 'Library') continue;
      const p = path.join(d, e.name);
      let file = e.isFile(), dirn = e.isDirectory();
      if (e.isSymbolicLink()) { try { const st = fs.statSync(p); file = st.isFile(); dirn = st.isDirectory(); } catch (er) { continue; } }
      if (file && want.test(e.name)) found.push({ path: p, where: /onedrive/i.test(p) ? 'OneDrive' : where });
      else if (dirn && depth > 0 && !/ versions$/i.test(e.name)) walk(p, depth - 1, where);
    }
  };
  for (const [r, w, depth] of roots) walk(r, depth, w);
  const uniq = found.filter((f, i) => found.findIndex(g => g.path === f.path) === i);
  return uniq.sort((a, b) => (/outreach|job_?tracker/i.test(path.basename(b.path)) - /outreach|job_?tracker/i.test(path.basename(a.path))) || a.path.localeCompare(b.path));
}

ipcMain.handle('nx-path', () => { const p = nPath(); return nOk(p) ? p : null; });
ipcMain.handle('nx-find', () => nFind());
ipcMain.handle('nx-use', (e, p) => { if (!nOk(p)) return false; nSetPath(p); return true; });
ipcMain.handle('nx-pick', async () => {
  const r = await dialog.showOpenDialog(win, { title: 'Pick your outreach tracker', properties: ['openFile'], filters: [{ name: 'Excel', extensions: ['xlsx'] }] });
  if (r.canceled || !r.filePaths[0] || !nOk(r.filePaths[0])) return null;
  nSetPath(r.filePaths[0]); return r.filePaths[0];
});
ipcMain.handle('nx-stat', () => { const p = nPath(); if (!nOk(p)) return null; return { path: p, mtime: fs.statSync(p).mtimeMs, locked: nLocked(p) }; });
ipcMain.handle('nx-read', () => { const p = nPath(); if (!nOk(p)) return null; return { bytes: fs.readFileSync(p), mtime: fs.statSync(p).mtimeMs, locked: nLocked(p), path: p }; });
ipcMain.handle('nx-write', (e, bytes) => {
  const p = nPath(); if (!nOk(p) || !bytes || !bytes.length) return null;
  const tmp = path.join(path.dirname(p), '.' + path.basename(p) + '.arachne-tmp');
  fs.writeFileSync(tmp, Buffer.from(bytes));
  fs.renameSync(tmp, p); // atomic replace so a crash can't leave half a workbook
  return fs.statSync(p).mtimeMs;
});
ipcMain.handle('nx-snap', () => { const p = nPath(); return nOk(p) ? nSnap(p) : null; });
ipcMain.handle('nx-versions', () => { const p = nPath(); return nOk(p) ? nVersions(p).map(({ name, when }) => ({ name, when })) : []; });
ipcMain.handle('nx-restore', (e, name) => {
  const p = nPath(), v = nOk(p) && nVer(p, name); if (!v || !fs.existsSync(v)) return false;
  nSnap(p); // the current file becomes a version first, so a restore can be undone
  fs.copyFileSync(v, p); return true;
});
ipcMain.handle('nx-open', async (e, name) => {
  const p = nPath(); if (!nOk(p)) return false;
  const t = name ? nVer(p, name) : p; if (!t || !fs.existsSync(t)) return false;
  return (await shell.openPath(t)) === '';
});
ipcMain.on('nx-folder', () => { const p = nPath(); if (!nOk(p)) return; const v = nVdir(p); fs.mkdirSync(v, { recursive: true }); shell.openPath(v); });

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
