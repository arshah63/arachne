/* Nudge (Nudge) inside Arachne.
   Your Excel outreach tracker is the master copy: this page reads it, writes single cells back into it,
   and never stores outreach data in arachne-data.json. Needs the desktop app (window.desk.nx).
   Uses Arachne's globals at call time: S, view, cur, q, render, nav, toast, esc, closeM, chips. */
(() => {
  const X = NudgeCore({ JSZip, DOMParser, XMLSerializer });
  const T_ = Tracker;
  const api = () => (window.desk && window.desk.nx) || null;
  const el = id => document.getElementById(id);
  const N = {
    mode: 'boot', path: null, mtime: 0, locked: false, ignoreLock: false, S: null, T: null, data: null, lists: { rel: [], batch: [] },
    undo: [], redo: [], lastSnap: 0, busy: Promise.resolve(), writing: false, lastSync: 0, err: '', found: null,
    sub: 'today', more: {}, pq: '', pstage: '', psort: 'next', vers: null, slide: 0
  };
  const p2 = n => String(n).padStart(2, '0');
  const fmt = s => { if (!s) return ''; const d = T_.toDate(s); return d.toLocaleDateString(undefined, { month: 'short', day: 'numeric', ...(d.getFullYear() !== new Date().getFullYear() ? { year: 'numeric' } : {}) }); };
  const fmtD = s => T_.toDate(s).toLocaleDateString(undefined, { weekday: 'short' }) + ', ' + fmt(s);
  const pct = (a, b) => (b ? Math.round((100 * a) / b) + '%' : '–');
  const base = p => String(p || '').split(/[\\/]/).pop();
  const tday = () => T_.todaySerial();
  const same = (a, b) => (a ?? '') === (b ?? '') || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) < 1e-9);
  const first = p => String(p.Name).split(' ')[0];
  const store = { get(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }, set(k, v) { try { localStorage.setItem(k, v); } catch (e) {} } };

  // ---------- company matching between jobs (arachne-data.json) and people (Excel) ----------
  const coKey = JobRefs.coKey;
  const jobsAt = co => { const k = coKey(co); return k ? S.jobs.filter(j => coKey(j.company) === k) : []; };
  const peopleAt = co => { const k = coKey(co); return k && N.data ? N.data.list.filter(p => coKey(p.Company) === k) : []; };

  // ---------- load / poll ----------
  function refresh() {
    if (typeof view === 'undefined') return;
    const a0 = document.activeElement, typing = a0 && a0.closest && a0.closest('#app') && /INPUT|TEXTAREA|SELECT/.test(a0.tagName);
    if (view !== 'nudge' && view !== 'contacts') { if (!N.shown && N.mode === 'ready' && !typing) { N.shown = true; render(); if (cur) drawJob(); } else { nav(); refsShown(); } return; }
    const a = document.activeElement;
    if (a && a.closest && a.closest('#app') && /INPUT|TEXTAREA|SELECT/.test(a.tagName)) { nav(); chips(); N.stale = true; return; }
    render(); refsShown();
  }
  async function boot() {
    const nx = api();
    if (!nx) { N.mode = 'nodesk'; return; }
    N.path = await nx.path().catch(() => null);
    if (N.path) { await load(); poll(); reminders(); } else { N.mode = 'setup'; refresh(); }
  }
  async function load(announce) {
    try {
      const r = await api().read();
      if (!r) { N.mode = 'setup'; N.path = null; refresh(); return; }
      const book = await X.open(r.bytes);
      const sg = await X.grid(book, 'Settings').catch(() => null);
      const S2 = T_.settings(sg);
      const hasTiers = !!book.sheets['Company tiers'];
      const T = T_.tiers(hasTiers ? await X.grid(book, 'Company tiers').catch(() => null) : null);
      const sheet = await findSheet(book);
      const data = T_.people(await X.grid(book, sheet), S2, T);
      const lists = { rel: [], batch: [] };
      if (sg) for (const [row, m] of sg) if (row >= 4) { if (typeof m.get('D') === 'string') lists.rel.push(m.get('D')); if (typeof m.get('E') === 'string') lists.batch.push(m.get('E')); }
      Object.assign(N, { mode: 'ready', sheet, hasTiers, newCols: {}, path: r.path, mtime: r.mtime, locked: r.locked, day: tday(), S: S2, T, data, lists, lastSync: Date.now(), err: '' });
      if (!N.locked) N.ignoreLock = false;
      N.fix = await findProblems(book).catch(() => []);
      overlay(true);
      refresh();
      flushPend();
      if (announce && view === 'nudge') toast('Picked up the latest from the file.');
    } catch (e) {
      N.mode = 'error'; N.err = e.message || String(e); refresh();
    }
  }
  // The people sheet: "Contacts", else a tab named like "Outreach…", else any tab with a Name column in row 1.
  async function findSheet(book) {
    const names = Object.keys(book.sheets);
    const hasName = async n => { try { const g = await X.grid(book, n); const h = g.get(1); return !!h && [...h.values()].some(v => typeof v === 'string' && v.trim() === 'Name'); } catch (e) { return false; } };
    const order = [...names.filter(n => n === 'Contacts'), ...names.filter(n => /outreach|contacts|network/i.test(n) && n !== 'Contacts'), ...names];
    for (const n of order) if (await hasName(n)) return n;
    throw new Error(`None of its tabs (${names.join(', ')}) has a "Name" column in row 1, so there's no list of people to read.`);
  }
  function poll() {
    clearInterval(N.pollT);
    N.pollT = setInterval(async () => {
      if (N.writing || !N.path) return;
      try {
        const s = await api().stat(); if (!s) return;
        if (s.mtime !== N.mtime) await load(true);
        else if (s.locked !== N.locked) { N.locked = s.locked; if (!s.locked) { N.ignoreLock = false; flushPend(); } refresh(); }
        else if (N.day !== tday()) { N.day = tday(); refresh(); } // left open overnight: what's due has changed
        else if (N.stale && view === 'nudge') { N.stale = false; refresh(); }
      } catch (e) {}
    }, 4000);
  }
  addEventListener('focus', () => { if (N.path && !N.writing) api().stat().then(s => { if (s && s.mtime !== N.mtime) load(true); }).catch(() => {}); });

  // ---------- follow-ups live in Arachne; Excel keeps the data ----------
  // Check-ins, nudges sent and "leave alone" are Arachne's own records (saved with your jobs), matched to
  // people by name, so Excel can be open and saving at the same time without wiping them. Dates in Excel
  // still count: the later of the two wins. Replies and referrals belong in Excel: they're written there,
  // or held here until Excel closes the file. A value you changed yourself in Excel is never written over.
  const FU_H = ['Nudge 1 sent?', 'Nudge 1 date', 'Nudge 2 sent?', 'Nudge 2 date', 'Nudge 3 sent?', 'Nudge 3 date', 'Last check-in', 'Pause follow-ups?'];
  const PEND_H = ['Connected?', 'Connected date', 'Referrals', 'First referral date', 'Accepted?', 'In touch?', 'Referred for'];
  const nkey = n => String(n ?? '').trim().toLowerCase().replace(/\s+/g, ' ');
  const quietSave = () => { lastStr = JSON.stringify(S); sync(); }; // bookkeeping that shouldn't become an undo step
  // Who a follow-up record belongs to: their LinkedIn URL when the sheet has one, else name + company. Records also
  // remember the name and company they were made under (_n, _c), so they survive a typo fix or a company edit in Excel.
  const liKey = u => { const m = /linkedin\.com\/in\/([^/?#]+)/i.exec(String(u || '')); return m ? 'li:' + decodeURIComponent(m[1]).toLowerCase() : ''; };
  const pid = p => liKey(p['LinkedIn URL']) || nkey(p.Name) + '|' + coKey(p.Company);
  const near = (a, b) => { if (a === b) return true; if (Math.abs(a.length - b.length) > 2) return false; const d = Array.from({ length: b.length + 1 }, (_, i) => i);
    for (let i = 1; i <= a.length; i++) { let prev = d[0]; d[0] = i; for (let j = 1; j <= b.length; j++) { const t = d[j]; d[j] = Math.min(d[j] + 1, d[j - 1] + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1)); prev = t; } } return d[b.length] <= 2; };
  // Find each person's record, moving it to their current key when it was found by an older name or company.
  function fuIndex() {
    const fu = S.fu || {}, L = N.data.list, out = new Map(), used = new Set(); let moved = false;
    const nameCount = new Map(); for (const p of L) nameCount.set(nkey(p.Name), (nameCount.get(nkey(p.Name)) || 0) + 1);
    for (const p of L) { const k = pid(p); if (fu[k]) { out.set(p, k); used.add(k); } }
    const free = () => Object.keys(fu).filter(k => !used.has(k));
    for (const p of L) {
      if (out.has(p)) continue;
      const n = nkey(p.Name), c = coKey(p.Company);
      let k = free().find(k => k === n && nameCount.get(n) === 1)                                   // record from before company was part of the key
        || free().find(k => fu[k]._n === n && nameCount.get(n) === 1)                              // company changed
        || free().find(k => fu[k]._c && fu[k]._c === c && fu[k]._n && near(fu[k]._n, n));          // small fix to the name
      if (!k) continue;
      const nk = pid(p); fu[nk] = { ...fu[k], _n: n, _c: c }; if (nk !== k) delete fu[k]; out.set(p, nk); used.add(nk); moved = true;
    }
    if (moved) quietSave();
    return out;
  }
  let ovSig = '';
  function overlay(force) {
    if (!N.data) return;
    const sig = JSON.stringify([S.fu || {}, (S.pend || []).filter(e => e.state === 'todo')]) + N.mtime + '|' + tday();
    if (!force && sig === ovSig) return; ovSig = sig;
    const td = tday(), fu = S.fu || {}, pend = (S.pend || []).filter(e => e.state === 'todo'), idx = fuIndex();
    for (const p of N.data.list) {
      if (!p._x) { p._x = {}; for (const h of [...FU_H, ...PEND_H]) p._x[h] = p[h] ?? null; }
      else for (const h in p._x) p[h] = p._x[h];
      const f = idx.has(p) ? fu[idx.get(p)] : null;
      p.plan = (f && f._plan) || null;
      if (f) for (const h in f) {
        if (h[0] === '_') continue;
        const v = f[h];
        if (/date|check-in/i.test(h)) p[h] = Math.max(typeof p[h] === 'number' ? p[h] : 0, +v || 0) || null;
        else if (/^Nudge/.test(h)) p[h] = T_.yes(p[h]) || T_.yes(v) ? 'Y' : null;
        else p[h] = v; // pause: Arachne's choice wins
      }
      for (const e of pend) if (e.key === nkey(p.Name)) p[e.h] = e.value;
      T_.derive(p, N.S, N.T, td);
    }
  }
  function fuSet(p, label, vals) {
    S.fu = S.fu || {}; const k = pid(p);
    S.fu[k] = { ...(S.fu[k] || {}), ...vals, _n: nkey(p.Name), _c: coKey(p.Company) };
    save(); N.undo.push({ job: 1, label, at: Date.now() }); N.redo = [];
    overlay(true); render(); toast(label, 1);
  }
  const pendDrop = (key, hs) => { const n = (S.pend || []).length; S.pend = (S.pend || []).filter(e => !(e.key === key && hs.includes(e.h))); return n !== S.pend.length; };
  // Replies and referrals: straight into Excel when it's closed; held (and shown) until then when it's open.
  function dataAct(p, label, pairs) {
    const key = nkey(p.Name), x = p._x || p;
    if (N.locked && !N.ignoreLock) {
      pendDrop(key, pairs.map(a => a[0]));
      for (const [h, v] of pairs) S.pend.push({ key, name: p.Name, h, value: v, before: x[h] ?? null, label, at: Date.now(), state: 'todo' });
      save(); N.undo.push({ job: 1, label, at: Date.now() }); N.redo = [];
      overlay(true); render(); toast(label + ' Excel has the file open, so it goes in when you close it there.', 1);
      return;
    }
    const eds = uniq(pairs.flatMap(([h, v]) => E(p, h, v)));
    commit(label, eds, false, { key, pairs: pairs.map(([h, v]) => ({ h, value: v, before: x[h] ?? null })) });
  }
  function unwrite(list) {
    queue(async () => {
      const book = await fresh(); if (!writable()) return;
      const g = await X.grid(book, N.sheet), nameCol = N.data.col.Name, eds = [];
      for (const e of list) {
        let r = 0; for (const [rr, m] of g) if (rr > 1 && nkey(m.get(nameCol)) === e.key) { r = rr; break; }
        const c = N.data.col[e.h]; if (!r || !c) continue;
        const cur = (g.get(r) || new Map()).get(c) ?? null, want = e.h === 'Connected?' && N.data.alias[e.h] ? 'Yes' : e.value;
        if (same(cur, want)) eds.push({ sheet: N.sheet, ref: c + r, value: e.before, date: T_.DATES.has(e.h) });
      }
      if (!eds.length) return;
      await snapshot(false); for (const d of eds) await X.apply(book, d); await writeOut(book);
      await load();
    });
  }
  // Runs after every read of the file: writes held values once Excel lets go, and puts back a value of
  // ours that Excel's own save reverted. Anything you typed differently in Excel wins and is dropped.
  function flushPend() {
    const list = S.pend || []; if (!list.length || N.flushing) return;
    if (N.locked && !N.ignoreLock) return;
    N.flushing = true;
    queue(async () => {
      let wrote = 0, back = 0;
      try {
        const book = await fresh(); if (N.locked && !N.ignoreLock) return;
        const g = await X.grid(book, N.sheet), hdr = g.get(1) || new Map(), nameCol = N.data.col.Name;
        const rowOf = key => { for (const [r, m] of g) if (r > 1 && nkey(m.get(nameCol)) === key) return r; return 0; };
        const keep = [], eds = [];
        const cell = e => { const r = rowOf(e.key), c = N.data.col[e.h]; return { r, cur: r && c ? (g.get(r) || new Map()).get(c) ?? null : null }; };
        const wantOf = e => e.h === 'Connected?' && N.data.alias[e.h] ? 'Yes' : e.value;
        const matches = (cur, e) => same(cur, wantOf(e)) || (e.h === 'Connected?' && cur !== null && T_.yes(cur) === T_.yes(wantOf(e)));
        // One click is one change: if you changed any part of it in Excel, Excel wins for all of it.
        const bad = new Set(list.filter(e => { const { r, cur } = cell(e); return r && !matches(cur, e) && !(same(cur, e.before) || (cur === null && e.before === null)); }).map(e => e.key + '@' + e.at));
        for (const e of list) {
          if (bad.has(e.key + '@' + e.at)) continue;
          if (Date.now() - e.at > 2 * 3600e3 && e.state === 'written') continue; // watch for Excel saving over it for 2 hours
          const r = rowOf(e.key); if (!r) continue; // person renamed or removed in Excel
          const c = N.data.col[e.h]; const cur = c ? (g.get(r) || new Map()).get(c) ?? null : null;
          const want = e.h === 'Connected?' && N.data.alias[e.h] ? 'Yes' : e.value;
          const isWant = same(cur, want) || (e.h === 'Connected?' && T_.yes(cur) === T_.yes(want));
          if (isWant) { keep.push({ ...e, state: 'written' }); continue; }
          const isBefore = same(cur, e.before) || (cur === null && e.before === null);
          if (!isBefore) continue; // changed in Excel since: Excel wins
          eds.push(...E({ row: r }, e.h, e.value)); keep.push({ ...e, state: 'written' });
          if (e.state === 'todo') wrote++; else back++;
        }
        if (eds.length) { await snapshot(false); for (const d of uniq(eds)) await X.apply(book, d); for (const d of await speedFills(book, eds)) await X.apply(book, d); await writeOut(book); }
        S.pend = keep; quietSave();
        if (wrote) toast(`Excel closed, so ${wrote === 1 ? 'the held change is' : wrote + ' held changes are'} in the file now.`);
        else if (back) toast('Excel saved over a reply or referral from Arachne, so it was put back.');
      } finally { N.flushing = false; }
      if (wrote || back) await load();
    });
  }

  // ---------- writes, undo, versions ----------
  function queue(fn) { N.busy = N.busy.then(fn).catch(e => { N.writing = false; toast('Could not save: ' + (e.message || e)); }); return N.busy; }
  const writable = () => { if (N.locked && !N.ignoreLock) { toast('Excel has the file open. Close it there (or click the status chip), then try again.'); return false; } return true; };
  async function fresh() { const r = await api().read(); N.locked = r.locked; return X.open(r.bytes); } // always edit the newest copy, so Excel's saved edits survive
  async function snapshot(force) { if (!force && Date.now() - N.lastSnap < 10 * 60e3) return; await api().snap(); N.lastSnap = Date.now(); }
  async function writeOut(book) { N.writing = true; try { N.mtime = await api().write(await X.save(book)); } finally { N.writing = false; } }
  // Rows move when you sort or insert in Excel. Before writing, make sure each row still holds the person the
  // edit is for (by name, in the newest copy of the file); follow them if they moved, and stop if they're gone.
  async function placeRows(book, edits) {
    const mine = edits.filter(e => e.sheet === N.sheet && e.who !== undefined && e.who !== null && +String(e.ref).replace(/^[A-Z]+/, '') > 1);
    if (!mine.length) return edits;
    const g = await X.grid(book, N.sheet), nameCol = N.data.col.Name, map = new Map();
    let last = 1; for (const r of g.keys()) last = Math.max(last, r);
    for (const row of new Set(mine.map(e => +String(e.ref).replace(/^[A-Z]+/, '')))) {
      const who = mine.find(e => +String(e.ref).replace(/^[A-Z]+/, '') === row).who, cur = (g.get(row) || new Map()).get(nameCol);
      if (who === '') { if (cur === undefined || cur === null || String(cur).trim() === '') continue; map.set(row, ++last); continue; } // new person: next truly empty row
      if (nkey(cur) === nkey(who)) continue;
      const hits = [...g].filter(([r, m]) => r > 1 && nkey(m.get(nameCol)) === nkey(who)).map(([r]) => r);
      if (hits.length !== 1) { toast(`${who} isn't on row ${row} anymore${hits.length ? ' and appears more than once' : ''}, so nothing was saved. The file was reloaded; try again.`); await load(); return null; }
      map.set(row, hits[0]);
    }
    return map.size ? edits.map(e => { const m = /^([A-Z]+)(\d+)$/.exec(e.ref), r = m && map.get(+m[2]); return r && e.sheet === N.sheet ? { ...e, ref: m[1] + r } : e; }) : edits;
  }
  // The people sheet's columns as problems() needs them.
  const sheetCols = rows => ({ dateCols: [...T_.DATES].map(h => N.data.col[h]).filter(Boolean), speed: N.data.col['Reply speed'], sent: N.data.col['Date sent'], reply: N.data.col['Connected date'], rows });
  // Rows Arachne just wrote that now have both dates but no reply speed: copy the formula down from the row above.
  const speedFills = async (book, edits) => (await X.problems(book, N.sheet, sheetCols(edits.filter(e => e.sheet === N.sheet).map(e => +String(e.ref).replace(/^[A-Z]+/, ''))))).filter(e => e.kind === 'fill');
  const findProblems = book => X.problems(book, N.sheet, sheetCols(N.data.list.map(p => p.row)));
  const repair = () => commit('Repaired the tracker. No dates were changed.', findProblems);
  // `edits` can also be a function that works them out from the newest copy of the file.
  function commit(label, edits, fromRedo, pend) {
    return queue(async () => {
      const book = await fresh(); if (!writable()) return;
      edits = typeof edits === 'function' ? await edits(book) : await placeRows(book, edits); if (!edits || !edits.length) return;
      const before = [], put = async e => { before.push({ sheet: e.sheet, ref: e.ref, raw: await X.rawCell(book, e.sheet, e.ref) }); await X.apply(book, e); };
      await snapshot(false);
      for (const e of edits) await put(e);
      const fills = (await speedFills(book, edits)).filter(e => !edits.some(x => x.sheet === e.sheet && x.ref === e.ref));
      for (const e of fills) await put(e);
      edits = [...edits, ...fills];
      await writeOut(book);
      N.undo.push({ label, before, after: edits, at: Date.now() }); if (N.undo.length > 300) N.undo.shift();
      if (!fromRedo) N.redo = [];
      if (pend) { pendDrop(pend.key, pend.pairs.map(a => a.h)); for (const a of pend.pairs) S.pend.push({ key: pend.key, name: '', ...a, label, at: Date.now(), state: 'written' }); quietSave(); }
      N.undo[N.undo.length - 1].pend = pend;
      await load();
      toast(label, 1);
    });
  }
  function undo() {
    const top = N.undo[N.undo.length - 1];
    if (top && top.job) {
      const had = (S.pend || []).filter(e => e.state === 'written');
      N.undo.pop(); N.redo.push(top); undoS();
      const gone = had.filter(e => !(S.pend || []).some(x => x.key === e.key && x.h === e.h && x.at === e.at));
      if (gone.length) unwrite(gone); // a held reply/referral that already reached Excel: take it back out
      return Promise.resolve();
    }
    return queue(async () => {
      const op = N.undo[N.undo.length - 1];
      if (!op) { toast('Nothing to undo'); return; }
      const book = await fresh(); if (!writable()) return;
      for (const e of op.after) if (!e.kind && !same(await X.getValue(book, e.sheet, e.ref), e.value)) { N.undo.pop(); toast(`Can't undo "${op.label}". That cell changed in Excel since.`); refresh(); return; }
      await snapshot(false);
      for (const b of op.before.slice().reverse()) await X.setRaw(book, b.sheet, b.ref, b.raw);
      await writeOut(book);
      if (op.pend && pendDrop(op.pend.key, op.pend.pairs.map(a => a.h))) quietSave();
      N.undo.pop(); N.redo.push(op);
      await load(); toast('Undone: ' + op.label);
    });
  }
  function redo() {
    const op = N.redo.pop(); if (!op) { toast('Nothing to redo'); return; }
    if (op.job) { N.undo.push(op); redoS(); return; }
    commit(op.label, op.after, true);
  }

  // ---------- edits ----------
  // A column the sheet doesn't have yet (e.g. "Nudge 1 sent?") is added after the last one, header included.
  function colFor(h) {
    let c = N.data.col[h] || N.newCols[h];
    if (!c) { N.data.maxCol++; c = X.colName(N.data.maxCol); N.newCols[h] = c; }
    return c;
  }
  const E = (p, h, v) => {
    const c = colFor(h), out = [];
    if (N.newCols[h] && !N.data.col[h]) out.push({ sheet: N.sheet, ref: c + '1', value: h });
    if (v === 'Y' && N.data.alias[h]) v = 'Yes'; // e.g. the "Response" column holds Yes, not Y
    out.push({ sheet: N.sheet, ref: c + p.row, value: v, date: T_.DATES.has(h), who: p.isNew ? '' : p.Name ?? null });
    return out;
  };
  const byRow = r => N.data && N.data.list.find(p => p.row === +r);
  // Logging a message finishes a scheduled nudge once its day has come. Before that day the nudge stays scheduled.
  const planDue = p => !!p.plan && p.plan.d <= tday();
  const planDone = p => (planDue(p) ? { _plan: null } : {});
  function act(row, kind) {
    const p = byRow(row); if (!p) return;
    const f = first(p);
    if (kind === 'sent') kind = p.stage === 'Accepted' ? 'nudge' : 'checkin'; // "Sent" on a scheduled nudge
    if (kind === 'nudge') { const k = p.fs + 1; if (k > 3) return; fuSet(p, `Logged nudge #${k} to ${f}.`, { [`Nudge ${k} sent?`]: 'Y', [`Nudge ${k} date`]: tday(), ...planDone(p) }); }
    else if (kind === 'checkin') fuSet(p, `Checked in with ${f}.`, { 'Last check-in': tday(), ...planDone(p) });
    else if (kind === 'touch') dataAct(p, `${f} is marked In touch. ${p.plan ? 'Only the nudge you scheduled will come up.' : 'No more nudges for them.'}`, [['In touch?', 'Yes']]);
    else if (kind === 'untouch') dataAct(p, `${f} is back on the follow-up list.`, [['In touch?', null]]);
    else if (kind === 'pause') fuSet(p, `Leaving ${f} alone.`, { 'Pause follow-ups?': 'Y', _plan: null });
    else if (kind === 'unpause') fuSet(p, `${f} is back on the list.`, { 'Pause follow-ups?': null });
    else if (kind === 'accept') dataAct(p, `${f} accepted your request.`, [['Accepted?', 'Yes']]);
    else if (kind === 'unaccept') dataAct(p, `${f} is back to Waiting.`, [['Accepted?', null]]);
    else if (kind === 'green') dataAct(p, `${f} replied.`, [['Connected?', 'Y'], ...(p['Connected date'] ? [] : [['Connected date', tday()]])]);
    else if (kind === 'ref') dataAct(p, `${f} is at ${p.refs + 1} referral${p.refs ? 's' : ''}.`, [['Referrals', p.refs + 1], ...(p['First referral date'] ? [] : [['First referral date', tday()]]),
      ...(p.green ? [] : [['Connected?', 'Y']]), ...(p.green || p['Connected date'] ? [] : [['Connected date', tday()]])]);
  }
  const uniq = eds => eds.filter((e, i) => eds.findIndex(x => x.sheet === e.sheet && x.ref === e.ref) === i);
  function tierEdits(company, tier) {
    const lc = company.trim().toLowerCase(); let r = N.T.rows.get(lc); const ed = [];
    if (!r) { r = N.T.last + 1; ed.push({ sheet: 'Company tiers', ref: 'A' + r, value: company.trim() }); }
    ed.push({ sheet: 'Company tiers', ref: 'B' + r, value: tier || null });
    return ed;
  }
  function setTier(row, tier) { const p = byRow(row); if (p && p.Company) commit(`${p.Company} is now ${tier || 'unrated'}.`, tierEdits(String(p.Company), tier)); }

  // ---------- who referred you for which job ----------
  // Kept in the person's "Referred for" cell in Excel. S.refIds remembers which job each entry means, so renaming a job
  // keeps its referrals. S.refUp notes where tagging a job raised someone's count, so removing the tag can lower it again.
  let refC = null;
  function refMap() {
    if (refC && refC.data === N.data && refC.str === lastStr && refC.sig === ovSig) return refC;
    const by = new Map(), of = new Map(), learn = {}, ids = S.refIds || {};
    for (const p of N.data ? N.data.list : []) {
      const list = JobRefs.split(p['Referred for']).map(text => {
        const hit = JobRefs.find(text, p.Company, S.jobs, ids), j = hit ? hit.j : null;
        if (hit && hit.exact && ids[JobRefs.flat(text)] !== j.id) learn[JobRefs.flat(text)] = j.id;
        if (j) { if (!by.has(j.id)) by.set(j.id, []); if (!by.get(j.id).includes(p)) by.get(j.id).push(p); }
        return { text, j };
      });
      if (list.length) of.set(p, list);
    }
    if (Object.keys(learn).length) { S.refIds = { ...ids, ...learn }; if (JSON.stringify({ ...S, refIds: 0 }) === JSON.stringify({ ...JSON.parse(lastStr || '{}'), refIds: 0 })) quietSave(); }
    return (refC = { by, of, data: N.data, str: lastStr, sig: ovSig });
  }
  const refBy = j => (N.mode === 'ready' && N.data ? refMap().by.get(j.id) || [] : []);
  const refOf = p => refMap().of.get(p) || [];
  const jobNm = j => `${j.title || 'Untitled'}${j.company ? ' at ' + j.company : ''}`;
  // The board and an open job only redraw when a referral changed, so reading the file never disturbs what you're doing.
  let refSig = '';
  function refsShown() {
    const sig = N.data ? JSON.stringify([...refMap().by].map(([id, ps]) => [id, ps.map(p => p.Name)])) : '';
    if (sig === refSig) return; refSig = sig;
    if (view === 'dashboard') return render();
    const a = document.activeElement;
    if (view === 'board' && !(a && a.closest && a.closest('#app') && /INPUT|TEXTAREA|SELECT/.test(a.tagName))) {
      const b = document.querySelector('.board'), x = b ? b.scrollLeft : 0, y = scrollY; render();
      const b2 = document.querySelector('.board'); if (b2) b2.scrollLeft = x; scrollTo(0, y);
    }
    drawBox();
  }
  function drawBox() { const b = el('nx-jobbox'), j = b && cur && S.jobs.find(x => x.id === cur); if (j) b.outerHTML = jobBox(j.company, j); }
  function setRef(p, j, on) {
    const list = refOf(p).filter(x => on || x.j !== j), had = refOf(p).some(x => x.j === j), f = first(p); if (on === had) return;
    const text = on ? JobRefs.text(j, S.jobs, S.refIds) : '', pairs = [], up = { ...(S.refUp || {}) }, k = pid(p) + '|' + j.id;
    if (on) { list.push({ text, j }); S.refIds = { ...(S.refIds || {}), [JobRefs.flat(text)]: j.id }; }
    pairs.push(['Referred for', JobRefs.join(list.map(x => x.text))]);
    let count = p.refsTyped; const u = up[k]; delete up[k];
    if (on && list.length > count) {
      const d = !p.refs && !p['First referral date'] ? tday() : null;
      count = list.length; up[k] = { n: count, d }; pairs.push(['Referrals', count]); if (d) pairs.push(['First referral date', d]);
    } else if (!on && u && u.n === count) { count--; pairs.push(['Referrals', count || null]); if (!count && u.d && u.d === p['First referral date']) pairs.push(['First referral date', null]); }
    S.refUp = up; quietSave();
    const total = Math.max(count, list.length);
    dataAct(p, on ? `${f} referred you for ${jobNm(j)}. ${pairs.length > 1 ? `They're at ${total} referral${total === 1 ? '' : 's'}.` : `Their count stays at ${total}.`}` : `Removed ${f}'s referral for ${jobNm(j)}.`, pairs);
    refsShown();
  }

  // Job panel: who referred you, and a search over everyone in the tracker.
  function refBox(j) {
    const by = refBy(j);
    return `<div class="nxr"><div class="nxr-h"><b>${by.length ? 'Referred by' : 'Did someone refer you?'}</b>${by.map(p => `<span class="nxr-c"><a href="#" onclick="closeM();NX.edit(${p.row});return false" title="Open ${esc(p.Name)}">${esc(p.Name)}</a><button title="Remove this referral" onclick="NX.refSet(${p.row},'${j.id}',0)">✕</button></span>`).join('')}</div>
      <input id="nxr-q" autocomplete="off" placeholder="${by.length ? 'Add someone else' : 'Type the name of who referred you'}" onfocus="NX.refQ('${j.id}',this.value)" oninput="NX.refQ('${j.id}',this.value)" onkeydown="NX.refKey(event)"><div id="nxr-l" class="nxr-l"></div></div>`;
  }
  function refQ(id, v) {
    const j = S.jobs.find(x => x.id === id), box = el('nxr-l'); if (!j || !box) return;
    const qq = v.trim().toLowerCase(), by = refBy(j), co = coKey(j.company), here = p => co && coKey(p.Company) === co;
    const l = N.data.list.filter(p => !by.includes(p) && (qq ? [p.Name, p.Company].some(x => String(x ?? '').toLowerCase().includes(qq)) : here(p)))
      .sort((a, b) => here(b) - here(a) || b.refs - a.refs || b.green - a.green || String(a.Name).localeCompare(String(b.Name))).slice(0, 7);
    const known = new Set(N.data.list.map(p => nkey(p.Name))), cs = (j.contacts || []).map((c, i) => [c, i]).filter(([c]) => c.name && !known.has(nkey(c.name)) && (!qq || c.name.toLowerCase().includes(qq)));
    box.innerHTML = l.map(p => `<button onclick="NX.refSet(${p.row},'${id}',1)"><b>${esc(p.Name)}</b> <span class="m">${esc([p.Role, p.Company].filter(Boolean).join(' at '))}</span></button>`).join('')
      + cs.map(([c, i]) => `<button onclick="NX.refNew('${id}',${i})"><b>${esc(c.name)}</b> <span class="m">saved in this job, adds them to your tracker</span></button>`).join('')
      + (qq ? `<button onclick="NX.refNew('${id}')">＋ Add "${esc(v.trim())}" to your tracker <span class="m">as someone new</span></button>` : '');
  }
  function refNew(id, i) {
    const j = S.jobs.find(x => x.id === id); if (!j) return;
    const c = i === undefined ? { name: el('nxr-q').value.trim() } : j.contacts[i];
    closeM(); edit(0, { Name: c.name, Company: j.company, Role: c.role || null, 'LinkedIn URL': c.linkedin || null, 'Date sent': null, 'Referred for': JobRefs.text(j, S.jobs, S.refIds), Referrals: 1 });
  }
  // Person side: a short window listing your jobs, their company's first.
  function refPick(row) {
    const p = byRow(row); if (!p) return;
    N.rpRow = p.row; N.rpWho = p.Name;
    $('#modal').innerHTML = `<div class="ov" onclick="if(event.target==this)closeM()"><div class="md"><div class="mh"><h3 style="margin:0">Which job did ${esc(p.Name)} refer you for?</h3><button class="g" onclick="closeM()" title="Close">✕</button></div>
      <input id="nxr-pq" autocomplete="off" placeholder="🔍 Search your jobs by title or company" oninput="NX.refPQ(this.value)" onkeydown="NX.refKey(event)" style="width:100%"><div id="nxr-l" class="nxr-l"></div></div></div>`;
    refPQ(''); setTimeout(() => { const e = el('nxr-pq'); if (e) e.focus(); });
  }
  function jobHits(v, company, skip) {
    const w = v.toLowerCase().split(/\s+/).filter(Boolean), co = coKey(company), here = j => co && coKey(j.company) === co;
    return S.jobs.filter(j => !skip.includes(j) && w.every(x => `${j.title} ${j.company} ${j.jobId || ''} ${colName(j.col)}`.toLowerCase().includes(x)))
      .sort((a, b) => here(b) - here(a) || String(b.added || '').localeCompare(String(a.added || '')));
  }
  const jobBtn = (j, on) => `<button onclick="${on}"><b>${esc(j.title || 'Untitled')}</b> <span class="m">${esc([j.company, colName(j.col), j.location].filter(Boolean).join(' · '))}</span></button>`;
  function refPQ(v) {
    const p = byRow(N.rpRow), box = el('nxr-l'); if (!p || !box) return;
    const l = jobHits(v, p.Company, refOf(p).map(x => x.j)), more = l.length - 12;
    box.innerHTML = l.slice(0, 12).map(j => jobBtn(j, `NX.refPicked('${j.id}')`)).join('') + (more > 0 ? `<p class="m">${more} more. Type to narrow it down.</p>` : '') || `<p class="m">${S.jobs.length ? 'No job matches.' : 'No jobs on your board yet. Add the job first, then come back.'}</p>`;
  }
  function refPicked(id) {
    const p = byRow(N.rpRow), j = S.jobs.find(x => x.id === id); closeM();
    if (!p || p.Name !== N.rpWho || !j) { toast('The tracker changed while you were choosing. Try again.'); return; }
    setRef(p, j, true);
  }
  const refKey = e => { if (e.key === 'Enter') { e.preventDefault(); const b = document.querySelector('#nxr-l button'); if (b) b.click(); } };
  const refLine = p => { const l = refOf(p); return l.length ? `<div class="nxr-t">🤝 Referred you for ${l.map(x => x.j ? `<a href="#" onclick="event.stopPropagation();openJob('${x.j.id}');return false">${esc(jobNm(x.j))}</a>` : esc(x.text)).join(', ')}</div>` : ''; };
  // On a board card.
  function jobBadge(j) { const by = refBy(j); return by.length ? `<div class="nxr-b" title="Referred by ${esc(by.map(p => p.Name).join(', '))}">🤝 Referred by ${esc(by[0].Name)}${by.length > 1 ? ` +${by.length - 1}` : ''}</div>` : ''; }

  // ---------- counts ----------
  function due() {
    overlay();
    const l = [...(N.data ? N.data.list : []), ...jobItems()];
    return { late: l.filter(p => p.status === 'Late').length, today: l.filter(p => p.status === 'Today').length, week: l.filter(p => p.status === 'This week').length };
  }
  function reminders() {
    clearInterval(N.remT);
    let launch = true;
    const tick = () => {
      planNote(launch); launch = false;
      if (store.get('arachne.nudge.remind') !== '1' || typeof Notification === 'undefined') return;
      const now = new Date(), key = `${now.getFullYear()}-${now.getMonth()}-${now.getDate()}`;
      if (now.getHours() < 9 || store.get('arachne.nudge.notified') === key) return;
      const { late, today } = due(); if (!late && !today) return;
      const pp = N.data ? N.data.list.filter(p => p.status === 'Late' || p.status === 'Today').length : 0, jj = late + today - pp;
      const top = N.data && N.data.list.filter(p => p.status === 'Late' || p.status === 'Today').sort((a, b) => b.overdue - a.overdue)[0];
      const n = new Notification('Arachne · Nudge', { body: [pp ? `${pp} ${pp === 1 ? 'person' : 'people'} to nudge` : '', jj ? `${jj} job${jj === 1 ? '' : 's'} to apply to` : ''].filter(Boolean).join(' and ') + ` today${late ? `, ${late} late` : ''}.${top ? ` Start with ${top.Name}${top.Company ? ` at ${top.Company}` : ''}.` : ''}` });
      n.onclick = () => { window.focus(); show('today'); };
      store.set('arachne.nudge.notified', key);
    };
    tick(); N.remT = setInterval(tick, 15 * 60e3);
  }
  // Nudges you scheduled get their own notification on the day, with or without the daily reminder: at launch, or from
  // 9 AM if Arachne is already open. If Arachne was closed that day, it comes the next time you open it. Once each.
  const planKey = p => pid(p) + '@' + p.plan.d;
  const planSeen = () => { try { return JSON.parse(store.get('arachne.nudge.planned')) || []; } catch (e) { return []; } };
  function planNote(launch) {
    if (!N.data || typeof Notification === 'undefined' || (!launch && new Date().getHours() < 9)) return;
    overlay();
    const seen = planSeen(), l = N.data.list.filter(p => planDue(p) && !seen.includes(planKey(p))); if (!l.length) return;
    const p = l[0], n = new Notification(l.length === 1 ? `Nudge ${p.Name} today` : `${l.length} scheduled nudges to send`, { body: l.length === 1 ? p.plan.why || `You scheduled this for ${fmtD(p.plan.d)}.` : l.slice(0, 4).map(x => x.Name).join(', ') + (l.length > 4 ? ` and ${l.length - 4} more` : '') });
    n.onclick = () => { window.focus(); N.tq = ''; N.show = 'all'; show('today'); };
    store.set('arachne.nudge.planned', JSON.stringify([...seen, ...l.map(planKey)].slice(-200)));
  }
  function toggleRemind() {
    const on = store.get('arachne.nudge.remind') === '1';
    store.set('arachne.nudge.remind', on ? '0' : '1');
    toast(on ? 'Daily reminder off.' : "Daily reminder on. You'll get one note a day after 9 AM while Arachne is open.");
    reminders(); render();
  }

  // ---------- page ----------
  const SUBS = [['today', 'Today'], ['people', 'People'], ['insights', "What's working"], ['history', 'History']];
  function show(s) { view = 'nudge'; N.sub = s; render(); }
  function page() {
    overlay();
    const nx = api(), ready = nx && N.mode === 'ready';
    if (!ready) N.sub = 'today';
    const tabs = ready ? SUBS : SUBS.slice(0, 1);
    let chip = '';
    if (ready) chip = N.locked && !N.ignoreLock
      ? `<button class="nx-st warn" onclick="NX.lock()" title="Click to edit anyway">● Open in Excel, read-only here</button>`
      : `<button class="nx-st" onclick="NX.reload(1)" title="${esc(N.path)}. Click to reload.">● Synced ${p2(new Date(N.lastSync).getHours())}:${p2(new Date(N.lastSync).getMinutes())}</button>`;
    const held = (S.pend || []).filter(e => e.state === 'todo').length;
    if (ready && held && N.locked && !N.ignoreLock) chip = `<span class="nx-st" title="Replies and referrals you logged while Excel had the file open. They go in when you close it there.">● ${held} change${held > 1 ? 's' : ''} waiting for Excel to close</span>` + chip;
    const body = { today: today, people: people, insights: insights, history: history }[N.sub]();
    return `<div class="bar"><div class="tabs nx-tabs">${tabs.map(([k, l]) => `<button class="${k === N.sub ? 'on' : ''}" onclick="NX.show('${k}')">${l}</button>`).join('')}</div>
      <span style="flex:1"></span>${chip}${ready ? `<button onclick="NX.excel()" title="Open the tracker in Excel">Open in Excel</button><button class="p" onclick="NX.edit()">＋ Add someone</button>` : ''}</div>${ready ? fixBox() : ''}${body}`;
  }
  function fixBox() {
    const n = k => (N.fix || []).filter(e => e.kind === k).length, d = n('format'), f = n('fill');
    const l = [d && `${d} date${d > 1 ? 's' : ''} show${d > 1 ? '' : 's'} as a plain number`, f && `${f} repl${f > 1 ? 'ies have' : 'y has'} no reply speed`, n('view') && 'the sheet is showing formulas in place of their results'].filter(Boolean);
    return l.length ? `<div class="box"><b>Your tracker needs a small repair</b><p class="m">In Excel, ${esc(l.length > 1 ? l.slice(0, -1).join(', ') + ' and ' + l[l.length - 1] : l[0])}. The repair doesn't change any dates, and you can undo it.</p><button class="p" onclick="NX.repair()">Fix it</button></div>` : '';
  }
  function trackerBox() { // shown under Today when the outreach tracker isn't connected
    const nx = api();
    if (!nx) return `<div class="box"><b>Outreach needs the desktop app</b><p class="m">People to nudge come from your Excel outreach tracker, which a browser can't reach. Open Arachne from the desktop app to see them here too.</p></div>`;
    if (N.mode === 'boot') return `<p class="m">Opening your outreach tracker…</p>`;
    if (N.mode === 'error') return `<div class="box"><b>Couldn't read ${esc(base(N.path))}</b><p class="m">${esc(N.err)}</p><div class="ra"><button class="p" onclick="NX.reload()">Try again</button><button onclick="NX.choose()">Use a different file</button></div></div>`;
    return setupHTML();
  }
  function setupHTML() {
    if (!N.found) { if (!N.finding) { N.finding = true; api().find().then(f => { N.found = f; N.finding = false; refresh(); }).catch(() => { N.found = []; N.finding = false; refresh(); }); } return `<p class="m">Looking for your tracker workbook…</p>`; }
    const f = N.found;
    return `<div class="box"><b>Connect your outreach tracker</b>
      <p class="m">Nudge reads and writes your Excel tracker directly. Excel stays the master copy: Arachne changes only the cells you log here, and keeps one backup copy of the file in Arachne's own folder (not in OneDrive).</p>
      ${f.length ? f.map((x, i) => `<div class="nx-card"><div style="flex:1;min-width:0"><b>${esc(base(x.path))}</b><div class="m">${esc(x.where)} · ${esc(x.path)}</div></div><button class="p" onclick="NX.use(${i})">Use this one</button></div>`).join('')
        : `<p class="m">No tracker workbook found in OneDrive, Desktop, Documents or Downloads. Use Choose a file… to pick it.</p>`}
      <div class="ra"><button ${f.length ? '' : 'class="p"'} onclick="NX.choose()">Choose a file…</button><button onclick="NX.rescan()">Look again</button></div></div>`;
  }

  // ---------- Today ----------
  function jobsChip(p) {
    const n = p.Company ? jobsAt(p.Company).length : 0;
    return n ? `<a href="#" class="tag nx-jl" onclick="NX.jobs(${p.row});return false" title="Show these jobs on the board">💼 ${n} job${n > 1 ? 's' : ''} here</a>` : '';
  }
  function cardHTML(p) {
    const li = typeof p['LinkedIn URL'] === 'string' && /^https:\/\//.test(p['LinkedIn URL']) ? ` · <a href="${esc(p['LinkedIn URL'])}" target="_blank" rel="noopener">LinkedIn ↗</a>` : '';
    const when = p.status === 'Late' ? `${p.overdue} day${p.overdue === 1 ? '' : 's'} late` : p.status === 'Today' ? 'Due today' : p.plan ? `📅 ${fmtD(p.next)}` : p.next ? `Due ${fmt(p.next)}` : p.label;
    const last = p.last ? `last touch ${fmt(p.last)}` : 'no dates on file yet';
    const main = planDue(p) ? `<button class="p" onclick="NX.act(${p.row},'sent')" title="Logs that you messaged them today">Sent ✓</button>${p.green ? `<button onclick="NX.act(${p.row},'ref')">+1 referral</button>` : `<button onclick="NX.act(${p.row},'green')">They replied</button>`}`
      : p.stage === 'Waiting' ? `<button class="p" onclick="NX.act(${p.row},'accept')">They accepted</button><button onclick="NX.act(${p.row},'green')">They replied</button>`
      : p.stage === 'Accepted'
      ? `<button class="p" onclick="NX.act(${p.row},'nudge')">Sent ${p.fs === 2 ? 'last nudge' : 'nudge #' + (p.fs + 1)}</button><button onclick="NX.act(${p.row},'green')">They replied</button>${accMark(p) ? `<button class="g" onclick="NX.act(${p.row},'unaccept')" title="Move them back to Waiting">Not accepted yet</button>` : ''}`
      : `<button class="p" onclick="NX.act(${p.row},'checkin')">Checked in</button><button onclick="NX.act(${p.row},'ref')">+1 referral</button>`;
    return `<div class="nx-card nx-${esc(p.status.replace(' ', ''))}"><div style="flex:1;min-width:0">
      <div><b>${esc(p.Name)}</b> <span class="nx-chip nx-${esc((p.status || p.tone).replace(' ', ''))}">${esc(when)}</span></div>
      <div class="m">${esc([p.Role, p.Company].filter(Boolean).join(' at '))}${p.Relation ? ' · ' + esc(p.Relation) : ''}${li}</div>
      <div style="margin-top:4px">${p.plan ? `📅 <b>${esc(p.action)}</b>` : p.action ? `Send: <b>${esc(p.action)}</b>` : p.stage === 'Paused' ? 'Left alone' : 'Nothing due'} <span class="m">(${esc(last)})</span> ${jobsChip(p)}</div>${refLine(p)}</div>
      <div class="nx-acts">${main}<button onclick="NX.schedule(${p.row})" title="Pick the day Arachne reminds you">📅 ${p.plan ? 'Reschedule' : 'Schedule'}</button><button onclick="NX.refPick(${p.row})" title="Record which job they referred you for">Referred me for…</button>${p.inTouch ? `<button class="g" onclick="NX.act(${p.row},'untouch')" title="Start suggesting follow-ups again">Not in touch</button>` : `<button class="g nx-touch" onclick="NX.act(${p.row},'touch')" title="You talk regularly: stop nudging">✓ In touch</button>`}<button class="g" onclick="NX.edit(${p.row})">Open</button><button class="g" onclick="NX.act(${p.row},'pause')" title="No more reminders for this person">Leave alone</button></div>${p.plan && p.plan.msg ? `<div class="nx-pm"><span>${esc(p.plan.msg)}</span><button onclick="NX.scCopy(${p.row})">Copy message</button></div>` : ''}</div>`;
  }
  // ---------- Scheduled nudges: you pick the day, what it's about and (if you like) the message ----------
  // Kept with the person's follow-up record as _plan, one per person.
  function schedule(row) {
    const p = row ? byRow(row) : null, pl = p && p.plan;
    N.sc = { row: p ? p.row : 0, who: p ? p.Name : '' };
    const t = tday(), chip = (d, l) => `<button type="button" data-d="${serToISO(d)}" onclick="NX.scDay('${serToISO(d)}')">${esc(l)}</button>`;
    $('#modal').innerHTML = `<div class="ov" onclick="if(event.target==this)closeM()"><div class="md nxs" onkeydown="NX.scKey(event)"><div class="mh"><h3 style="margin:0" id="nxs-t"></h3><button class="g" onclick="closeM()" title="Close">✕</button></div>
      <div id="nxs-who"${p ? ' hidden' : ''}><label for="nxs-q">Who</label><input id="nxs-q" autocomplete="off" placeholder="🔍 Search your tracker by name or company" oninput="NX.scFind(this.value)"><div id="nxr-l" class="nxr-l"></div></div>
      <label for="nxs-d">Remind me on</label><div class="nxs-days">${[1, 2, 3, 4, 5, 6, 7].map(k => chip(t + k, k === 1 ? 'Tomorrow' : fmtD(t + k))).join('')}${chip(t + 14, 'In 2 weeks')}<input id="nxs-d" type="date" min="${serToISO(t)}" value="${pl ? serToISO(pl.d) : ''}" oninput="NX.scDay(this.value)"></div>
      <label for="nxs-w">What it's about</label><input id="nxs-w" autocomplete="off" placeholder="Ask how the talk about my application went" value="${esc(pl ? pl.why : '')}">
      <label for="nxs-m">Message to send <span class="m">optional, ready to copy on the day</span></label><textarea id="nxs-m" rows="4">${esc(pl ? pl.msg : '')}</textarea>
      <div class="mf">${pl ? `<button onclick="NX.scDrop()" style="margin-right:auto">Remove</button>` : ''}<button onclick="closeM()">Cancel</button><button class="p" onclick="NX.scSave()">${pl ? 'Save' : 'Schedule'}</button></div></div></div>`;
    scTitle(); scDay(el('nxs-d').value);
    if (!p) scFind(''); setTimeout(() => { const e = el(p ? 'nxs-w' : 'nxs-q'); if (e) e.focus(); });
  }
  function scTitle() { el('nxs-t').textContent = N.sc.row ? `Schedule a nudge to ${N.sc.who}` : 'Schedule a nudge'; }
  function scDay(v) { el('nxs-d').value = v; document.querySelectorAll('.nxs-days button').forEach(b => b.classList.toggle('on', b.dataset.d === v)); }
  function scFind(v) {
    const w = v.toLowerCase().split(/\s+/).filter(Boolean), box = el('nxr-l');
    const l = w.length ? N.data.list.filter(p => w.every(x => `${p.Name} ${p.Company ?? ''} ${p.Role ?? ''}`.toLowerCase().includes(x))) : [];
    box.innerHTML = l.slice(0, 6).map(p => `<button onclick="NX.scPick(${p.row})"><b>${esc(p.Name)}</b> <span class="m">${esc([p.Role, p.Company].filter(Boolean).join(' at '))}${p.plan ? ` · 📅 ${esc(fmtD(p.plan.d))}` : ''}</span></button>`).join('') + (l.length > 6 ? `<p class="m">${l.length - 6} more. Type to narrow it down.</p>` : '') || (w.length ? '<p class="m">No one in your tracker matches.</p>' : '');
  }
  function scPick(row) {
    const p = byRow(row); if (!p) return;
    if (p.plan) return schedule(row); // they already have one: open it instead of writing over it
    N.sc = { row: p.row, who: p.Name }; el('nxs-who').hidden = true; scTitle(); el('nxs-w').focus();
  }
  function scWho() {
    const p = byRow(N.sc.row); if (p && p.Name === N.sc.who) return p;
    toast(N.sc.row ? 'The tracker changed while you were choosing. Close this and try again.' : 'Pick who to nudge first.'); return null;
  }
  function scSave() {
    const p = scWho(); if (!p) return;
    const d = isoToSer(el('nxs-d').value); if (!d) { toast('Pick a day first.'); return; }
    if (d < tday()) { toast('That day has passed. Pick today or later.'); return; }
    const plan = { d, why: el('nxs-w').value.trim(), msg: el('nxs-m').value.trim() };
    closeM(); setPlan(p, plan);
  }
  function setPlan(p, plan) { fuSet(p, plan ? `Arachne will remind you to nudge ${first(p)} ${plan.d === tday() ? 'today' : 'on ' + fmtD(plan.d)}.` : `Removed the scheduled nudge to ${first(p)}.`, { _plan: plan }); }
  function scDrop() { const p = scWho(); if (!p) return; closeM(); setPlan(p, null); }
  const scKey = e => { if (e.key === 'Escape') { e.preventDefault(); closeM(); } else if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) { e.preventDefault(); scSave(); } else if (e.key === 'Enter' && e.target.id === 'nxs-q') { e.preventDefault(); const b = document.querySelector('#nxr-l button'); if (b) b.click(); } };
  async function scCopy(row) {
    const p = byRow(row); if (!p || !p.plan) return;
    try { await navigator.clipboard.writeText(p.plan.msg); toast('Message copied. Paste it into LinkedIn, then click Sent ✓.'); } catch (e) { toast("Couldn't copy the message. Select it on the card and copy it by hand."); }
  }
  // ---------- Job nudges (from Arachne's own jobs, saved in arachne-data.json) ----------
  const isoSer = v => { const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(v || ''); return m ? Math.round((Date.UTC(+m[1], m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)) / 864e5) : null; };
  const tsSer = v => { const d = new Date(v); return isNaN(d) ? null : Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - Date.UTC(1899, 11, 30)) / 864e5); };
  const serIso = s => serToISO(s);
  const stOf = (next, t, win = 7) => next < t ? 'Late' : next === t ? 'Today' : next - t <= win ? 'This week' : 'Later';
  const appliedCol = () => S.cols.find(c => /^applied$/i.test(c.name)) || S.cols[1] || S.cols[0];
  const savedCol = c => c && (c.id === S.cols[0].id || /saved|wish/i.test(c.name)) && !/^applied$/i.test(c.name);
  function jobItems() {
    const t = tday(), out = [], ad = +S.set.applyDays || 3;
    for (const j of S.jobs) {
      const col = colOf(j), dl = isoSer(j.deadline), snooze = isoSer(j.snooze);
      if (savedCol(col) && !j.applied) { // saved but not applied yet: apply within N days of saving, before the deadline
        let next = (tsSer(j.added) ?? t) + ad;
        if (dl !== null) next = Math.min(next, dl - 1);
        if (snooze !== null) next = Math.max(next, snooze);
        const why = dl !== null && dl < t ? `deadline passed ${fmt(dl)}` : dl !== null ? `apply by ${fmt(dl)}` : `saved ${fmt(tsSer(j.added))}`;
        out.push({ kind: 'apply', j, next, why, star: j.star, dl });
      }
    }
    for (const x of out) { x.status = stOf(x.next, t); x.overdue = x.next < t ? t - x.next : 0; x.score = x.star ? 50 : 0; }
    return out;
  }
  function jobCard(x) {
    const j = x.j, when = x.status === 'Late' ? `${x.overdue} day${x.overdue === 1 ? '' : 's'} late` : x.status === 'Today' ? 'Due today' : `Due ${fmt(x.next)}`;
    const ppl = j.company ? peopleAt(j.company) : [], refs = ppl.reduce((s, p) => s + p.refs, 0);
    const pc = ppl.length ? `<a href="#" class="tag" onclick="NX.company(${esc(JSON.stringify(String(j.company)))});return false" title="Your outreach at ${esc(j.company)}">🤝 ${ppl.length} contact${ppl.length > 1 ? 's' : ''}${refs ? ` · ${refs} referral${refs > 1 ? 's' : ''}` : ''}</a>` : '';
    const post = isUrl(j.url) ? `<a class="nx-lnk" href="${esc(j.url)}" target="_blank" rel="noopener">Posting ↗</a>` : '';
    const what = 'Apply';
    const main = `<button class="p" onclick="NX.job('${j.id}','applied')">Applied ✓</button>${post}<button onclick="NX.job('${j.id}','snooze')" title="Ask again in 3 days">Later</button>`;
    return `<div class="nx-card nx-job nx-${esc(x.status.replace(' ', ''))}"><div style="flex:1;min-width:0">
      <div><span class="nx-kind">💼 Job</span> <b>${esc(j.title || 'Untitled')}</b> <span class="nx-chip nx-${esc(x.status.replace(' ', ''))}">${esc(when)}</span>${j.star ? ' ★' : ''}</div>
      <div class="m">${esc([j.company, j.location].filter(Boolean).join(' · '))} · ${esc(colName(j.col))}</div>
      <div style="margin-top:4px">Do: <b>${esc(what)}</b> <span class="m">(${esc(x.why)})</span> ${pc}</div></div>
      <div class="nx-acts">${main}<button class="g" onclick="openJob('${j.id}')">Open</button></div></div>`;
  }
  function jobAct(id, kind) {
    const j = S.jobs.find(x => x.id === id); if (!j) return;
    const nm = j.title || 'job';
    if (kind === 'applied') { const c = appliedCol(); moveJob(j, c.id); if (!j.applied) j.applied = today(); N.undo.push({ job: 1, label: `Applied to ${nm}.`, at: Date.now() }); render(); toast(`Applied to ${nm}. Moved to ${c.name}.`, 1); }
    else if (kind === 'snooze') { j.snooze = serIso(tday() + 3); N.undo.push({ job: 1, label: `Snoozed ${nm}.`, at: Date.now() }); render(); toast(`${nm} comes back in 3 days.`, 1); }
    N.redo = [];
  }

  // ---------- Clean up: delete saved jobs you never applied to ----------
  const ageDays = j => tday() - (tsSer(j.added) ?? tday());
  function cleanup(days) {
    days = Math.max(0, Math.round(+days || 0)); N.cleanDays = days;
    const list = S.jobs.filter(j => savedCol(colOf(j)) && !j.applied && ageDays(j) > days).sort((a, b) => ageDays(b) - ageDays(a));
    $('#modal').innerHTML = `<div class="ov" onclick="if(event.target==this)closeM()"><div class="md"><div class="mh"><h3 style="margin:0">Clean up jobs you never applied to</h3><button class="g" onclick="closeM()">✕</button></div>
      <p class="m">Saved jobs with no application, saved more than <input type="number" min="0" style="width:70px" value="${days}" onchange="NX.cleanup(this.value)"> days ago.</p>
      ${list.length ? `<p class="m"><button class="g" onclick="document.querySelectorAll('.nx-cj').forEach(c=>c.checked=true)">Select all</button> · <button class="g" onclick="document.querySelectorAll('.nx-cj').forEach(c=>c.checked=false)">None</button></p>
      <div style="max-height:50vh;overflow:auto">${list.map(j => `<label class="atl"><input type="checkbox" class="nx-cj" value="${j.id}" checked><span><b>${esc(j.title || 'Untitled')}</b> <span class="m">${esc(j.company)} · saved ${ageDays(j)} days ago${j.deadline ? ' · deadline ' + esc(j.deadline) : ''}${j.star ? ' · ★' : ''}</span></span></label>`).join('')}</div>`
        : `<p class="m">Nothing older than ${days} days. You're tidy.</p>`}
      <div class="mf"><button onclick="closeM()">Cancel</button>${list.length ? `<button class="p" onclick="NX.cleanGo()">Delete selected</button>` : ''}</div></div></div>`;
  }
  function cleanGo() {
    const ids = new Set([...document.querySelectorAll('.nx-cj:checked')].map(c => c.value));
    if (!ids.size) { toast('Nothing selected.'); return; }
    S.jobs = S.jobs.filter(j => !ids.has(j.id));
    N.undo.push({ job: 1, label: `Deleted ${ids.size} unapplied job${ids.size > 1 ? 's' : ''}.`, at: Date.now() }); N.redo = [];
    closeM(); render(); toast(`Deleted ${ids.size} job${ids.size > 1 ? 's' : ''} you never applied to.`, 1);
  }

  // ---------- Today: people and jobs in one list ----------
  function today() {
    const ready = N.mode === 'ready' && N.data, show = N.show || 'all';
    const P = ready ? N.data.list.filter(p => p.status).map(p => ({ kind: 'person', p, status: p.status, overdue: p.overdue, score: p.score, next: p.next })) : [];
    const Jx = jobItems();
    const all = [...(show === 'jobs' ? [] : P), ...(show === 'people' ? [] : Jx)];
    const cnt = s => all.filter(x => x.status === s).length;
    const late = cnt('Late'), td = cnt('Today'), week = cnt('This week'), n = late + td;
    const plan = x => !!(x.p && x.p.plan);
    const g = s => all.filter(x => x.status === s && !plan(x)).sort((a, b) => b.overdue - a.overdue || (a.next ?? 0) - (b.next ?? 0) || b.score - a.score);
    const planned = all.filter(plan).sort((a, b) => a.next - b.next || b.score - a.score), isDue = x => planDue(x.p);
    const group = (label, l) => (l.length ? `<h3 class="nx-grp">${label} <span class="cnt">${l.length}</span></h3>` + l.map(x => cardHTML(x.p)).join('') : '');
    let html = group('📅 Scheduled by you, ready to send', planned.filter(isDue));
    for (const [s, label] of [['Late', 'Late, oldest first'], ['Today', 'Due today'], ['This week', 'Coming up this week']]) {
      const list = g(s); if (!list.length) continue;
      const lim = N.more[s] ? list.length : 25;
      html += `<h3 class="nx-grp">${esc(label)} <span class="cnt">${list.length}</span></h3>` + list.slice(0, lim).map(x => x.kind === 'person' ? cardHTML(x.p) : jobCard(x)).join('');
      if (list.length > lim) html += `<button class="add" onclick="NX.more('${s}')">Show all ${list.length}</button>`;
    }
    html += group('📅 Scheduled ahead', planned.filter(x => !isDue(x)));
    const noDate = ready ? N.data.list.filter(p => p.status === 'Today' && !p.last && !p.plan).length : 0;
    const remind = store.get('arachne.nudge.remind') === '1';
    const pj = Jx.filter(x => x.status === 'Late' || x.status === 'Today').length, pp = P.filter(x => x.status === 'Late' || x.status === 'Today').length;
    const seg = [['all', 'Everything'], ['people', `People${ready ? ' · ' + pp : ''}`], ['jobs', `Jobs · ${pj}`]].map(([k, l]) => `<button class="${k === show ? 'on' : ''}" onclick="NX.only('${k}')">${l}</button>`).join('');
    return `<main><div class="kpi">${[['Waiting on you', n, '#D62839'], ['Late', late, '#B81F2F'], ['Due today', td, '#1F4DB8'], ['This week', week, '#22A6C9']].map(x => `<div class="k" style="border-top:3px solid ${x[2]}"><div class="m">${x[0]}</div><div class="n">${x[1]}</div></div>`).join('')}</div>
      <div class="nx-seg"><input id="nx-tq" class="nx-tq" placeholder="🔍 Find anyone to nudge" value="${esc(N.tq || '')}" oninput="NX.tq(this.value)">${seg}<span style="flex:1"></span>${ready ? `<button class="g" onclick="NX.schedule()" title="Pick a person and the day to be reminded">📅 Schedule a nudge</button>` : ''}<button class="g" onclick="NX.cleanup(${N.cleanDays ?? 30})" title="Delete saved jobs you never applied to">🧹 Clean up old jobs</button>${typeof Notification !== 'undefined' ? `<button class="g" onclick="NX.remind()">${remind ? '🔔 Daily reminder on' : '🔕 Remind me every morning'}</button>` : ''}</div>
      <p class="m">${noDate && show !== 'jobs' ? `${noDate} of today's people have no dates on file. They show as due today until you log something. ` : ''}Saved jobs you haven't applied to come up ${+S.set.applyDays || 3} days after you save them (sooner if the deadline is close). Change that in Settings.</p>
      <div id="nx-tres">${tqHTML()}</div><div id="nx-tday"${(N.tq || '').trim() ? ' hidden' : ''}>${html || `<div class="empty"><b>All caught up.</b><p class="m">People and jobs come back here when it's their turn.</p></div>`}</div>
      ${ready || show === 'jobs' ? '' : trackerBox()}</main>`;
  }

  // Search on Today: anyone in the tracker, due or not, with the same buttons as a Today card.
  function tqHTML() {
    const qq = (N.tq || '').trim().toLowerCase(); if (!qq || !N.data) return '';
    const k = coKey(qq), hits = N.data.list.filter(p => [p.Name, p.Company, p.Role, p.Relation, p.Notes].some(v => String(v ?? '').toLowerCase().includes(qq)) || (k && coKey(p.Company) === k))
      .sort((a, b) => (String(a.Name).toLowerCase().startsWith(qq) ? 0 : 1) - (String(b.Name).toLowerCase().startsWith(qq) ? 0 : 1) || (a.next ?? 1e9) - (b.next ?? 1e9) || String(a.Name).localeCompare(String(b.Name)));
    return `<h3 class="nx-grp">Matching "${esc(N.tq.trim())}" <span class="cnt">${hits.length}</span></h3>` + (hits.length ? hits.slice(0, 40).map(p => cardHTML(p)).join('') + (hits.length > 40 ? `<p class="m">Showing 40 of ${hits.length}. Keep typing to narrow it down.</p>` : '') : `<div class="empty"><b>No one matches.</b><p class="m">Search by name, company, role or notes.</p></div>`);
  }
  function tq(v) { N.tq = v; const r = el('nx-tres'), d = el('nx-tday'); if (r) r.innerHTML = tqHTML(); if (d) d.hidden = !!v.trim(); }

  // ---------- People ----------
  function filtered() {
    const qq = N.pq.trim().toLowerCase(), k = coKey(N.pq);
    const l = N.data.list.filter(p => (!N.pstage || p.stage === N.pstage || p.tone === N.pstage) && (!qq || [p.Name, p.Company, p.Role, p.Notes, p.Relation, p.Batch].some(v => String(v ?? '').toLowerCase().includes(qq)) || (k && coKey(p.Company) === k)));
    const cmp = { next: (a, b) => (a.next ?? 1e9) - (b.next ?? 1e9), score: (a, b) => b.score - a.score, warmth: (a, b) => b.warmth - a.warmth || b.refs - a.refs, refs: (a, b) => b.refs - a.refs || b.score - a.score, name: (a, b) => String(a.Name).localeCompare(String(b.Name)), company: (a, b) => String(a.Company ?? '').localeCompare(String(b.Company ?? '')) }[N.psort];
    return l.sort(cmp);
  }
  function rows() {
    const l = filtered();
    const tierSel = p => p.Company && N.hasTiers ? `<select onclick="event.stopPropagation()" onchange="NX.tier(${p.row},this.value)" aria-label="Tier">${['', 'Tier 1', 'Tier 2', 'Tier 3'].map(t => `<option value="${t}"${(p.tier === t || (!t && p.tier === 'Unrated')) ? ' selected' : ''}>${t || 'Unrated'}</option>`).join('')}</select>` : '';
    return { n: l.length, html: l.map(p => { const nj = p.Company ? jobsAt(p.Company).length : 0; return `<tr class="nx-row" onclick="NX.edit(${p.row})"><td><b>${esc(p.Name)}</b><br><span class="m">${esc(p.Role)}</span></td><td>${esc(p.Company)}${nj ? `<br><a href="#" class="m" onclick="event.stopPropagation();NX.jobs(${p.row});return false">💼 ${nj} job${nj > 1 ? 's' : ''}</a>` : ''}</td>${N.hasTiers ? `<td>${tierSel(p)}</td>` : ''}<td><span class="nx-chip nx-${esc(p.tone.replace(' ', ''))}">${esc(p.label)}</span></td><td>${p.next ? `<span class="nx-chip nx-${esc(p.status.replace(' ', ''))}">${esc(p.status === 'Late' ? p.overdue + 'd late' : p.status === 'Today' ? 'Today' : fmt(p.next))}${p.plan ? ' 📅' : ''}</span>` : ''}</td><td class="nx-num">${p.fs}</td><td class="nx-num">${p.warmth || ''}</td><td class="nx-num">${p.refs || ''}</td><td class="nx-num">${p.score}</td></tr>`; }).join('') };
  }
  function people() {
    const r = rows();
    return `<main><div class="bar" style="padding:8px 0 12px"><input id="nx-q" placeholder="🔍 Search name, company, notes" value="${esc(N.pq)}" oninput="NX.pq(this.value)" style="flex:1;max-width:340px">
      <select onchange="NX.pf('pstage',this.value)"><option value="">Every stage</option>${['Waiting', 'Accepted', 'Replied', 'Referrer', 'In touch', 'Gone quiet', 'Paused'].map(s => `<option ${s === N.pstage ? 'selected' : ''}>${s}</option>`).join('')}</select>
      <select onchange="NX.pf('psort',this.value)">${[['next', 'Next nudge'], ['refs', 'Referrals'], ['warmth', 'Warmth'], ['score', 'Value score'], ['name', 'Name'], ['company', 'Company']].map(o => `<option value="${o[0]}" ${N.psort === o[0] ? 'selected' : ''}>Sort: ${o[1]}</option>`).join('')}</select>
      <span class="m" id="nx-count">${r.n} of ${N.data.list.length}</span></div>
      <div class="scr box" style="padding:6px 12px"><table width="100%" class="nx-t"><thead><tr><th>Name</th><th>Company</th>${N.hasTiers ? '<th>Tier</th>' : ''}<th>Stage</th><th>Next nudge</th><th class="nx-num">Nudges</th><th class="nx-num">Warmth</th><th class="nx-num">Referrals</th><th class="nx-num">Value</th></tr></thead><tbody id="nx-body">${r.html}</tbody></table></div></main>`;
  }
  function pq(v) { N.pq = v; const r = rows(); const b = el('nx-body'); if (b) b.innerHTML = r.html; const c = el('nx-count'); if (c) c.textContent = `${r.n} of ${N.data.list.length}`; }

  // ---------- Editor ----------
  const serToISO = s => { if (!s) return ''; const d = T_.toDate(s); return `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`; };
  const isoToSer = v => { if (!v) return null; const [y, m, d] = v.split('-').map(Number); return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 864e5); };
  const FLAGS = { 'Connected?': 'Connected date', 'Nudge 1 sent?': 'Nudge 1 date', 'Nudge 2 sent?': 'Nudge 2 date', 'Nudge 3 sent?': 'Nudge 3 date', 'Call / chat held?': 'Call date', 'Pause follow-ups?': null, 'In touch?': null };
  const fid = h => 'nf-' + h.replace(/\W/g, '');
  // The person editor: header you type into, a clickable "where things stand" path, follow-up tiles, then the details.
  // Every control writes to a real input with the same id as before, so saving stays one code path.
  function edit(row, pre) {
    if (!N.data) return;
    const p = row ? byRow(row) : null, isNew = !p, r = isNew ? N.data.firstEmpty : p.row;
    const v = h => (isNew ? (pre && pre[h] !== undefined ? pre[h] : h === 'Date sent' ? tday() : null) : p[h]);
    const hasAcc = !!N.data.col['Accepted?'];
    const uniqL = a => [...new Set(a.map(x => String(x ?? '').trim()).filter(Boolean))].sort((x, y) => x.localeCompare(y));
    const L = N.data.list, dl = (id, a) => `<datalist id="${id}">${uniqL(a).map(x => `<option value="${esc(x)}">`).join('')}</datalist>`;
    const inp = (h, ph, extra = '') => `<input id="${fid(h)}" value="${esc(v(h) ?? '')}" placeholder="${esc(ph)}"${extra}>`;
    const date = (h, extra = '') => `<input id="${fid(h)}" type="date" value="${serToISO(v(h))}"${extra}>`;
    const box = (h, on) => `<input id="${fid(h)}" type="checkbox" hidden${on ? ' checked' : ''}>`;
    const tier = !isNew && p.Company ? p.tier : '';
    const nj = !isNew && p.Company ? jobsAt(p.Company) : [];
    const rels = uniqL(['Alumni', 'Cold', '3rd degree', ...N.lists.rel, v('Relation')]);
    const warm = isNew ? 0 : p.warmth || 0, refs = isNew ? +(v('Referrals') || 0) || 0 : p.refs || 0;
    const nud = k => `<div class="nxf-tile" data-f="Nudge ${k} sent?"><span class="nxf-tl">Nudge ${k}</span>${box(`Nudge ${k} sent?`, T_.yes(v(`Nudge ${k} sent?`)))}<button class="nxf-mark" onclick="NX.fFlag('Nudge ${k} sent?',1)">＋ Mark sent</button><span class="nxf-on">${date(`Nudge ${k} date`)}<button class="nxf-x" title="Not sent" onclick="NX.fFlag('Nudge ${k} sent?',0)">✕</button></span></div>`;
    const li = String(v('LinkedIn URL') || '');
    $('#modal').innerHTML = `<div class="ov" onclick="if(event.target==this)closeM()"><div class="md nxf" onkeydown="NX.fKey(event)">
      <div class="nxf-head"><span class="av nx-av nxf-av" id="nxf-av">${esc((String(v('Name') || '?').trim()[0] || '+').toUpperCase())}</span>
        <div class="nxf-who">${inp('Name', 'Name, or paste their LinkedIn link', ' class="nxf-name" autocomplete="off" oninput="NX.fName(this)"')}
          <div class="nxf-sub">${inp('Role', 'Role', ' class="nxf-ghost" list="nxf-roles" autocomplete="off"')}<span class="m">at</span>${inp('Company', 'Company', ' class="nxf-ghost" list="nxf-cos" autocomplete="off"')}</div>
          <div class="m nxf-meta">${isNew ? `New row ${r} in "${esc(N.sheet)}"` : `<span class="nx-chip nx-${esc(p.tone.replace(' ', ''))}">${esc(p.label)}</span> Row ${r} · value ${p.score}`}${nj.length ? ` · 💼 ${nj.map(j => `<a href="#" onclick="closeM();openJob('${j.id}');return false">${esc(j.title || 'Untitled')}</a>`).join(', ')}` : ''}</div></div>
        <a id="nxf-li" class="nxf-libtn" href="${/^https:\/\//.test(li) ? esc(li) : '#'}" target="_blank" rel="noopener"${/^https:\/\//.test(li) ? '' : ' hidden'}>in ↗</a><button class="g" onclick="closeM()" title="Close (Esc)">✕</button></div>
      ${dl('nxf-cos', [...L.map(x => x.Company), ...S.jobs.map(x => x.company)])}${dl('nxf-roles', L.map(x => x.Role))}${dl('nxf-locs', L.map(x => x.Location))}

      <div class="nxf-sec"><div class="nxf-h">Where things stand <span class="m">click a step to move them along, click it again to undo</span></div>
        <div class="nxf-path" id="nxf-path">
          <button data-s="0" onclick="NX.fStep(0)"><i></i><b>Request sent</b><span>${date('Date sent', ' onclick="event.stopPropagation()" onchange="NX.fSync()"')}</span></button>
          ${hasAcc ? `<button data-s="1" onclick="NX.fStep(1)"><i></i><b>Accepted</b><span class="m">no reply yet</span></button>` : ''}
          <button data-s="2" onclick="NX.fStep(2)"><i></i><b>Replied</b><span>${date('Connected date', ' onclick="event.stopPropagation()"')}</span></button>
          <button data-s="3" onclick="NX.fStep(3)"><i></i><b>Referred you</b><span class="nxf-cnt" onclick="event.stopPropagation()"><a onclick="NX.fRef(-1)">−</a><input id="nf-Referrals" type="number" min="0" value="${refs || ''}" placeholder="0" oninput="NX.fSync()"><a onclick="NX.fRef(1)">＋</a></span></button>
        </div>
        ${hasAcc ? `<input id="nf-Accepted" type="checkbox" hidden${accMark(p) ? ' checked' : ''}>` : ''}${box('Connected?', T_.yes(v('Connected?')))}
        <div class="nxf-refd" id="nxf-refd"><span class="m">First referral</span> ${date('First referral date')}</div>
        <div class="nxr nxf-jobs"><div class="nxr-h"><b>Jobs they referred you for</b><span id="nxf-jc"></span></div><input id="nf-Referredfor" type="hidden">
          <input id="nxf-jq" autocomplete="off" placeholder="Add a job from your board" onfocus="NX.fJobs(this.value)" oninput="NX.fJobs(this.value)" onkeydown="NX.refKey(event)"><div id="nxr-l" class="nxr-l"></div></div>
        <div class="nxf-sw"><label class="nxf-tg">${box('In touch?', T_.yes(v('In touch?'))).replace(' hidden', '')}<span></span>In touch <small class="m">you talk regularly, so no nudges</small></label>
          <label class="nxf-tg">${box('Pause follow-ups?', T_.yes(v('Pause follow-ups?'))).replace(' hidden', '')}<span></span>Leave alone <small class="m">no reminders at all</small></label></div></div>

      <div class="nxf-sec"><div class="nxf-h">Follow-ups</div>
        <div class="nxf-tiles">${nud(1)}${nud(2)}${nud(3)}
          <div class="nxf-tile" data-f="Call / chat held?"><span class="nxf-tl">Call / chat</span>${box('Call / chat held?', T_.yes(v('Call / chat held?')))}<button class="nxf-mark" onclick="NX.fFlag('Call / chat held?',1)">＋ Had one</button><span class="nxf-on">${date('Call date')}<button class="nxf-x" title="No call" onclick="NX.fFlag('Call / chat held?',0)">✕</button></span></div>
          <div class="nxf-tile on"><span class="nxf-tl">Last check-in</span><span class="nxf-on">${date('Last check-in')}</span></div></div>
        <div class="nxf-plan"><label for="nxf-pd">📅 Remind me to nudge them on</label><input id="nxf-pd" type="date" value="${p && p.plan ? serToISO(p.plan.d) : ''}"><input id="nxf-pw" autocomplete="off" aria-label="What it's about" placeholder="What it's about" value="${esc(p && p.plan ? p.plan.why : '')}"></div></div>

      <div class="nxf-sec"><div class="nxf-h">About them</div>
        <div class="nxf-grid">
          <div class="nxf-row"><label>How you know them</label><div class="nxf-chips" id="nxf-rel">${rels.map(x => `<button class="${x === v('Relation') ? 'on' : ''}" onclick="NX.fRel(this)">${esc(x)}</button>`).join('')}</div><input id="nf-Relation" type="hidden" value="${esc(v('Relation') ?? '')}"></div>
          <div class="nxf-row"><label>Warmth</label><div class="nxf-warm" id="nxf-warm" data-v="${warm}">${[1, 2, 3, 4, 5].map(k => `<button onclick="NX.fWarm(${k})" title="${['', 'Barely know them', 'Polite', 'Friendly', 'Would vouch for you', 'Champion'][k]}">●</button>`).join('')}<small class="m" id="nxf-warml"></small></div><input id="nf-Warmth" type="hidden" value="${warm || ''}"></div>
          <div class="nxf-row"><label>Location</label>${inp('Location', 'City, State', ' list="nxf-locs" autocomplete="off"')}</div>
          <div class="nxf-row"><label>LinkedIn</label>${inp('LinkedIn URL', 'https://www.linkedin.com/in/…', ' oninput="NX.fLi()"')}</div>
          <div class="nxf-row"><label>Intro via</label>${inp('Intro via', 'Who connected you, if anyone')}</div>
          <div class="nxf-row"${N.lists.batch.length || v('Batch') ? '' : ' hidden'}><label>Batch</label><select id="nf-Batch"><option value=""></option>${uniqL([...N.lists.batch, v('Batch')]).map(o => `<option${o === v('Batch') ? ' selected' : ''}>${esc(o)}</option>`).join('')}</select></div>
          <div class="nxf-row"${N.hasTiers ? '' : ' hidden'}><label>Company tier</label><select id="nf-tier"><option value="">Unrated</option>${['Tier 1', 'Tier 2', 'Tier 3'].map(t => `<option${t === tier ? ' selected' : ''}>${t}</option>`).join('')}</select></div>
        </div>
        <div class="nxf-notes"><div><label>Notes</label><textarea id="nf-Notes" placeholder="What you talked about, what they offered, what to ask next" oninput="NX.fGrow(this)">${esc(v('Notes') ?? '')}</textarea></div>
          <div><label>Connection message</label><textarea id="nf-Connectionmessage" placeholder="The note you sent with the request" oninput="NX.fGrow(this)">${esc(v('Connection message') ?? '')}</textarea></div></div></div>

      <div class="mf"><span class="m nxf-kb">⌘/Ctrl + Enter saves · Esc closes</span><button onclick="closeM()">Cancel</button><button class="p" onclick="NX.saveEdit(${isNew ? 0 : p.row})">${isNew ? 'Add to tracker' : 'Save'}</button></div></div></div>`;
    N.fj = { p, list: isNew ? JobRefs.split(v('Referred for')).map(text => ({ text, j: (JobRefs.find(text, v('Company'), S.jobs, S.refIds) || {}).j || null })) : refOf(p).slice(), up: {} };
    N.fj.was = JobRefs.join(isNew ? [] : N.fj.list.map(x => x.text)); fJobsDraw();
    fSync(); document.querySelectorAll('.nxf textarea').forEach(fGrow);
    setTimeout(() => { const e = el('nf-Name'); if (e) { e.focus(); if (!isNew) e.setSelectionRange(e.value.length, e.value.length); } });
  }
  // --- editor helpers ---
  function fJobsDraw() {
    el('nf-Referredfor').value = JobRefs.join(N.fj.list.map(x => x.text)) || '';
    el('nxf-jc').innerHTML = N.fj.list.map((x, i) => `<span class="nxr-c${x.j ? '' : ' off'}"${x.j ? '' : ' title="Typed in Excel. No single job on your board matches it."'}>${esc(x.j ? jobNm(x.j) : x.text)}<button title="Remove" onclick="NX.fJobDel(${i})">✕</button></span>`).join('');
  }
  function fJobs(v) {
    const l = jobHits(v, fbox('Company').value, N.fj.list.map(x => x.j)).filter(j => v.trim() || coKey(j.company) === coKey(fbox('Company').value));
    el('nxr-l').innerHTML = l.slice(0, 7).map(j => jobBtn(j, `NX.fJobAdd('${j.id}')`)).join('') || (v.trim() ? '<p class="m">No job matches.</p>' : '');
  }
  function fJobAdd(id) {
    const j = S.jobs.find(x => x.id === id), rf = el('nf-Referrals'); if (!j) return;
    N.fj.list.push({ text: JobRefs.text(j, S.jobs, S.refIds), j });
    if (N.fj.list.length > (+rf.value || 0)) { rf.value = N.fj.list.length; N.fj.up[id] = +rf.value; }
    el('nxf-jq').value = ''; el('nxr-l').innerHTML = ''; fJobsDraw(); fSync();
  }
  function fJobDel(i) {
    const [x] = N.fj.list.splice(i, 1), rf = el('nf-Referrals'), old = x.j && N.fj.p && (S.refUp || {})[pid(N.fj.p) + '|' + x.j.id], n = x.j && (N.fj.up[x.j.id] || old && old.n);
    if (n && n === +rf.value) { rf.value = n - 1 || ''; const d = fbox('First referral date'); if (n === 1 && old && old.d && d.value === serToISO(old.d)) d.value = ''; }
    fJobsDraw(); fSync();
  }
  const accMark = p => !!p && p['Accepted?'] !== null && p['Accepted?'] !== undefined && String(p['Accepted?']).trim() !== '' && !/^(no|n|false|0|-|–)$/i.test(String(p['Accepted?']).trim());
  const fbox = h => el(fid(h));
  function fStage() { const a = el('nf-Accepted'), rf = +(el('nf-Referrals').value || 0); return rf > 0 ? 3 : fbox('Connected?').checked ? 2 : a && a.checked ? 1 : 0; }
  function fSync() {
    const st = fStage(), path = el('nxf-path'); if (!path) return;
    for (const b of path.querySelectorAll('button')) { const k = +b.dataset.s; b.classList.toggle('done', k < st || k === 0 && !!fbox('Date sent').value); b.classList.toggle('cur', k === st); }
    path.querySelector('[data-s="2"] span').hidden = st < 2; const rd = path.querySelector('[data-s="3"]'); rd.classList.toggle('has', st === 3);
    el('nxf-refd').hidden = st < 3;
    for (const t of document.querySelectorAll('.nxf-tile[data-f]')) t.classList.toggle('on', fbox(t.dataset.f).checked);
    const w = +el('nf-Warmth').value || 0, wb = el('nxf-warm'); [...wb.querySelectorAll('button')].forEach((b, i) => b.classList.toggle('on', i < w));
    el('nxf-warml').textContent = w ? wb.querySelectorAll('button')[w - 1].title : 'Not rated';
  }
  function fStep(k) {
    const st = fStage(), a = el('nf-Accepted'), c = fbox('Connected?'), rf = el('nf-Referrals');
    if (k === 0) { const d = fbox('Date sent'); if (!d.value) d.value = serToISO(tday()); else if (st === 0) d.showPicker && d.showPicker(); return fSync(); }
    const to = k === st ? k - 1 : k; // clicking the current step steps back one
    if (a) { if (to < 1) a.checked = false; else if (to === 1) a.checked = true; }
    c.checked = to >= 2; if (to >= 2 && !fbox('Connected date').value) fbox('Connected date').value = serToISO(tday());
    if (to < 2) fbox('Connected date').value = '';
    if (to >= 3) { if (!(+rf.value > 0)) rf.value = 1; } else { rf.value = ''; N.fj.list = []; fJobsDraw(); }
    fSync();
  }
  function fRef(d) { const rf = el('nf-Referrals'); rf.value = Math.max(N.fj.list.length, (+rf.value || 0) + d) || ''; if (+rf.value > 0 && !fbox('Connected?').checked) fbox('Connected?').checked = true; fSync(); }
  function fFlag(h, on) { fbox(h).checked = !!on; const d = fbox(FLAGS[h]); if (on && d && !d.value) d.value = serToISO(tday()); if (!on && d) d.value = ''; fSync(); }
  function fRel(b) { const on = !b.classList.contains('on'); b.parentNode.querySelectorAll('button').forEach(x => x.classList.remove('on')); if (on) b.classList.add('on'); el('nf-Relation').value = on ? b.textContent : ''; }
  function fWarm(k) { const w = el('nf-Warmth'); w.value = +w.value === k ? '' : k; fSync(); }
  function fGrow(t) { t.style.height = 'auto'; t.style.height = Math.min(260, Math.max(76, t.scrollHeight + 2)) + 'px'; }
  function fLi() { const u = fbox('LinkedIn URL').value.trim(), a = el('nxf-li'); a.hidden = !/^https:\/\//.test(u); if (!a.hidden) a.href = u; }
  // Paste a LinkedIn profile link into the name box: it becomes the LinkedIn field and the name is read from the link.
  function fName(i) {
    const m = i.value.trim().match(/linkedin\.com\/in\/([^/?#\s]+)/i);
    if (m) { const u = /^https?:/i.test(i.value.trim()) ? i.value.trim().replace(/^http:/i, 'https:') : 'https://www.' + i.value.trim().replace(/^www\./i, ''); fbox('LinkedIn URL').value = u.split(/[?#]/)[0]; fLi();
      i.value = decodeURIComponent(m[1]).replace(/-[0-9a-f]{5,}$/i, '').replace(/-\d+$/, '').split('-').filter(Boolean).map(w => w[0].toUpperCase() + w.slice(1)).join(' '); }
    el('nxf-av').textContent = (i.value.trim()[0] || '+').toUpperCase();
  }
  function fKey(e) { if (e.key === 'Escape') { e.preventDefault(); closeM(); } else if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) { e.preventDefault(); const b = document.querySelector('.nxf .mf .p'); if (b) b.click(); } }
  function saveEdit(row) {
    const p = row ? byRow(row) : null, isNew = !p;
    const val = h => el(fid(h)); let jobsNew = false, autoD = null;
    const name = val('Name').value.trim(); if (!name) { toast('A name, at least.'); return; }
    const pl0 = (p && p.plan) || null, pd = isoToSer(el('nxf-pd').value), pw = el('nxf-pw').value.trim();
    if (!pd && pw && !(pl0 && pw === pl0.why)) { toast('Pick a day for the scheduled nudge.'); return; }
    const edits = [], tgt = isNew ? { row: N.data.firstEmpty, isNew: true } : p;
    const cur0 = h => (isNew ? null : p[h]);
    const fuVals = {};
    if (pd ? !pl0 || pd !== pl0.d || pw !== pl0.why : pl0) fuVals._plan = pd ? { d: pd, why: pw, msg: pl0 ? pl0.msg : '' } : null;
    const put = (h, nv) => { if (same(cur0(h), nv)) return; if (FU_H.includes(h)) fuVals[h] = nv; else edits.push(...E(tgt, h, nv)); };
    try {
      for (const h of ['Name', 'Company', 'Role', 'Location', 'LinkedIn URL', 'Relation', 'Intro via', 'Batch', 'Notes', 'Connection message']) { const x = val(h).value.trim(); put(h, x === '' ? null : x); }
      for (const h of T_.DATES) { const d = isoToSer(val(h).value), was = cur0(h); if (!(typeof was === 'number' && Math.floor(was) === d)) put(h, d); } // the form shows no time of day, so don't drop one
      for (const [h, d] of Object.entries(FLAGS)) { if (!val(h)) continue; const on = val(h).checked; if (on !== T_.yes(cur0(h))) put(h, on ? 'Y' : null); if (on && d && !T_.yes(cur0(h)) && !val(d).value && !cur0(d)) put(d, tday()); } // today's date only for a box ticked just now, never for an old reply with no date
      if (fuVals['Pause follow-ups?'] === 'Y') fuVals._plan = null; // leave alone means no reminders at all
      const ac = el('nf-Accepted'); if (ac) { const was = accMark(p); if (ac.checked !== was) put('Accepted?', ac.checked ? 'Yes' : null); }
      const jobsFor = JobRefs.join(N.fj.list.map(x => x.text)); jobsNew = jobsFor !== N.fj.was;
      if (jobsNew) put('Referred for', jobsFor);
      const old = isNew ? 0 : p.refs, rn = Math.max(N.fj.list.length, Math.round(+val('Referrals').value || 0)) || null;
      if (rn !== (old || null) || (jobsNew && rn !== (isNew ? null : p.refsTyped || null))) put('Referrals', rn);
      const wv = val('Warmth').value, wn = wv === '' ? null : Math.max(0, Math.min(5, Math.round(+wv))); if (wn !== (isNew ? null : p.warmth || null)) put('Warmth', wn);
      if (rn > 0 && !old && !val('First referral date').value && !cur0('First referral date')) { put('First referral date', tday()); autoD = tday(); }
    } catch (e) { toast(e.message); return; }
    const co = val('Company').value.trim(), nt = el('nf-tier').value, oldTier = co ? N.T.map.get(co.toLowerCase()) || '' : '';
    if (N.hasTiers && co && nt !== oldTier) edits.push(...tierEdits(co, nt));
    const who = { Name: name, Company: val('Company').value.trim(), 'LinkedIn URL': val('LinkedIn URL').value.trim() };
    if (jobsNew) {
      const up = { ...(S.refUp || {}) }, k = j => pid(who) + '|' + j.id, on = N.fj.list.filter(x => x.j); S.refIds = { ...(S.refIds || {}) };
      if (p) for (const x of refOf(p)) if (x.j && !on.some(y => y.j === x.j)) delete up[pid(p) + '|' + x.j.id];
      for (const x of on) { if (JobRefs.flat(x.text) === JobRefs.flat(JobRefs.text(x.j, S.jobs, S.refIds))) S.refIds[JobRefs.flat(x.text)] = x.j.id; if (N.fj.up[x.j.id]) up[k(x.j)] = { n: N.fj.up[x.j.id], d: autoD }; }
      S.refUp = up; quietSave();
    }
    closeM();
    if (Object.keys(fuVals).length) { S.fu = S.fu || {}; const k = pid(who); S.fu[k] = { ...(S.fu[k] || {}), ...fuVals, _n: nkey(name), _c: coKey(who.Company) }; save(); if (!edits.length) { N.undo.push({ job: 1, label: `Saved ${name.split(' ')[0]}.`, at: Date.now() }); N.redo = []; overlay(true); render(); toast(`Saved ${name.split(' ')[0]}.`, 1); } else overlay(true); }
    if (edits.length) commit(isNew ? `Added ${name}.` : `Saved ${name.split(' ')[0]}.`, uniq(edits));
  }

  // Relations as the charts show them: Alumni and Cold by name; 3rd degree covers every other connection type.
  const relG = r => { const t = String(r ?? '').trim().toLowerCase(); if (!t) return null; return /alum/.test(t) ? 'Alumni' : /cold/.test(t) ? 'Cold' : '3rd degree'; };
  // ---------- What's working ----------
  function stats() {
    const L = N.data.list, n = L.length;
    const green = L.filter(p => p.green || p.refs > 0).length, refs = L.reduce((s, p) => s + p.refs, 0), referrers = L.filter(p => p.refs > 0).length;
    const d = L.map(p => p.dtc).filter(x => x !== null).sort((a, b) => a - b);
    const med = d.length ? (d.length % 2 ? d[(d.length - 1) / 2] : (d[d.length / 2 - 1] + d[d.length / 2]) / 2) : null;
    const group = (key, min = 1) => { const m = new Map(); for (const p of L) { const k = key(p); if (!k) continue; const g = m.get(k) || { k, n: 0, g: 0, r: 0 }; g.n++; if (p.green || p.refs > 0) g.g++; g.r += p.refs; m.set(k, g); } return [...m.values()].filter(g => g.n >= min); };
    const acc = L.filter(p => p.accepted || p.refs > 0).length, hasAcc = !!N.data.col['Accepted?'];
    return { L, n, green, refs, referrers, d, med, group, acc, hasAcc, avg: n ? green / n : 0 };
  }
  // Rate rows: groups with fewer than 3 people sink to the bottom and are drawn faded.
  const rateRows = groups => groups.sort((a, b) => (b.n >= 3) - (a.n >= 3) || b.g / b.n - a.g / a.n || b.n - a.n)
    .map(g => ({ label: g.k, value: g.g / g.n, text: pct(g.g, g.n), small: `${g.g} of ${g.n} replied`, thin: g.n < 3, tip: `${g.k}: ${g.g} of ${g.n} replied${g.n < 3 ? ' (too few to read much into)' : ''}` }));
  function charts() {
    const s = stats(), plural = (n, w) => `${n} ${w}${n === 1 ? '' : 's'}`;
    const rate = (title, sub, groups) => ({ title, sub, rate: true, max: 1, avg: s.avg, rows: rateRows(groups) });
    const unlock = [];
    // Who replies
    const who = [];
    const rel = s.group(p => relG(p.Relation));
    if (rel.length) who.push(rate('By how you know them', 'Share of people who replied, by relation. Anything other than Alumni or Cold counts as 3rd degree.', rel)); else unlock.push('Fill in Relation (Alumni, Cold, Warm intro…) to see who replies most.');
    if (s.hasAcc) {
      const ag = new Map(); for (const p of s.L) { const k = relG(p.Relation) || 'No relation'; const g = ag.get(k) || { k, n: 0, a: 0, r: 0 }; g.n++; if (p.accepted || p.refs) { g.a++; if (p.green || p.refs) g.r++; } ag.set(k, g); }
      const rows = [...ag.values()].filter(g => g.a).sort((x, y) => (y.a >= 3) - (x.a >= 3) || (x.a - x.r) / x.a - (y.a - y.r) / y.a)
        .map(g => ({ label: g.k, value: (g.a - g.r) / g.a, text: pct(g.a - g.r, g.a), small: `${g.a - g.r} of ${g.a} accepted but never replied`, thin: g.a < 3, tip: `${g.k}: ${g.a} accepted your request, ${g.a - g.r} of them haven't replied` }));
      const silent = s.acc - s.green;
      if (rows.length) who.push({ title: 'Accepted but went silent', sub: `${silent} of ${s.acc} people who accepted haven't replied. Lower is better.`, low: true, max: 1, rows });
    }
    const co = s.group(p => p.Company || null), coG = co.filter(g => g.n >= 3);
    if (coG.length) who.push({ ...rate('By company', 'Companies where you messaged 3 or more people.', coG), rows: rateRows(coG).slice(0, 10) });
    const tier = s.group(p => p.tier || null);
    if (N.hasTiers && tier.length && !tier.every(g => g.k === 'Unrated')) who.push(rate('By company tier', 'Share who replied, by the tier you gave their company.', tier));
    const med = a => { a = [...a].sort((x, y) => x - y); return a.length % 2 ? a[(a.length - 1) / 2] : (a[a.length / 2 - 1] + a[a.length / 2]) / 2; };
    const sp = new Map(); for (const p of s.L) if (p.dtc !== null && relG(p.Relation)) { const k = relG(p.Relation); if (!sp.has(k)) sp.set(k, []); sp.get(k).push(p.dtc); }
    const spd = [...sp].map(([k, a]) => ({ k, a, m: med(a) })).sort((x, y) => (y.a.length >= 2) - (x.a.length >= 2) || x.m - y.m);
    if (spd.length) who.push({ title: 'Who replies fastest', sub: 'Median days from your request to their first reply, by relation.', low: true, rows: spd.map(g => ({ label: g.k, value: g.m, text: `${+g.m.toFixed(1)}d`, small: `${g.a.length} ${g.a.length === 1 ? 'reply' : 'replies'}`, thin: g.a.length < 2, tip: `${g.k}: median ${+g.m.toFixed(1)} days over ${g.a.length} replies` })) });
    // Where referrals come from
    const ref = [];
    const wl = [5, 4, 3, 2, 1].map(w => { const l = s.L.filter(p => p.warmth === w); return { w, n: l.length, r: l.reduce((t, p) => t + p.refs, 0), names: l.map(p => String(p.Name).split(' ')[0]) }; }).filter(x => x.n);
    if (wl.length) ref.push({ title: 'Do warmer contacts refer more?', sub: 'Referrals per person, by the warmth score you gave them.', rows: wl.map(x => ({ label: `Warmth ${x.w}`, value: x.r / x.n, text: (x.r / x.n).toFixed(1).replace('.0', ''), small: `${x.n} ${x.n === 1 ? 'person' : 'people'} · ${x.r} referral${x.r === 1 ? '' : 's'}`, thin: x.n < 2, tip: `Warmth ${x.w}: ${x.names.join(', ')}` })) });
    else unlock.push('Add a Warmth Score (1–5) for people you talk with often to see whether warmth turns into referrals.');
    const coR = co.filter(g => g.r > 0).sort((a, b) => b.r - a.r).slice(0, 10);
    if (coR.length) ref.push({ title: 'Referrals by company', sub: 'Where people went to bat for you.', rows: coR.map(g => ({ label: g.k, value: g.r, text: String(g.r), small: `${plural(g.n, 'person')} messaged`.replace('persons', 'people'), tip: `${g.k}: ${g.r} referrals from ${g.n} people` })) });
    else unlock.push('Type a number in Referral when someone refers you to see where referrals come from.');
    const top = [...s.L].filter(p => p.score > 0 || p.refs > 0).sort((a, b) => b.refs - a.refs || b.score - a.score).slice(0, 8);
    if (top.length) ref.push({ title: 'Your most valuable people', sub: 'Ranked by referrals given, then value score (warmth, reply speed, calls). Dots show warmth.', leader: top });
    const withJobs = co.map(g => ({ ...g, jobs: jobsAt(g.k) })).filter(g => g.jobs.length);
    if (withJobs.length) ref.push({ title: 'Outreach where you want to work', sub: 'Companies on your job board, by people you messaged there.', rows: withJobs.sort((a, b) => b.n - a.n).slice(0, 10).map(g => ({ label: g.k, value: g.n, text: String(g.n), small: `${g.g} replied · ${plural(g.r, 'referral')} · ${[...new Set(g.jobs.map(j => colName(j.col)))].join(', ')}`, tip: `${g.k}: ${g.n} people, ${g.jobs.length} jobs` })) });
    // Effort and timing
    const eff = [];
    const nud = [0, 1, 2, 3].map(k => { const l = s.L.filter(p => p.fs === k), g = l.filter(p => p.green || p.refs > 0).length; return { label: k === 0 ? 'No nudges' : k === 3 ? '3 nudges' : `${k} nudge${k > 1 ? 's' : ''}`, value: l.length ? g / l.length : 0, text: l.length ? pct(g, l.length) : '–', small: `${g} of ${l.length} replied`, thin: l.length < 3 }; });
    if (s.L.some(p => p.fs > 0)) eff.push({ title: 'Do nudges pay off?', sub: 'Share who replied, by how many nudges they got.', rate: true, max: 1, avg: s.avg, keep: true, rows: nud });
    else unlock.push('Log nudges from the Today tab to see whether following up pays off.');
    if (s.d.length >= 3) {
      const B = [['Same or next day', 0, 1], ['2–3 days', 2, 3], ['4–7 days', 4, 7], ['8–14 days', 8, 14], ['15+ days', 15, 1e9]];
      eff.push({ title: 'How fast they reply', sub: `Days from first message to a reply, for ${s.d.length} people with both dates.`, keep: true, rows: B.map(([l, a, b]) => { const c = s.d.filter(x => x >= a && x <= b).length; return { label: l, value: c, text: String(c), small: pct(c, s.d.length) }; }) });
    } else unlock.push(`Add a ${N.data.alias['Date sent'] || 'Date sent'} and a ${N.data.alias['Connected date'] || 'first-reply date'} for at least 3 people to see how fast they reply (${s.d.length} so far).`);
    const bat = s.group(p => p.Batch || null);
    if (bat.length) eff.push(rate('Batch by batch', 'Share who replied, per campaign.', bat)); else if (N.data.col.Batch) unlock.push('Tag people with a Batch to compare campaigns.');
    const sections = [['Who replies', who], ['Where referrals come from', ref], ['Effort and timing', eff]].filter(x => x[1].length).map(([title, list]) => ({ title, list }));
    return { s, sections, unlock };
  }
  function finding(s) {
    const rel = s.group(p => relG(p.Relation), 5).map(g => ({ ...g, rate: g.g / g.n })).sort((a, b) => b.rate - a.rate);
    if (rel.length >= 2) {
      const [b, w] = [rel[0], rel[rel.length - 1]];
      if (w.rate > 0 && b.rate / w.rate >= 1.5) return { head: `${b.k} reply ${(b.rate / w.rate).toFixed(1).replace('.0', '')}× as often as ${w.k.toLowerCase()} outreach`, act: `${b.g} of ${b.n} ${b.k.toLowerCase()} replied, against ${w.g} of ${w.n} ${w.k.toLowerCase()}. Put more of your next batch into ${b.k.toLowerCase()}.` };
      if (w.rate === 0 && b.rate > 0) return { head: `${b.k} reply at ${pct(b.g, b.n)}. ${w.k} haven't yet`, act: `Lean on ${b.k.toLowerCase()} while ${w.k.toLowerCase()} outreach warms up.` };
    }
    return { head: `${pct(s.green, s.n)} of the people you message reply`, act: 'Log replies and referrals as they come in, and this page will tell you where to focus.' };
  }
  function bars(c) {
    const rows = c.rows; if (!rows.length) return '';
    const max = c.max || Math.max(...rows.map(r => r.value), 1);
    const solid = rows.filter(r => !r.thin), best = solid.length > 1 ? (c.low ? Math.min(...solid.map(r => r.value)) : Math.max(...solid.map(r => r.value))) : null;
    const avg = c.rate && c.avg ? `<span class="nx-avg" style="left:${(100 * c.avg).toFixed(1)}%"></span>` : '';
    return `<div class="nx-bars">${rows.map(r => `<div class="nx-b${r.thin ? ' thin' : ''}" title="${esc(r.tip || `${r.label}: ${r.text}`)}"><span class="nx-lab"><span>${esc(r.label)}</span>${r.small ? `<small class="m">${esc(r.small)}</small>` : ''}</span><span class="nx-trk"><i class="${best !== null && (best > 0 || c.low) && !r.thin && r.value === best ? 'best' : ''}" style="width:${Math.max(0.5, (100 * r.value) / max).toFixed(1)}%"></i>${avg}</span><span class="nx-val">${esc(r.text)}</span></div>`).join('')}</div>
      ${avg ? `<div class="nx-legend"><span class="nx-dash"></span>Your average, ${pct(Math.round(c.avg * 1000), 1000)}${rows.some(r => r.thin) ? ' · faded rows have fewer than 3 people' : ''}</div>` : ''}`;
  }
  function leader(c) {
    return `<ol class="nx-lead">${c.leader.map((p, i) => `<li onclick="NX.edit(${p.row})" title="Open ${esc(p.Name)}"><span class="nx-rank">${i + 1}</span><span class="av nx-av${i === 0 ? ' top' : ''}">${esc(String(p.Name || '?').trim()[0].toUpperCase())}</span><span class="nx-who"><b>${esc(p.Name)}</b><small class="m">${esc([p.Role, p.Company].filter(Boolean).join(' · '))}</small></span><span class="nx-chip nx-${esc(p.tone.replace(' ', ''))}">${esc(p.label)}</span><span class="nx-refs">${p.refs ? `<b>${p.refs}</b> referral${p.refs > 1 ? 's' : ''}` : ''}${p.warmth ? `<i class="nx-heat" title="Warmth ${p.warmth} of 5">${'●'.repeat(p.warmth)}<span>${'●'.repeat(5 - p.warmth)}</span></i>` : ''}</span><span class="nx-score"><b>${p.score}</b><small class="m">value</small></span></li>`).join('')}</ol>`;
  }
  const card = (c, big) => `<section class="nx-cc${big ? ' big' : ''}"><header><h3>${esc(c.title)}</h3><p class="m">${esc(c.sub)}</p></header>${c.leader ? leader(c) : bars(c)}</section>`;
  function hero(s, f) {
    const step = (n, label, w) => `<div class="nx-step"><b>${n}</b><span>${label}</span><i style="width:${s.n ? Math.max(2, (100 * w) / s.n).toFixed(1) : 0}%"></i></div>`;
    const arrow = (a, b) => `<div class="nx-arr"><span>${pct(a, b)}</span></div>`;
    return `<div class="nx-hero"><div class="nx-hl">${N.presenting ? '' : `<button class="nx-pres" onclick="NX.present(0)">▶ Present</button>`}<div class="nx-eyebrow">What's working · ${esc(new Date().toLocaleDateString(undefined, { month: 'long', day: 'numeric' }))}</div><h1>${esc(f.head)}</h1><p>${esc(f.act)}</p></div>
      <div class="nx-funnel">${step(s.n, 'messaged', s.n)}${s.hasAcc ? arrow(s.acc, s.n) + step(s.acc, 'accepted', s.acc) + arrow(s.green, s.acc) : arrow(s.green, s.n)}${step(s.green, 'replied', s.green)}${arrow(s.referrers, s.green)}${step(s.referrers, 'referred you', s.referrers)}
        <div class="nx-side"><div><b>${s.refs}</b><span>referrals in hand</span></div><div><b>${s.med === null ? '–' : s.med}</b><span>${s.med === null ? 'median days to reply (needs dates)' : 'median days to reply'}</span></div></div></div></div>`;
  }
  const sectionHTML = (sec, i) => `<div class="nx-sec"><div class="nx-sh"><span class="nx-num">${p2(i + 1)}</span><h2>${esc(sec.title)}</h2></div>
    <div class="nx-grid">${sec.list.map((c, k) => card(c, k === 0 || (k === sec.list.length - 1 && sec.list.length % 2 === 0))).join('')}</div></div>`;
  const unlockHTML = u => u.length ? `<div class="nx-unlock"><b>Unlock more</b><ul>${u.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>` : '';
  function insights() {
    const { s, sections, unlock } = charts();
    if (!s.n) return `<main><div class="empty"><b>Nothing to chart yet.</b><p class="m">Add people to your tracker and this page fills in.</p></div></main>`;
    return `<main class="nx-ins" style="padding-top:6px">${hero(s, finding(s))}${sections.map(sectionHTML).join('')}${unlockHTML(unlock)}</main>`;
  }
  function present(i) {
    if (!N.data) return;
    const { s, sections } = charts();
    N.presenting = true; const slides = [hero(s, finding(s)), ...sections.flatMap((sec, k) => sec.list.map(c => `<div class="nx-sec"><div class="nx-sh"><span class="nx-num">${p2(k + 1)}</span><h2>${esc(sec.title)}</h2></div>${card(c, true)}</div>`))]; N.presenting = false;
    N.slide = Math.max(0, Math.min(i, slides.length - 1));
    let box = el('nx-present'); if (!box) { box = document.createElement('div'); box.id = 'nx-present'; box.className = 'nx-present'; document.body.appendChild(box); }
    box.innerHTML = `<div class="nx-slide nx-ins">${slides[N.slide]}</div>
      <div class="nx-foot"><span class="m">Outreach, as of ${esc(new Date().toLocaleDateString(undefined, { month: 'long', day: 'numeric', year: 'numeric' }))} · ${N.slide + 1} / ${slides.length}</span>
      <span class="ra" style="margin:0"><button onclick="NX.present(${N.slide - 1})"${N.slide === 0 ? ' disabled' : ''}>Back</button><button class="p" onclick="NX.present(${N.slide + 1})"${N.slide === slides.length - 1 ? ' disabled' : ''}>Next</button><button onclick="window.print()">Save as PDF</button><button class="g" onclick="NX.endPresent()">Done</button></span></div>`;
    box.hidden = false;
  }
  function endPresent() { const b = el('nx-present'); if (b) b.hidden = true; }
  addEventListener('keydown', e => {
    const b = el('nx-present'); if (!b || b.hidden) return;
    if (e.key === 'ArrowRight' || e.key === ' ') { e.preventDefault(); present(N.slide + 1); }
    else if (e.key === 'ArrowLeft') present(N.slide - 1);
    else if (e.key === 'Escape') { e.stopImmediatePropagation(); endPresent(); }
  }, true);

  // ---------- History ----------
  function history() {
    if (!N.vers) { api().versions().then(v => { N.vers = v; if (view === 'nudge' && N.sub === 'history') refresh(); }); }
    const ago = t => { const m = Math.round((Date.now() - t) / 60000); return m < 1 ? 'just now' : m < 60 ? `${m} min ago` : `${Math.round(m / 60)} h ago`; };
    const vs = N.vers || [];
    return `<main><div class="two"><div class="box"><div class="mh"><b>Undo</b><span class="ra" style="margin:0"><button onclick="NX.undo()" ${N.undo.length ? '' : 'disabled'}>Undo last</button><button onclick="NX.redo()" ${N.redo.length ? '' : 'disabled'}>Redo</button></span></div>
      <p class="m">Every change this page made this session, to the tracker or the job board. Ctrl/Cmd+Z works too while you're on Nudge. Changes you make in Excel are undone in Excel.</p>
      ${N.undo.length ? [...N.undo].reverse().map(o => `<div class="nx-card"><div style="flex:1"><b>${esc(o.label)}</b><div class="m">${ago(o.at)} · ${o.job ? 'job board' : `${o.after.length} cell${o.after.length > 1 ? 's' : ''}`}</div></div></div>`).join('') : '<p class="m">No changes yet this session.</p>'}</div>
      <div class="box"><div class="mh"><b>Backup</b><span class="ra" style="margin:0"><button onclick="NX.snapNow()">Back up now</button><button onclick="desk.nx.folder()">Show folder</button></span></div>
      <p class="m">Arachne keeps one backup of your tracker in its own folder (not in OneDrive). It's refreshed before Arachne edits the file, at most every 10 minutes, so it's your workbook from just before Arachne's latest changes. Restoring swaps the two, so restoring again puts things back.</p>
      ${N.vers === null ? '<p class="m">Loading…</p>' : vs.length ? `<div class="nx-card"><div style="flex:1;min-width:0"><b>Backed up ${esc(new Date(vs[0].when).toLocaleString(undefined, { weekday: 'short', month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' }))}</b><div class="m">${esc(vs[0].name)}</div></div><button onclick="NX.openVer(0)">Open</button><button id="nx-rs0" onclick="NX.restore(0)">Restore</button></div>` : '<p class="m">No backup yet. It appears the first time Arachne changes the file, or click Back up now.</p>'}
      <p class="m" style="margin-top:12px">Tracker: ${esc(N.path)} <button class="g" onclick="NX.choose()">Use a different file…</button></p></div></div></main>`;
  }
  function restore(i) {
    const v = (N.vers || [])[i], b = el('nx-rs' + i); if (!v || !b) return;
    if (b.dataset.sure !== '1') { b.dataset.sure = '1'; b.textContent = 'Swap backup in?'; b.classList.add('p'); return; }
    queue(async () => {
      const s = await api().stat(); N.locked = s && s.locked; if (!writable()) return;
      N.writing = true; let ok; try { ok = await api().restore(v.name); } finally { N.writing = false; }
      if (!ok) { toast("Couldn't restore that version."); return; }
      N.undo = []; N.redo = []; N.vers = null;
      await load(); toast(`Restored the backup from ${new Date(v.when).toLocaleString()}. Your file from just before is now the backup, so Restore again undoes this.`);
    });
  }

  // ---------- job drawer: your way in at this company ----------
  // One clear recommendation for this job (who to ask, why, and a message ready to send), then everyone else there.
  const relRate = () => { const m = {}; for (const p of N.data.list) { const k = relG(p.Relation); if (!k) continue; m[k] = m[k] || [0, 0]; m[k][1]++; if (p.green || p.refs) m[k][0]++; } return m; };
  function wayIn(l, job) {
    const applied = job && (!savedCol(colOf(job)) || job.applied), by = job ? refBy(job) : [];
    if (by.length) {
      const p = by[0], f = String(p.Name).trim().split(/\s+/)[0], role = `${job.title || 'open'} role at ${job.company || p.Company}`;
      return { p, why: 'They referred you for this job.', tip: '', ask: applied ? 'Thank them and tell them you applied' : 'Thank them, then apply while it\'s fresh',
        msg: `Hi ${f}, thank you again for referring me for the ${role}. ${applied ? "I've applied and I'll let you know how it goes!" : "I'm applying now and I'll let you know how it goes!"}` };
    }
    const pick = (f, sort) => l.filter(f).sort(sort)[0];
    const byWarm = (a, b) => b.refs - a.refs || b.warmth - a.warmth || (b.last || 0) - (a.last || 0);
    let p, why, kind;
    if ((p = pick(x => x.refs > 0 && x.stage !== 'Paused', byWarm))) { kind = 'ref'; why = `They've already referred you ${p.refs === 1 ? 'once' : p.refs + ' times'}.`; }
    else if ((p = pick(x => x.inTouch && x.stage !== 'Paused', byWarm))) { kind = 'ref'; why = 'You two talk regularly.'; }
    else if ((p = pick(x => x.green && x.stage !== 'Paused', byWarm))) { kind = 'ref'; why = `They replied to you${p.dtc !== null ? ` within ${p.dtc} day${p.dtc === 1 ? '' : 's'}` : ''}${p.warmth ? ` (warmth ${p.warmth}/5)` : ''}.`; }
    else if ((p = pick(x => x.stage === 'Accepted', (a, b) => (b.last || 0) - (a.last || 0)))) { kind = 'intro'; why = 'They accepted your request but haven\'t replied. A note about a specific role gives them a reason to.'; }
    if (!p) return null;
    const first = String(p.Name).trim().split(/\s+/)[0], title = job && job.title ? job.title : 'an open', co = job && job.company || p.Company, link = job && isUrl(job.url) ? ` (${job.url})` : '';
    const msg = kind === 'intro'
      ? `Hi ${first}, thanks for connecting! I'm interested in the ${title} role at ${co}${link}. Would you have 10 minutes this week to tell me what the team is like?`
      : applied
        ? `Hi ${first}, hope you're doing well! I just applied for the ${title} role at ${co}${link}. If you're comfortable, would you be open to referring me or flagging my application? Happy to send my resume. Thank you!`
        : `Hi ${first}, hope you're doing well! I'm about to apply for the ${title} role at ${co}${link}. Would you be open to referring me? I can send my resume and a short blurb. Thank you!`;
    const ask = kind === 'intro' ? 'Message them about this role' : applied ? 'Ask them to refer you or flag your application' : 'Ask for a referral before you apply';
    return { p, why, ask, msg, tip: !applied && kind === 'ref' ? 'Referrals help most before you apply.' : '' };
  }
  function jobBox(company, job) {
    if (!api() || N.mode !== 'ready') return '';
    return `<div id="nx-jobbox">${job ? refBox(job) : ''}${company ? wayBox(company, job) : ''}</div>`;
  }
  function wayBox(company, job) {
    const l = peopleAt(company), co = esc(JSON.stringify(String(company)));
    const addLink = `<a href="#" onclick="closeM();NX.edit(0,{Company:${co}});return false">add someone there</a>`;
    if (!l.length && !(job && refBy(job).length)) return `<div class="nx-way empty"><b>No one at ${esc(company)} yet.</b> <span class="m">A referral is the strongest way in, so find an alumnus or 2nd-degree connection there and ${addLink}.</span></div>`;
    const g = l.filter(p => p.green || p.refs > 0).length, r = l.reduce((s, p) => s + p.refs, 0), w = wayIn(l, job);
    N.wayMsg = w ? w.msg : '';
    let top;
    if (w) top = `<div class="nx-way-rec"><span class="av nx-av${w.p.refs ? ' top' : ''}">${esc(String(w.p.Name).trim()[0].toUpperCase())}</span><div style="flex:1;min-width:0">
        <div class="nx-way-ask">${esc(w.ask)}</div><div><b><a href="#" onclick="closeM();NX.edit(${w.p.row});return false">${esc(w.p.Name)}</a></b> <span class="m">${esc(w.p.Role || '')}</span></div>
        <div class="m">${esc(w.why)}${w.tip ? ' ' + esc(w.tip) : ''}</div>
        <textarea class="nx-way-msg" id="nx-way-msg" rows="3" oninput="NX.wayEdit(this.value)">${esc(w.msg)}</textarea>
        <div class="nx-acts" style="justify-content:flex-start;margin-top:6px"><button class="p" onclick="NX.wayCopy(${w.p.row})">Copy message</button>${/^https:\/\//.test(String(w.p['LinkedIn URL'] || '')) ? `<a class="lnk" style="background:var(--bl)" href="${esc(w.p['LinkedIn URL'])}" target="_blank" rel="noopener">Open LinkedIn ↗</a>` : ''}<button onclick="NX.wayDone(${w.p.row})" title="Logs a check-in so Nudge knows you reached out">Mark as sent</button></div></div></div>`;
    else {
      const rr = relRate(), best = Object.entries(rr).filter(([, v]) => v[1] >= 3).sort((a, b) => b[1][0] / b[1][1] - a[1][0] / a[1][1])[0];
      top = `<div class="nx-way-rec"><div><div class="nx-way-ask">No one to ask yet</div><div class="m">${l.length} request${l.length === 1 ? '' : 's'} sent here, none accepted yet. ${best ? `${best[0]} contacts reply most often for you (${Math.round(100 * best[1][0] / best[1][1])}%), so try a couple more of those, or ${addLink}.` : `Try a couple more people there, or ${addLink}.`}</div></div></div>`;
    }
    const others = l.filter(p => !w || p !== w.p).sort((a, b) => b.refs - a.refs || (b.green - a.green) || b.score - a.score).slice(0, 5);
    return `<div class="nx-way"><div class="nx-way-h"><b>Your way in at ${esc(company)}</b><span class="m">${l.length} ${l.length === 1 ? 'person' : 'people'} · ${g} replied · ${r} referral${r === 1 ? '' : 's'}</span></div>${top}
      ${others.length ? `<div class="nx-way-more">${others.map(p => `<a href="#" onclick="closeM();NX.edit(${p.row});return false" class="nx-way-p"><span class="nx-chip nx-${esc(p.tone.replace(' ', ''))}">${esc(p.label)}</span> ${esc(p.Name)}</a>`).join('')}${l.length > others.length + (w ? 1 : 0) ? `<a href="#" class="m" onclick="closeM();view='contacts';NX.cweb(${co});return false">all ${l.length} →</a>` : ''}</div>` : ''}</div>`;
  }

  // ---------- Contacts: everyone in one place (Excel tracker people + contacts saved inside jobs) ----------
  const C = { q: '', src: '', stage: '', sort: 'value', group: false, web: true };
  function allContacts() {
    const list = [], byName = new Map();
    for (const p of (N.data ? N.data.list : [])) {
      const c = { kind: 'person', p, name: String(p.Name).trim(), role: p.Role || '', company: p.Company || '', linkedin: p['LinkedIn URL'] || '', email: '', stage: p.stage, tone: p.tone, label: p.label, relation: p.Relation || '',
        refs: p.refs, warmth: p.warmth, last: p.last, status: p.status, overdue: p.overdue, score: p.score, jobs: p.Company ? jobsAt(p.Company) : [], notes: p.Notes || '' };
      list.push(c); byName.set(c.name.toLowerCase(), c);
    }
    for (const j of S.jobs) for (const x of j.contacts || []) {
      const nm = String(x.name || '').trim(); if (!nm) continue;
      const hit = byName.get(nm.toLowerCase());
      if (hit) { if (!hit.jobs.includes(j)) hit.jobs.push(j); hit.email = hit.email || x.email || ''; hit.linkedin = hit.linkedin || x.linkedin || ''; continue; }
      list.push({ kind: 'job', j, name: nm, role: x.role || '', company: j.company || '', linkedin: x.linkedin || '', email: x.email || '', stage: 'Job contact', tone: 'Job contact', label: 'Job contact', relation: '', refs: 0, warmth: 0, last: null, status: '', overdue: 0, score: -1, jobs: [j], notes: x.notes || '' });
    }
    return list;
  }
  function cFiltered() {
    const q = C.q.trim().toLowerCase();
    const l = allContacts().filter(c => (!C.src || (C.src === 'tracker' ? c.kind === 'person' : c.kind === 'job' || c.jobs.length)) && (!C.stage || c.stage === C.stage || c.tone === C.stage)
      && (!q || [c.name, c.role, c.company, c.relation, c.notes, c.email].some(v => String(v).toLowerCase().includes(q))));
    const cmp = { value: (a, b) => b.refs - a.refs || b.score - a.score, recent: (a, b) => (b.last || 0) - (a.last || 0), warmth: (a, b) => b.warmth - a.warmth || b.refs - a.refs, name: (a, b) => a.name.localeCompare(b.name), company: (a, b) => a.company.localeCompare(b.company) || a.name.localeCompare(b.name) }[C.sort];
    return l.sort(cmp);
  }
  function cCard(c, i) {
    const open = c.kind === 'person' ? `NX.edit(${c.p.row})` : `openJob('${c.j.id}')`;
    const li = /^https?:\/\//.test(c.linkedin) ? `<a href="${esc(c.linkedin)}" target="_blank" rel="noopener" onclick="event.stopPropagation()">LinkedIn ↗</a>` : '';
    const em = c.email ? `<a href="mailto:${esc(c.email)}" onclick="event.stopPropagation()">Email</a>` : '';
    const due = c.status === 'Late' ? `<span class="nx-chip nx-Late">${c.overdue}d late</span>` : c.status === 'Today' ? '<span class="nx-chip nx-Today">Due today</span>' : c.p && c.p.plan ? `<span class="nx-chip" title="${esc(c.p.action)}">📅 ${esc(fmtD(c.p.plan.d))}</span>` : '';
    const jobs = c.jobs.length ? `<a href="#" onclick="event.stopPropagation();${c.jobs.length === 1 ? `openJob('${c.jobs[0].id}')` : `view='board';q=${esc(JSON.stringify(c.company.toLowerCase()))};render()`};return false">💼 ${c.jobs.length === 1 ? esc(c.jobs[0].title || 'Job') : c.jobs.length + ' jobs'}</a>` : '';
    return `<div class="nxc-card${c.refs ? ' ref' : c.stage === 'Replied' ? ' rep' : ''}" onclick="${open}" title="Open ${esc(c.name)}">
      <span class="nxc-src">${c.kind === 'person' ? 'Tracker' : 'Job contact'}</span>
      <div class="nxc-h">${av(c.company || c.name)}<div class="t"><b>${esc(c.name)}</b><span class="m">${esc(c.role || '—')}</span><span class="m">${esc(c.company)}</span></div></div>
      <div class="nxc-chips">${c.kind === 'person' ? `<span class="nx-chip nx-${esc(c.tone.replace(' ', ''))}">${esc(c.label)}</span>` : ''}${due}${c.relation ? `<span class="tag">${esc(c.relation)}</span>` : ''}${c.refs ? `<span class="nx-chip nx-Referrer">${c.refs} referral${c.refs > 1 ? 's' : ''}</span>` : ''}${c.warmth ? `<i class="nx-heat" style="display:inline" title="Warmth ${c.warmth} of 5">${'●'.repeat(c.warmth)}<span>${'●'.repeat(5 - c.warmth)}</span></i>` : ''}</div>${c.p ? refLine(c.p) : ''}
      <div class="nxc-f"><span>${c.last ? 'Last touch ' + esc(fmt(c.last)) : c.kind === 'job' ? 'Saved in a job' : 'No dates yet'}</span><span class="nxc-links">${c.p ? `<a href="#" onclick="event.stopPropagation();NX.refPick(${c.p.row});return false" title="Record which job they referred you for">＋ Referral</a>` : ''}${jobs}${li}${em}</span></div></div>`;
  }
  function cBody(l = cFiltered()) {
    if (!l.length) return `<div class="empty" style="grid-column:1/-1"><b>No one matches.</b><p class="m">${N.data || S.jobs.some(j => (j.contacts || []).length) ? 'Try a different search or filter.' : 'Connect your Excel tracker on the Nudge page, or add contacts inside a job.'}</p></div>`;
    if (C.web) return webHTML(l);
    if (!C.group) return l.slice(0, 400).map(cCard).join('');
    const g = new Map(); for (const c of l) { const k = c.company || 'No company'; if (!g.has(k)) g.set(k, []); g.get(k).push(c); }
    return [...g].sort((a, b) => b[1].length - a[1].length || a[0].localeCompare(b[0])).map(([k, cs]) => { const nj = k === 'No company' ? 0 : jobsAt(k).length, r = cs.reduce((t, c) => t + c.refs, 0);
      return `<div class="nxc-co"><h3>${esc(k)}</h3><span class="m">${cs.length} ${cs.length === 1 ? 'person' : 'people'}${r ? ` · ${r} referral${r > 1 ? 's' : ''}` : ''}${nj ? ` · <a href="#" onclick="view='board';q=${esc(JSON.stringify(k.toLowerCase()))};render();return false">${nj} job${nj > 1 ? 's' : ''} on your board</a>` : ''}</span></div>` + cs.map(cCard).join(''); }).join('');
  }
  // ---------- Webs: each company is a web; people you reached and jobs you're tracking hang on it ----------
  const STAGE_COL = { Referrer: '#E0A100', Replied: '#059669', Accepted: '#3B6FE0', 'In touch': '#0D9488', Waiting: '#A3AEC2', 'Gone quiet': '#C7CEDB', Paused: '#C7CEDB', 'Job contact': '#7C5CD6' };
  function webHTML(people) {
    const m = new Map(), add = (name, k) => { if (!m.has(k)) m.set(k, { name, people: [], jobs: [] }); return m.get(k); };
    for (const c of people) if (c.company) add(c.company, coKey(c.company)).people.push(c);
    const allJobs = C.src !== 'tracker' && !C.stage && !C.q.trim(); // filtered: only jobs at the companies shown
    for (const j of S.jobs) { if (!j.company) continue; if (allJobs) add(j.company, coKey(j.company)).jobs.push(j); else { const g = m.get(coKey(j.company)); if (g) g.jobs.push(j); } }
    const all = [...m.values()].map(g => {
      const refs = g.people.reduce((t, c) => t + c.refs, 0), rep = g.people.filter(c => c.stage === 'Replied' || c.stage === 'In touch' || c.refs).length, acc = g.people.filter(c => c.stage === 'Accepted').length;
      return { ...g, n: g.people.length + g.jobs.length, refs, rep, acc, warm: refs ? 'gold' : rep ? 'green' : acc ? 'blue' : 'cold' };
    }).sort((a, b) => b.n - a.n || b.refs - a.refs || a.name.localeCompare(b.name));
    if (!all.length) return `<div class="empty" style="grid-column:1/-1"><b>No companies to draw yet.</b><p class="m">Add people to your tracker or jobs to your board.</p></div>`;
    // Ripple: a company whose replies or referrals went up since you last looked gets one pulse.
    let seen = {}; try { seen = JSON.parse(store.get('arachne.webs.seen') || '{}'); } catch (e) {}
    N.rip = N.rip || {}; const now = Date.now();
    for (const g of all) if (seen[g.name] !== undefined && g.rep + g.refs > seen[g.name]) N.rip[g.name] = now + 6000; // keep the pulse through re-draws
    const fresh = new Set(all.filter(g => (N.rip[g.name] || 0) > now).map(g => g.name));
    const nextSeen = {}; for (const g of all) nextSeen[g.name] = g.rep + g.refs; store.set('arachne.webs.seen', JSON.stringify(nextSeen));
    // Companies with one person or job are small webs around the edge, so the ones that matter stand out.
    const big = all.filter(g => g.n >= 2).slice(0, 40), small = all.filter(g => g.n < 2).slice(0, 60), rest = all.length - big.length - small.length;
    const placed = [];
    for (const g of big) {
      g.r = 24 + 13 * Math.sqrt(g.n); const need = g.r + 30;
      if (!placed.length) { g.x = 0; g.y = 0; placed.push(g); continue; }
      for (let t = 0; ; t += 0.07) {
        const d = 6 * t, x = d * Math.cos(t) * 1.4, y = d * Math.sin(t);
        if (placed.every(o => Math.hypot(o.x - x, o.y - y) >= o.r + 30 + need - 6)) { g.x = x; g.y = y; break; }
      }
      placed.push(g);
    }
    if (small.length) { // a loose ring (an ellipse, matching the page's shape) just outside the big webs
      const R = Math.max(80, ...placed.map(o => Math.hypot(o.x / 1.4, o.y) + o.r / 1.2)) + 46;
      let ring = 0, i = 0;
      while (i < small.length) {
        const rr = R + ring * 58, cap = Math.max(8, Math.floor((2 * Math.PI * rr) / 70)), cnt = Math.min(cap, small.length - i);
        for (let k = 0; k < cnt; k++, i++) { const a = -Math.PI / 2 + (k + (ring % 2) * 0.5) * 2 * Math.PI / cnt, g = small[i]; g.r = 14; g.x = rr * 1.4 * Math.cos(a); g.y = rr * Math.sin(a); g.small = true; }
        ring++;
      }
    }
    const list = [...big, ...small];
    const pad = 34, x0 = Math.min(...list.map(g => g.x - g.r)) - pad, x1 = Math.max(...list.map(g => g.x + g.r)) + pad, y0 = Math.min(...list.map(g => g.y - g.r)) - pad, y1 = Math.max(...list.map(g => g.y + g.r)) + pad + 30;
    const f = v => v.toFixed(1);
    const seed = s => { let h = 2166136261; for (const ch of s) h = Math.imul(h ^ ch.charCodeAt(0), 16777619); return () => ((h = Math.imul(h ^ (h >>> 15), 2246822507) ^ Math.imul(h ^ (h >>> 13), 3266489909)) >>> 0) / 4294967296; };
    const one = g => {
      const rnd = seed(g.name), k = g.small ? 6 : Math.max(7, Math.min(13, g.n + 3)), base = rnd() * Math.PI;
      // uneven spokes: each a little off its even angle and a little shorter or longer
      const sp = Array.from({ length: k }, (_, i) => ({ a: base + (i + (rnd() - 0.5) * 0.35) * 2 * Math.PI / k, l: g.r * (0.86 + rnd() * 0.22) }));
      const at = (i, fr) => { const s = sp[((i % k) + k) % k]; return [g.x + s.l * fr * Math.cos(s.a), g.y + s.l * fr * Math.sin(s.a)]; };
      let d = sp.map((_, i) => { const [a, b] = at(i, 1); return `M${f(g.x)} ${f(g.y)}L${f(a)} ${f(b)}`; }).join('');
      // capture spiral: rings of threads that sag toward the hub between spokes
      const rings = g.small ? [0.45, 0.85] : [0.22, 0.38, 0.54, 0.7, 0.86].slice(g.n > 6 ? 0 : 1);
      let thr = '';
      for (const fr of rings) {
        let p = '';
        for (let i = 0; i < k; i++) {
          const [ax, ay] = at(i, fr), [bx, by] = at(i + 1, fr), mx = (ax + bx) / 2, my = (ay + by) / 2, sag = 0.16 + rnd() * 0.08;
          p += (i ? '' : `M${f(ax)} ${f(ay)}`) + `Q${f(mx + (g.x - mx) * sag)} ${f(my + (g.y - my) * sag)} ${f(bx)} ${f(by)}`;
        }
        thr += p;
      }
      // a few loose anchor strands running off the outer spokes
      let anc = '';
      if (!g.small) for (let i = 0; i < 3; i++) { const s = sp[Math.floor(rnd() * k)], [a, b] = at(sp.indexOf(s), 1), L = 10 + rnd() * 16, aa = s.a + (rnd() - 0.5) * 0.5; anc += `M${f(a)} ${f(b)}L${f(a + L * Math.cos(aa))} ${f(b + L * Math.sin(aa))}`; }
      const items = [...g.people.map(c => ({ c })), ...g.jobs.map(j => ({ j }))];
      const dots = items.map((it, i) => {
        const lvl = [0.86, 0.62, 0.38][Math.floor(i / k) % 3], [x, y] = at(i % k, lvl);
        const lab = esc(it.c ? it.c.name : it.j.title || 'Job'), right = x >= g.x;
        const tag = `<text class="nxw-n" x="${f(x + (right ? 8 : -8))}" y="${f(y + 4)}" text-anchor="${right ? 'start' : 'end'}">${lab}</text>`;
        const hit = `<circle class="nxw-dh" cx="${f(x)}" cy="${f(y)}" r="9"/>`;
        if (it.c) return `<g class="nxw-d" onclick="event.stopPropagation();${it.c.kind === 'person' ? `NX.edit(${it.c.p.row})` : `openJob('${it.c.j.id}')`}">${hit}<circle class="nxw-p" cx="${f(x)}" cy="${f(y)}" r="${it.c.refs ? 6 : g.small ? 3.5 : 4.5}" fill="${STAGE_COL[it.c.tone] || '#A3AEC2'}"/>${tag}<title>${esc(it.c.name)} · ${esc(it.c.label)}${it.c.refs ? ` · ${it.c.refs} referral${it.c.refs > 1 ? 's' : ''}` : ''}. Click to open.</title></g>`;
        const ap = !savedCol(colOf(it.j)) || it.j.applied, s2 = g.small ? 4 : 5;
        return `<g class="nxw-d" onclick="event.stopPropagation();openJob('${it.j.id}')">${hit}<rect class="nxw-j${ap ? '' : ' saved'}" x="${f(x - s2)}" y="${f(y - s2)}" width="${s2 * 2}" height="${s2 * 2}" rx="1.5" transform="rotate(45 ${f(x)} ${f(y)})"/>${tag}<title>${esc(it.j.title || 'Job')} · ${esc(colName(it.j.col))}${refBy(it.j).length ? ` · referred by ${esc(refBy(it.j).map(p => p.Name).join(', '))}` : ''}. Click to open.</title></g>`;
      }).join('');
      const label = g.name.length > (g.small ? 16 : 22) ? g.name.slice(0, g.small ? 15 : 21) + '…' : g.name;
      const sub = [g.people.length ? `${g.people.length} ${g.people.length === 1 ? 'person' : 'people'}` : '', g.jobs.length ? `${g.jobs.length} job${g.jobs.length > 1 ? 's' : ''}` : '', g.refs ? `${g.refs} referral${g.refs > 1 ? 's' : ''}` : ''].filter(Boolean).join(' · ');
      return `<g class="nxw-g w-${g.warm}${g.small ? ' sm' : ''}${items.length <= 8 ? ' few' : ''}${fresh.has(g.name) ? ' ripple' : ''}" onclick="NX.cweb(${esc(JSON.stringify(g.name))})" style="--d:${f(-rnd() * 4)}s"><title>${esc(g.name)}: ${sub}. Click to see them.</title>
        <circle class="nxw-hit" cx="${f(g.x)}" cy="${f(g.y)}" r="${f(g.r + 10)}"/><circle class="nxw-glow" cx="${f(g.x)}" cy="${f(g.y)}" r="${f(g.r * 0.95)}"/><circle class="nxw-rip" cx="${f(g.x)}" cy="${f(g.y)}" r="${f(g.r)}"/>
        <g class="nxw-web"><path class="sp" d="${d}"/><path class="th" d="${thr}"/>${anc ? `<path class="an" d="${anc}"/>` : ''}<circle class="nxw-hub" cx="${f(g.x)}" cy="${f(g.y)}" r="${g.small ? 2 : 3}"/>${dots}</g>
        <text x="${f(g.x)}" y="${f(g.y + g.r + (g.small ? 12 : 17))}" class="nxw-t">${esc(label)}</text>${g.small ? '' : `<text x="${f(g.x)}" y="${f(g.y + g.r + 30)}" class="nxw-s">${sub}</text>`}</g>`;
    };
    const legend = [['Referrer', 'Referred you'], ['Replied', 'Replied'], ['In touch', 'In touch'], ['Accepted', 'Accepted, no reply'], ['Waiting', 'Waiting']].map(([k, l]) => `<span><i style="background:${STAGE_COL[k]}"></i>${l}</span>`).join('') + '<span><i class="j"></i>Job applied</span><span><i class="j saved"></i>Job saved</span>';
    return `<div class="nxw" style="grid-column:1/-1"><div class="nxw-leg">${legend}<span class="m" style="margin-left:auto">Gold: referrals · green: replies · small webs: one person or job. Hover for names.</span></div>
      <svg viewBox="${f(x0)} ${f(y0)} ${f(x1 - x0)} ${f(y1 - y0)}" class="nxw-svg" style="max-height:${Math.max(460, Math.min(1500, y1 - y0))}px">${list.map(one).join('')}</svg>
      ${rest ? `<p class="m" style="text-align:center">${rest} more compan${rest === 1 ? 'y' : 'ies'} not drawn. Search or use Cards to see them.</p>` : ''}</div>`;
  }
  function contacts() {
    overlay();
    const shown = cFiltered(), all = allContacts(), n = all.length, tr = all.filter(c => c.kind === 'person').length, rep = all.filter(c => c.stage === 'Replied' || c.stage === 'In touch' || c.refs).length, touch = all.filter(c => c.p && c.p.inTouch).length, refs = all.reduce((t, c) => t + c.refs, 0), cos = new Set(all.map(c => c.company).filter(Boolean)).size;
    const seg = (k, opts) => `<span class="nxc-seg">${opts.map(([v, l]) => `<button class="${C[k] === v ? 'on' : ''}" onclick="NX.cset('${k}',${JSON.stringify(v).replace(/"/g, '&quot;')})">${l}</button>`).join('')}</span>`;
    const note = api() && N.mode !== 'ready' ? `<div class="sub" style="margin:0 24px 14px">Connect your Excel tracker on the <a href="#" onclick="NX.show('today');return false">Nudge</a> page to see everyone you've reached out to here.</div>` : '';
    return `<div class="nxc-top"><h2>Network</h2>${N.mode === 'ready' ? `<button class="p" onclick="NX.edit()">＋ Add someone</button>` : ''}<span style="flex:1"></span><span class="nxc-seg">${[['web', '🕸 Webs'], ['cards', 'Cards'], ['company', 'By company']].map(([v, l]) => `<button class="${(C.web ? 'web' : C.group ? 'company' : 'cards') === v ? 'on' : ''}" onclick="NX.cview('${v}')">${l}</button>`).join('')}</span></div>
      <div class="nxc-stats">${[[n, 'people'], ...(N.data && N.data.col['Accepted?'] ? [[all.filter(c => c.stage === 'Accepted').length, 'accepted, no reply']] : []), [rep, 'replied'], ...(touch ? [[touch, 'in touch']] : []), [refs, 'referrals'], [cos, 'companies'], [tr, 'from your tracker']].map(x => `<div class="nxc-stat"><b>${x[0]}</b><span>${x[1]}</span></div>`).join('')}</div>${note}
      <div class="nxc-bar"><input id="nxc-q" placeholder="🔍 Search name, company, role, notes" value="${esc(C.q)}" oninput="NX.cq(this.value)">
        ${seg('src', [['', 'Everyone'], ['tracker', 'Tracker'], ['jobs', 'Linked to jobs']])}
        <select onchange="NX.cset('stage',this.value)"><option value="">Every stage</option>${['Waiting', 'Accepted', 'Replied', 'Referrer', 'In touch', 'Gone quiet', 'Paused', 'Job contact'].map(x => `<option ${C.stage === x ? 'selected' : ''}>${x}</option>`).join('')}</select>
        <select onchange="NX.cset('sort',this.value)">${[['value', 'Most valuable'], ['recent', 'Recently in touch'], ['warmth', 'Warmest'], ['name', 'Name'], ['company', 'Company']].map(o => `<option value="${o[0]}" ${C.sort === o[0] ? 'selected' : ''}>Sort: ${o[1]}</option>`).join('')}</select>
        <span class="m" id="nxc-n">${shown.length} shown</span></div>
      <div class="nxc-grid" id="nxc-body">${cBody(shown)}</div>`;
  }

  window.rFollow = page;
  window.NX = {
    fSync, fStep, fRef, fFlag, fRel, fWarm, fGrow, fLi, fName, fKey,
    schedule, scDay, scFind, scPick, scSave, scDrop, scKey, scCopy,
    show, act, edit, saveEdit, repair, undo, redo, present, endPresent, restore, pq,
    wayEdit: v => { N.wayMsg = v; },
    wayCopy: async row => { const t = N.wayMsg || ''; try { await navigator.clipboard.writeText(t); } catch (e) { const a = el('nx-way-msg'); if (a) { a.select(); document.execCommand('copy'); } } toast('Message copied. Paste it into LinkedIn, then click Mark as sent.'); },
    wayDone: row => { const p = byRow(row); if (p) fuSet(p, `Reached out to ${first(p)} about this job.`, { 'Last check-in': tday(), ...planDone(p) }); if (typeof drawJob === 'function' && cur) drawJob(); },
    tq, contacts, cq: v => { C.q = v; const l = cFiltered(), b = el('nxc-body'); if (b) b.innerHTML = cBody(l); const n = el('nxc-n'); if (n) n.textContent = l.length + ' shown'; },
    cset: (k, v) => { C[k] = v; render(); },
    cview: v => { C.web = v === 'web'; C.group = v === 'company'; render(); },
    cweb: name => { C.web = false; C.group = true; C.q = name; render(); scrollTo(0, 0); },
    job: jobAct, cleanup, cleanGo, only: k => { N.show = k; render(); },
    peopleCount: () => (N.data ? N.data.list.length : 0),
    canUndo: () => N.undo.length > 0, canRedo: () => N.redo.length > 0,
    due: () => { const d = due(); return d.late + d.today; },
    jobBox, jobBadge, refBy, refReady: () => N.mode === 'ready' && !!N.data, refQ, refNew, refPick, refPQ, refPicked, refKey, fJobs, fJobAdd, fJobDel,
    refSet: (row, id, on) => { const p = byRow(row), j = S.jobs.find(x => x.id === id); if (p && j) setRef(p, j, !!on); },
    lastUndo: () => (N.undo.length ? N.undo[N.undo.length - 1].at : 0),
    tier: (row, t) => setTier(row, t),
    pf: (k, v) => { N[k] = v; render(); },
    more: s => { N.more[s] = true; render(); },
    remind: toggleRemind,
    reload: announce => load(!!announce),
    lock: () => { if (!N.locked) return; N.ignoreLock = !N.ignoreLock; render(); toast(N.ignoreLock ? 'Editing anyway. Close Excel before it saves, or its copy wins.' : 'Back to read-only while Excel has it open.'); },
    excel: () => api().open().then(ok => { if (!ok) toast("Couldn't open the file."); }),
    jobs: row => { const p = byRow(row); if (!p) return; view = 'board'; q = String(p.Company).toLowerCase(); render(); },
    company: co => { closeM(); view = 'nudge'; N.sub = 'people'; N.pq = co; render(); },
    choose: async () => { const p = await api().pick(); if (p) { N.path = p; N.undo = []; N.redo = []; N.vers = null; N.mode = 'boot'; render(); await load(); poll(); reminders(); } },
    use: async i => { const f = (N.found || [])[i]; if (f && await api().use(f.path)) { N.path = f.path; N.mode = 'boot'; render(); await load(); poll(); reminders(); } },
    rescan: () => { N.found = null; render(); },
    snapNow: async () => { await snapshot(true); N.vers = null; toast('Backup updated.'); render(); },
    openVer: i => { const v = (N.vers || [])[i]; if (v) api().open(v.name); }
  };
  boot().catch(e => { N.mode = 'error'; N.err = e.message || String(e); });
  if (!api()) reminders();
})();
