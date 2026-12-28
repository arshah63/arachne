// ---- Nudge core: read and patch an .xlsx without touching anything else in it ----
// Works in the browser (DOMParser, XMLSerializer, JSZip globals) and in node tests (injected).
const NudgeCore = (env) => {
  const { JSZip, DOMParser, XMLSerializer } = env;
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const XMLNS = 'http://www.w3.org/XML/1998/namespace';
  const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const kids = (el, tag) => { const out = []; for (let n = el.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && (!tag || n.localName === tag)) out.push(n); return out; };
  const parse = (s) => new DOMParser().parseFromString(s, 'application/xml');
  const ser = (d) => { let s = new XMLSerializer().serializeToString(d); s = s.replace(/^<\?xml[^>]*\?>\s*/, ''); return DECL + s; };
  const colIdx = (letters) => { let n = 0; for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64); return n; };
  const colName = (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const splitRef = (ref) => { const m = /^([A-Z]+)(\d+)$/.exec(ref); return [m[1], +m[2]]; };

  async function open(bytes) {
    const zip = await JSZip.loadAsync(bytes);
    const wbx = parse(await zip.file('xl/workbook.xml').async('string'));
    const rels = parse(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
    const relMap = {};
    for (const r of Array.from(rels.getElementsByTagName('Relationship'))) relMap[r.getAttribute('Id')] = r.getAttribute('Target');
    const sheets = {};
    for (const s of Array.from(wbx.getElementsByTagName('sheet'))) {
      let t = relMap[s.getAttribute('r:id')];
      if (!t) continue;
      t = t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
      sheets[s.getAttribute('name')] = t;
    }
    let sst = [];
    const sf = zip.file('xl/sharedStrings.xml');
    if (sf) {
      const d = parse(await sf.async('string'));
      sst = Array.from(d.getElementsByTagName('si')).map((si) => Array.from(si.getElementsByTagName('t')).map((t) => t.textContent).join(''));
    }
    return { zip, sheets, sst, docs: {}, dirty: new Set() };
  }

  async function doc(book, name) {
    if (book.docs[name]) return book.docs[name];
    const p = book.sheets[name];
    if (!p) throw new Error(`The workbook has no "${name}" tab.`);
    const d = parse(await book.zip.file(p).async('string'));
    book.docs[name] = d;
    return d;
  }

  function cellValue(c, sst) {
    const t = c.getAttribute('t');
    if (t === 'inlineStr') return Array.from(c.getElementsByTagName('t')).map((x) => x.textContent).join('');
    const v = kids(c, 'v')[0];
    if (!v) return null;
    const x = v.textContent;
    if (t === 's') return sst[+x] ?? null;
    if (t === 'str' || t === 'e') return x === '' ? null : x;
    if (t === 'b') return x === '1';
    return x === '' ? null : +x;
  }

  // Whole sheet as Map(row -> Map(colLetters -> value))
  async function grid(book, name) {
    const d = await doc(book, name);
    const sd = d.getElementsByTagName('sheetData')[0];
    const out = new Map();
    for (const row of kids(sd, 'row')) {
      const rn = +row.getAttribute('r');
      const m = new Map();
      for (const c of kids(row, 'c')) {
        const v = cellValue(c, book.sst);
        if (v !== null && v !== '') m.set(splitRef(c.getAttribute('r'))[0], v);
      }
      if (m.size) out.set(rn, m);
    }
    return out;
  }

  function findRow(sd, rn, create) {
    for (const row of kids(sd, 'row')) {
      const r = +row.getAttribute('r');
      if (r === rn) return row;
      if (r > rn) {
        if (!create) return null;
        const nr = sd.ownerDocument.createElementNS(NS, 'row');
        nr.setAttribute('r', String(rn));
        sd.insertBefore(nr, row);
        return nr;
      }
    }
    if (!create) return null;
    const nr = sd.ownerDocument.createElementNS(NS, 'row');
    nr.setAttribute('r', String(rn));
    sd.appendChild(nr);
    return nr;
  }
  function findCell(row, ref, create) {
    const ci = colIdx(splitRef(ref)[0]);
    for (const c of kids(row, 'c')) {
      const r = c.getAttribute('r');
      if (r === ref) return c;
      if (colIdx(splitRef(r)[0]) > ci) {
        if (!create) return null;
        const nc = row.ownerDocument.createElementNS(NS, 'c');
        nc.setAttribute('r', ref);
        row.insertBefore(nc, c);
        return nc;
      }
    }
    if (!create) return null;
    const nc = row.ownerDocument.createElementNS(NS, 'c');
    nc.setAttribute('r', ref);
    row.appendChild(nc);
    return nc;
  }

  // Raw XML of a cell (null if absent) so undo can put back formulas exactly.
  async function rawCell(book, sheet, ref) {
    const d = await doc(book, sheet);
    const row = findRow(d.getElementsByTagName('sheetData')[0], splitRef(ref)[1], false);
    const c = row && findCell(row, ref, false);
    return c ? new XMLSerializer().serializeToString(c) : null;
  }
  async function getValue(book, sheet, ref) {
    const d = await doc(book, sheet);
    const row = findRow(d.getElementsByTagName('sheetData')[0], splitRef(ref)[1], false);
    const c = row && findCell(row, ref, false);
    return c ? cellValue(c, book.sst) : null;
  }

  // ---- cell styles ----
  async function styles(book) {
    if (book.st !== undefined) return book.st;
    const f = book.zip.file('xl/styles.xml'), d = f && parse(await f.async('string')), xfs = d && d.getElementsByTagName('cellXfs')[0];
    if (!xfs) return (book.st = null);
    const codes = {}; for (const n of Array.from(d.getElementsByTagName('numFmt'))) if (n.parentNode.localName === 'numFmts') codes[n.getAttribute('numFmtId')] = n.getAttribute('formatCode');
    return (book.st = { d, xfs, codes, list: kids(xfs, 'xf'), made: {} });
  }
  // Does this style show a number as a calendar date? (Built-in formats, or a custom one with a day, month or year in it.)
  function showsDate(st, s) {
    const x = st.list[+(s || 0)]; if (!x) return false;
    const id = +(x.getAttribute('numFmtId') || 0);
    if (st.codes[id] !== undefined) { const c = st.codes[id].split(';')[0].replace(/"[^"]*"|\\.|_.|\*.|\[[^\]]*\]/g, ''); return /[dy]|m{3}/i.test(c) && !/General/i.test(c); }
    return (id >= 14 && id <= 17) || id === 22 || (id >= 27 && id <= 31) || id === 36 || (id >= 50 && id <= 54) || id === 57 || id === 58;
  }
  // The cell's own style with a date format added, so its alignment, fill and borders stay.
  function dated(book, st, s, fmt) {
    const from = +(s || 0), key = from + ':' + fmt; if (st.made[key] !== undefined) return st.made[key];
    const x = (st.list[from] || st.list[0]).cloneNode(true);
    x.setAttribute('numFmtId', String(fmt)); x.setAttribute('applyNumberFormat', '1');
    const look = (y) => new XMLSerializer().serializeToString(y).replace(/ (applyNumberFormat|xmlns)="[^"]*"/g, '');
    const have = st.list.findIndex((y) => look(y) === look(x)); if (have >= 0) return (st.made[key] = have);
    st.xfs.appendChild(x); st.list.push(x); st.xfs.setAttribute('count', String(st.list.length));
    book.zip.file('xl/styles.xml', ser(st.d));
    return (st.made[key] = st.list.length - 1);
  }
  // The date format the column already uses (the nearest dated cell above, else below), else built-in 15 (d-mmm-yy).
  function columnFormat(st, sd, col, rn) {
    let up = null, down = null;
    for (const row of kids(sd, 'row')) {
      const r = +row.getAttribute('r'); if (r === rn || r < 2) continue;
      const c = findCell(row, col + r, false);
      if (!c || !kids(c, 'v')[0] || c.getAttribute('t') === 's' || !showsDate(st, c.getAttribute('s'))) continue;
      const id = st.list[+c.getAttribute('s')].getAttribute('numFmtId');
      if (r < rn) up = id; else { down = id; break; }
    }
    return up ?? down ?? '15';
  }
  async function dateCell(book, sd, c) {
    const st = await styles(book); if (!st || showsDate(st, c.getAttribute('s'))) return false;
    const [col, rn] = splitRef(c.getAttribute('r'));
    c.setAttribute('s', String(dated(book, st, c.getAttribute('s'), columnFormat(st, sd, col, rn))));
    return true;
  }

  // ---- formulas ----
  // Move a formula by some rows and columns, the way Excel does when you fill it ($ parts stay put).
  function shift(f, dr, dc) {
    const cell = /(^|[^A-Za-z0-9_.$])(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_.(])/g;
    return f.split(/("(?:[^"]|"")*"|'(?:[^']|'')*'!|\[[^\]]*\])/).map((part, i) => i % 2 ? part : part.replace(cell, (m, pre, ca, c, ra, r) => {
      const n = ca ? colIdx(c) : colIdx(c) + dc, k = ra ? +r : +r + dr;
      return n < 1 || k < 1 ? pre + '#REF!' : pre + ca + colName(n) + ra + k;
    })).join('');
  }
  // Excel can store a filled-down formula once and have the other cells point at it. Before that one cell is
  // overwritten, give the others their own copy, or they would lose their formula.
  function unshare(sd, c) {
    const f = kids(c, 'f')[0]; if (!f || f.getAttribute('t') !== 'shared' || !f.textContent) return;
    for (const row of kids(sd, 'row')) for (const o of kids(row, 'c')) {
      const g = o !== c && kids(o, 'f')[0];
      if (!g || g.getAttribute('t') !== 'shared' || g.getAttribute('si') !== f.getAttribute('si') || g.textContent) continue;
      g.textContent = moved(f.textContent, c, o); g.removeAttribute('t'); g.removeAttribute('si');
    }
  }
  const moved = (f, from, to) => { const [a, r] = splitRef(from.getAttribute('r')), [b, q] = splitRef(to.getAttribute('r')); return shift(f, q - r, colIdx(b) - colIdx(a)); };
  // A cell's formula as text, also when it points at a shared one. Null for no formula, or one that can't be copied.
  function formulaOf(sd, c) {
    const f = kids(c, 'f')[0]; if (!f || (f.getAttribute('t') || 'normal') !== 'normal' && f.getAttribute('t') !== 'shared') return null;
    if (f.textContent) return f.textContent;
    for (const row of kids(sd, 'row')) for (const o of kids(row, 'c')) {
      const g = kids(o, 'f')[0];
      if (g && g.getAttribute('t') === 'shared' && g.getAttribute('si') === f.getAttribute('si') && g.textContent) return moved(g.textContent, o, c);
    }
    return null;
  }
  // Which cell in the column a row should copy its formula from: the nearest one above that has a formula, else null.
  function formulaAbove(sd, col, rn) {
    let hit = null;
    for (const row of kids(sd, 'row')) { const r = +row.getAttribute('r'); if (r >= rn) break; const c = r > 1 && findCell(row, col + r, false); if (c && kids(c, 'f')[0]) hit = c; }
    return hit;
  }
  // Fill a column's formula into an empty cell, with the look of the cell it came from.
  async function fillFormula(book, sheet, ref) {
    const d = await doc(book, sheet), sd = d.getElementsByTagName('sheetData')[0], [col, rn] = splitRef(ref);
    const from = formulaAbove(sd, col, rn), text = from && formulaOf(sd, from); if (!text) return false;
    const c = findCell(findRow(sd, rn, true), ref, true); if (c.firstChild) return false;
    const f = d.createElementNS(NS, 'f'); f.textContent = moved(text, from, c); c.appendChild(f); c.removeAttribute('t');
    if (from.getAttribute('s')) c.setAttribute('s', from.getAttribute('s'));
    book.dirty.add(sheet); return true;
  }

  // What needs putting right in the people sheet, as edits for apply(): dates shown as plain numbers, replies with
  // both dates but no reply speed formula, and Excel's "Show Formulas" view left on. None of them changes a value.
  async function problems(book, sheet, { dateCols, speed, sent, reply, rows }) {
    const out = [], st = await styles(book), d = await doc(book, sheet), sd = d.getElementsByTagName('sheetData')[0], want = new Set(rows);
    for (const row of kids(sd, 'row')) {
      const rn = +row.getAttribute('r'); if (!want.has(rn)) continue;
      const at = (col) => (col ? findCell(row, col + rn, false) : null), num = (col) => { const c = at(col), v = c && cellValue(c, book.sst); return typeof v === 'number' ? v : null; };
      if (st) for (const col of dateCols) { const v = num(col); if (v >= 36526 && v < 73051 && !showsDate(st, at(col).getAttribute('s'))) out.push({ sheet, ref: col + rn, kind: 'format' }); } // 2000 to 2099
      const c = at(speed), from = speed && num(sent) && num(reply) && !(c && c.firstChild) && formulaAbove(sd, speed, rn);
      if (from && formulaOf(sd, from)) out.push({ sheet, ref: speed + rn, kind: 'fill' });
    }
    if (Array.from(d.getElementsByTagName('sheetView')).some((v) => /^(1|true)$/.test(v.getAttribute('showFormulas') || ''))) out.push({ sheet, ref: 'A1', kind: 'view' });
    return out;
  }
  async function apply(book, e) {
    if (e.kind === 'fill') return fillFormula(book, e.sheet, e.ref);
    if (!e.kind) return setValue(book, e.sheet, e.ref, e.value, { date: !!e.date });
    const d = await doc(book, e.sheet);
    if (e.kind === 'view') for (const v of Array.from(d.getElementsByTagName('sheetView'))) v.removeAttribute('showFormulas');
    else { const sd = d.getElementsByTagName('sheetData')[0], row = findRow(sd, splitRef(e.ref)[1], false), c = row && findCell(row, e.ref, false); if (c) await dateCell(book, sd, c); }
    book.dirty.add(e.sheet);
  }

  async function setValue(book, sheet, ref, value, opts) {
    const d = await doc(book, sheet);
    const row = findRow(d.getElementsByTagName('sheetData')[0], splitRef(ref)[1], true);
    const c = findCell(row, ref, true);
    const sd = d.getElementsByTagName('sheetData')[0];
    if (opts && opts.date && typeof value === 'number') await dateCell(book, sd, c);
    unshare(sd, c);
    while (c.firstChild) c.removeChild(c.firstChild);
    c.removeAttribute('t');
    if (value !== null && value !== undefined && value !== '') {
      if (typeof value === 'number') {
        const v = d.createElementNS(NS, 'v'); v.textContent = String(value); c.appendChild(v);
      } else {
        c.setAttribute('t', 'inlineStr');
        const is = d.createElementNS(NS, 'is'); const t = d.createElementNS(NS, 't');
        t.setAttributeNS(XMLNS, 'xml:space', 'preserve'); t.textContent = String(value);
        is.appendChild(t); c.appendChild(is);
      }
    }
    book.dirty.add(sheet);
  }

  // Put a cell back exactly as captured by rawCell (formula, style and all).
  async function setRaw(book, sheet, ref, xml) {
    const d = await doc(book, sheet);
    const row = findRow(d.getElementsByTagName('sheetData')[0], splitRef(ref)[1], true);
    const c = findCell(row, ref, true);
    unshare(d.getElementsByTagName('sheetData')[0], c);
    if (xml === null) { row.removeChild(c); book.dirty.add(sheet); return; }
    const frag = parse(xml.replace(/^<c\b(?![^>]*xmlns=)/, `<c xmlns="${NS}"`)).documentElement;
    row.replaceChild(d.importNode(frag, true), c);
    book.dirty.add(sheet);
  }

  async function save(book) {
    const z = book.zip;
    for (const name of book.dirty) z.file(book.sheets[name], ser(book.docs[name]));
    // Drop the calc chain (Excel rebuilds it) and ask Excel to recalculate on open.
    if (z.file('xl/calcChain.xml')) {
      z.remove('xl/calcChain.xml');
      const ct = parse(await z.file('[Content_Types].xml').async('string'));
      for (const o of Array.from(ct.getElementsByTagName('Override'))) if (/calcChain/.test(o.getAttribute('PartName'))) o.parentNode.removeChild(o);
      z.file('[Content_Types].xml', ser(ct));
      const rels = parse(await z.file('xl/_rels/workbook.xml.rels').async('string'));
      for (const r of Array.from(rels.getElementsByTagName('Relationship'))) if (/calcChain$/.test(r.getAttribute('Type'))) r.parentNode.removeChild(r);
      z.file('xl/_rels/workbook.xml.rels', ser(rels));
    }
    const wbx = parse(await z.file('xl/workbook.xml').async('string'));
    let cp = wbx.getElementsByTagName('calcPr')[0];
    if (!cp) { // Excel only accepts it in its place in the list, so it goes before whatever must follow it
      cp = wbx.createElementNS(NS, 'calcPr');
      const after = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'];
      wbx.documentElement.insertBefore(cp, kids(wbx.documentElement).find((n) => after.includes(n.localName)) || null); }
    cp.setAttribute('fullCalcOnLoad', '1');
    if (!cp.getAttribute('iterate')) cp.setAttribute('iterate', '1');
    z.file('xl/workbook.xml', ser(wbx));
    book.dirty.clear();
    return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  return { open, grid, getValue, rawCell, setValue, setRaw, apply, problems, shift, save, colName, colIdx, splitRef };
};

// ---- Referrals per job: the tracker's "Referred for" cell, e.g. "Process Engineer @ Intel; Yield Engineer @ TSMC" ----
const JobRefs = (() => {
  const coKeys = new Map(); // every page compares company names, thousands of times, so each name is worked out once
  const coKey = s => { let k = coKeys.get(s); if (k === undefined) coKeys.set(s, k = coKey0(s)); return k; };
  const coKey0 = s => String(s || '').toLowerCase().replace(/[.,'’]/g, '').replace(/&/g, ' and ')
    .replace(/\b(inc|llc|ltd|limited|corp|corporation|co|company|plc|gmbh|group|holdings|technologies|technology)\b/g, '').replace(/\s+/g, ' ').trim();
  const flat = s => String(s ?? '').toLowerCase().replace(/\s+/g, ' ').trim();
  const clean = s => String(s ?? '').replace(/[;\r\n]+/g, ',').replace(/\s+/g, ' ').trim();
  // One job per line, or separated by semicolons. A bare Yes/No says nothing about which job, so it isn't an entry.
  const split = v => { const seen = new Set(); return String(v ?? '').split(/[;\r\n]+/).map(s => s.trim()).filter(s => s && !/^(yes|y|no|n|-|–)$/i.test(s) && !seen.has(flat(s)) && seen.add(flat(s))); };
  const join = list => list.join('; ') || null;
  const base = j => clean(`${j.title || 'Untitled'} @ ${j.company || '?'}`);
  // What Arachne writes for a job. Jobs with the same title and company get a [tag] to tell them apart.
  function text(j, jobs, ids = {}) {
    const b = base(j), twins = jobs.filter(x => x !== j && flat(base(x)) === flat(b)), held = ids[flat(b)];
    if (!twins.length && (!held || held === j.id || !jobs.some(x => x.id === held))) return b;
    const tags = x => [x.jobId, x.location, x.added ? 'saved ' + String(x.added).slice(0, 10) : '', x.id].map(clean);
    const mine = tags(j), i = mine.findIndex((t, k) => t && !twins.some(x => flat(tags(x)[k]) === flat(t)));
    return `${b} [${mine[i < 0 ? 3 : i]}]`;
  }
  // Which job an entry means. `ids` remembers entries already matched, so renaming a job keeps its referrals.
  // Typed by hand: the company can be left out (the person's own is assumed), as can part of the title, if only one job fits.
  function find(entry, company, jobs, ids = {}) {
    const e = flat(entry), known = ids[e] && jobs.find(j => j.id === ids[e]); if (known) return { j: known, exact: true };
    const full = jobs.filter(j => flat(text(j, jobs, ids)) === e); if (full.length === 1) return { j: full[0], exact: true };
    const m = /^(.*\S)\s*(?:@|\bat\b)\s*(.+?)$/i.exec(entry.replace(/\s*\[[^\]]*\]$/, '')), named = m && jobs.some(j => coKey(j.company) === coKey(m[2]));
    const id = jobs.filter(j => j.jobId && flat(j.jobId) === e.replace(/^#/, '')); if (id.length === 1) return { j: id[0] };
    if (m && !named && /@/.test(entry)) return null; // names a company that has no jobs on the board
    const co = coKey(named ? m[2] : company), title = flat(named ? m[1] : entry), here = jobs.filter(j => co && coKey(j.company) === co);
    const same = here.filter(j => flat(clean(j.title)) === title); if (same.length) return same.length === 1 ? { j: same[0] } : null;
    const words = title.split(/[^a-z0-9+#]+/).filter(Boolean), part = here.filter(j => { const t = new Set(flat(j.title).split(/[^a-z0-9+#]+/)); return words.length && words.every(w => t.has(w)); });
    if (part.length) return part.length === 1 ? { j: part[0] } : null;
    const only = jobs.filter(j => coKey(j.company) && coKey(j.company) === coKey(entry)); // just a company name
    return only.length === 1 ? { j: only[0] } : null;
  }
  return { coKey, flat, split, join, text, find };
})();

// ---- Tracker logic: mirrors the formulas in the workbook ----
const Tracker = (() => {
  const EPOCH = Date.UTC(1899, 11, 30);
  const todaySerial = () => { const d = new Date(); return Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - EPOCH) / 864e5); };
  const toDate = (s) => { const u = new Date(EPOCH + s * 864e5); return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate()); };
  const SETTING_KEYS = [
    ['fu1', 'Follow-up 1', 5], ['fu2', 'Follow-up 2', 7], ['fu3', 'Follow-up 3', 10],
    ['kwc', 'Check in with a green', 21], ['kwr', 'Check in with a referrer', 30], ['win', '"This week"', 7],
    ['wref', 'Per referral', 20], ['wcap', 'Referral points cap', 40], ['wcon', 'Connected (green)', 10],
    ['w1', 'Connected within 1', 15], ['w3', 'Connected within 3', 10], ['w7', 'Connected within 7', 5],
    ['wcall', 'Call or chat', 10], ['wwarm', 'Warm relation', 5], ['wheat', 'Per warmth point', 4],
    ['wt1', 'Works at a Tier 1', 10], ['wt2', 'Works at a Tier 2', 5], ['wt3', 'Works at a Tier 3', 0],
  ];
  function settings(grid) {
    const out = {};
    for (const [k, , d] of SETTING_KEYS) out[k] = d;
    if (!grid) return out;
    for (const [, m] of grid) {
      const lab = m.get('A'); const v = m.get('B');
      if (typeof lab !== 'string' || typeof v !== 'number') continue;
      for (const [k, p] of SETTING_KEYS) if (lab.startsWith(p)) out[k] = v;
    }
    return out;
  }
  function tiers(grid) {
    const map = new Map(); const rows = new Map(); let last = 3;
    if (!grid) return { map, rows, last };
    for (const [r, m] of grid) {
      if (r < 4) continue;
      const co = m.get('A');
      if (typeof co === 'string' && co.trim()) {
        rows.set(co.trim().toLowerCase(), r); last = Math.max(last, r);
        const t = m.get('B'); if (typeof t === 'string' && /^Tier [123]$/.test(t)) map.set(co.trim().toLowerCase(), t);
      }
    }
    return { map, rows, last };
  }
  const INPUTS = ['Name', 'Company', 'Role', 'Location', 'LinkedIn URL', 'Relation', 'Intro via', 'Batch', 'Date sent', 'Connected?', 'Connected date',
    'Nudge 1 sent?', 'Nudge 1 date', 'Nudge 2 sent?', 'Nudge 2 date', 'Nudge 3 sent?', 'Nudge 3 date', 'Referrals', 'First referral date',
    'Call / chat held?', 'Call date', 'Last check-in', 'Pause follow-ups?', 'Notes', 'Connection message', 'Warmth', 'Reply speed', 'Accepted?', 'In touch?', 'Referred for'];
  // Other names for the same columns, most specific first. Matching ignores case and extra spaces.
  const ALIASES = {
    'Date sent': ['Date Request Sent', 'Request Sent', 'Date Sent', 'Date Messaged', 'Date', 'Sent'],
    'Connected?': ['Response', 'Responded', 'Replied', 'Connected'],
    'Connected date': ['Date First Reply', 'First Reply', 'First Reply Date', 'Reply Date', 'Date Replied'],
    'Referrals': ['Referral', 'Referred'],
    'Referred for': ['Referral For', 'Referred To', 'Referred Job', 'Referred Jobs', 'Referral Job', 'Referral Jobs', 'Job Referred', 'Jobs Referred', 'Job Referral'],
    'Warmth': ['Warmth Score', 'Warmth (1-5)', 'Warmth'],
    'Reply speed': ['Reply Speed (days)', 'Reply Speed', 'Days to Reply'],
    'Notes': ['Note'],
    'In touch?': ['In Touch', 'In Contact', 'Active Contact', 'Long Term Contact', 'Long-term Contact', 'Regular Contact', 'Keep In Touch', 'Close Contact'],
    'Accepted?': ['Accepted Req Not Replied', 'Accepted Request Not Replied', 'Accepted, Not Replied', 'Accepted Not Replied', 'Accepted Request', 'Connection Accepted', 'Accepted'],
  };
  const norm = (h) => String(h).trim().toLowerCase().replace(/\s+/g, ' ');
  const yes = (v) => /^(y|yes|true|x|✓|✔|replied|responded|connected|accepted)$/i.test(String(v ?? '').trim()) || v === true;
  const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  const ser = (y, m, d) => Math.round((Date.UTC(y, m, d) - EPOCH) / 864e5);
  // Dates typed as text: "5th July 2026", "July 5, 2026", "5 Jul 26", "7/5/2026", "2026-07-05".
  function parseDate(v) {
    if (typeof v !== 'string' || !v.trim()) return null;
    const t = v.trim().toLowerCase().replace(/(\d)(st|nd|rd|th)\b/g, '$1').replace(/[,.]/g, ' ').replace(/\s+/g, ' ');
    const yr = (y) => (y < 100 ? 2000 + y : y);
    let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(t); if (m) return ser(+m[1], m[2] - 1, +m[3]);
    m = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/.exec(t); if (m) return ser(yr(+m[3]), m[1] - 1, +m[2]);
    m = /^(\d{1,2}) ([a-z]+) (\d{2,4})$/.exec(t); if (m && MONTHS.indexOf(m[2].slice(0, 3)) >= 0) return ser(yr(+m[3]), MONTHS.indexOf(m[2].slice(0, 3)), +m[1]);
    m = /^([a-z]+) (\d{1,2}) (\d{2,4})$/.exec(t); if (m && MONTHS.indexOf(m[1].slice(0, 3)) >= 0) return ser(yr(+m[3]), MONTHS.indexOf(m[1].slice(0, 3)), +m[2]);
    return null;
  }
  const DATES = new Set(['Date sent', 'Connected date', 'Nudge 1 date', 'Nudge 2 date', 'Nudge 3 date', 'First referral date', 'Call date', 'Last check-in']);

  function people(grid, S, T, today = todaySerial()) {
    const head = grid.get(1) || new Map();
    const col = {};
    for (const [c, v] of head) if (typeof v === 'string') col[v.trim()] = c;
    // Simpler trackers use other names for the same things (e.g. Job_Tracker.xlsx's "Outreach tracker" sheet).
    const alias = {};
    const byNorm = {}; for (const [h, c] of Object.entries(col)) byNorm[norm(h)] = [h, c];
    for (const h of INPUTS) if (!col[h] && byNorm[norm(h)]) col[h] = byNorm[norm(h)][1];
    for (const [h, alts] of Object.entries(ALIASES)) if (!col[h]) { const a = alts.find((x) => byNorm[norm(x)]); if (a) { col[h] = byNorm[norm(a)][1]; alias[h] = byNorm[norm(a)][0]; } }
    // Last resort: a header that merely contains a telling word, e.g. "Warmth (1–5 scale)" or "First reply on".
    const LOOSE = { 'Warmth': /warmth/, 'Connected date': /first ?reply|repl(y|ied) (date|on)/, 'Date sent': /request sent|date sent|sent on/, 'Reply speed': /reply speed|days to (reply|respond)/, 'Accepted?': /accept/, 'In touch?': /in touch|in contact|active contact|long.?term|regular contact/, 'Referred for': /referr\w* (for|to|jobs?)\b|jobs? referr/ };
    for (const [h, re] of Object.entries(LOOSE)) if (!col[h]) { const k = Object.keys(byNorm).find((x) => re.test(x)); if (k) { col[h] = byNorm[k][1]; alias[h] = byNorm[k][0]; } }
    let maxCol = 0; for (const c of head.keys()) { let n = 0; for (const ch of c) n = n * 26 + (ch.charCodeAt(0) - 64); maxCol = Math.max(maxCol, n); }
    if (!col.Name) throw new Error('The Contacts tab needs a "Name" column in row 1.');
    const out = []; let lastRow = 1; let firstEmpty = null;
    const maxRow = Math.max(...grid.keys());
    for (let r = 2; r <= maxRow + 1; r++) {
      const m = grid.get(r) || new Map();
      const get = (h) => (col[h] ? m.get(col[h]) : undefined) ?? null;
      const name = get('Name');
      if (name === null || String(name).trim() === '') { if (firstEmpty === null) firstEmpty = r; continue; }
      lastRow = r;
      const p = { row: r };
      for (const h of INPUTS) { let v = get(h); if (DATES.has(h) && typeof v !== 'number') v = parseDate(v); p[h] = v; }
      out.push(derive(p, S, T, today));
    }
    return { col, alias, maxCol, list: out, firstEmpty: firstEmpty ?? lastRow + 1 };
  }

  function derive(p, S, T, today) {
    const Y = (h) => yes(p[h]);
    const n = (h) => (typeof p[h] === 'number' ? p[h] : 0);
    const refNum = /\d+/.exec(String(p.Referrals ?? '')); // "13", "Yes (2)", "2 referrals" all read as the number
    const refsTyped = typeof p.Referrals === 'number' ? p.Referrals : refNum ? +refNum[0] : /^\s*y/i.test(String(p.Referrals ?? '')) || yes(p.Referrals) ? 1 : 0;
    const refs = Math.max(refsTyped, JobRefs.split(p['Referred for']).length); // naming a job counts, even with no number typed
    const fs = (Y('Nudge 1 sent?') ? 1 : 0) + (Y('Nudge 2 sent?') ? 1 : 0) + (Y('Nudge 3 sent?') ? 1 : 0);
    const sent = n('Date sent'), cd = n('Connected date');
    // Replying is shown by a Yes in Response or by a first-reply date.
    const replied = Y('Connected?') || cd > 0;
    // "Accepted, not replied": a Yes, a date, or any mark other than No in that column.
    const acc = p['Accepted?'], accepted = replied || (acc !== null && acc !== undefined && String(acc).trim() !== '' && !/^(no|n|false|0|-|–)$/i.test(String(acc).trim()));
    const dtc = sent && cd ? Math.max(0, cd - sent) : typeof p['Reply speed'] === 'number' ? Math.max(0, p['Reply speed']) : null;
    const warmth = typeof p.Warmth === 'number' ? Math.max(0, Math.min(5, p.Warmth)) : (+String(p.Warmth ?? '').match(/\d+/)?.[0] || 0);
    const nbg = cd ? ['Nudge 1 date', 'Nudge 2 date', 'Nudge 3 date'].filter((h) => n(h) && n(h) <= cd).length : null;
    const last = Math.max(sent, cd, n('Nudge 1 date'), n('Nudge 2 date'), n('Nudge 3 date'), n('First referral date'), n('Call date'), n('Last check-in')) || null;
    let stage = 'Waiting';
    // "In touch": people you talk to regularly. Shown as a good thing, and never nudged.
    const inTouch = Y('In touch?');
    if (Y('Pause follow-ups?')) stage = 'Paused';
    else if (inTouch) stage = 'In touch';
    else if (refs > 0) stage = 'Referrer';
    else if (replied) stage = 'Replied';
    else if (accepted && fs < 3) stage = 'Accepted';
    else if (fs >= 3) stage = 'Gone quiet';
    // How a person is shown. Whoever referred you is gold everywhere, even when they're also In touch or Paused;
    // `stage` alone still decides who gets nudged.
    const tone = refs > 0 ? 'Referrer' : stage, label = tone === stage ? stage : `Referrer · ${stage.toLowerCase()}`;
    let next = null, action = '';
    // No reminders for people who haven't replied: LinkedIn won't let you message someone who hasn't accepted.
    if (stage === 'Waiting') {
      action = 'Waiting for them to accept';
    } else if (stage === 'Accepted') { // they accepted, so you can message them: nudge on the usual schedule
      const lo = Math.max(sent, n('Nudge 1 date'), n('Nudge 2 date'), n('Nudge 3 date'));
      next = lo ? lo + [S.fu1, S.fu2, S.fu3][fs] : today;
      action = ['Nudge #1', 'Nudge #2', 'Last nudge'][fs];
    } else if (stage === 'Replied' || stage === 'Referrer') {
      next = last ? last + (stage === 'Referrer' ? S.kwr : S.kwc) : today;
      action = stage === 'Referrer' ? 'Say thanks, share news' : "Check in, ask what's next";
    }
    // A nudge you scheduled yourself (plan: { d: day, why, msg }) replaces the usual rhythm until it's done, whatever the stage.
    if (p.plan && p.plan.d) { next = p.plan.d; action = p.plan.why || 'Your scheduled nudge'; }
    let status = '';
    if (next !== null) status = next < today ? 'Late' : next === today ? 'Today' : next - today <= S.win ? 'This week' : 'Later';
    const co = String(p.Company ?? '').trim();
    const tier = co ? T.map.get(co.toLowerCase()) || 'Unrated' : '';
    const rel = String(p.Relation ?? '');
    let score = Math.min(S.wcap, refs * S.wref) + (replied ? S.wcon : 0) + warmth * S.wheat
      + (dtc === null ? 0 : dtc <= 1 ? S.w1 : dtc <= 3 ? S.w3 : dtc <= 7 ? S.w7 : 0)
      + (Y('Call / chat held?') ? S.wcall : 0)
      + (['Alumni', 'Warm intro', 'Met in person', 'Inbound'].includes(rel) ? S.wwarm : 0)
      + (tier === 'Tier 1' ? S.wt1 : tier === 'Tier 2' ? S.wt2 : tier === 'Tier 3' ? S.wt3 : 0);
    return Object.assign(p, { green: replied || inTouch, inTouch, accepted: accepted || inTouch, warmth, refs, refsTyped, fs, dtc, nbg, last, stage, tone, label, next, action, status, tier, score, overdue: next !== null && next < today ? today - next : 0 });
  }

  return { todaySerial, toDate, settings, tiers, people, derive, INPUTS, DATES, yes, parseDate, colName: (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; } };
})();

if (typeof module !== 'undefined') module.exports = { NudgeCore, Tracker, JobRefs };
