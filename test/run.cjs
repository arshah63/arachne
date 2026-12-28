// npm test: quick checks that need no network, no Excel and no Electron window.
//  1. every script parses (a typo in index.html or main.js would otherwise only show when the app opens)
//  2. reading the tracker: header aliases, dates, referrals, Accepted, In touch, stages and reminders
//  2b. writing the tracker: dates keep a date format, formulas survive, the repair changes no values
//  3. reading a posting's text (the Edwards page that used to come out wrong)
//  4. reading job systems' data (Greenhouse, Lever, Workday, Ashby, SmartRecruiters) from saved samples
const fs = require('fs'), path = require('path'), vm = require('vm');
const R = p => fs.readFileSync(path.join(__dirname, '..', p), 'utf8');
let pass = 0, fail = 0;
const ok = (name, cond, got) => { if (cond) pass++; else { fail++; console.log('  ✗ ' + name + (got !== undefined ? '  (got ' + JSON.stringify(got) + ')' : '')); } };
const eq = (name, got, want) => ok(name, JSON.stringify(got) === JSON.stringify(want), got);
const section = s => console.log('• ' + s);

(async () => {
  section('scripts parse');
  for (const f of ['main.js', 'preload.js', 'after-pack.js', 'ats.js', 'stages.js', 'nudge/core.js', 'nudge/nudge.js']) {
    try { new vm.Script(R(f), { filename: f }); ok(f, true); } catch (e) { ok(f + ': ' + e.message, false); }
  }
  const html = R('index.html'), inline = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
  inline.forEach((src, i) => { try { new vm.Script(src, { filename: 'index.html#' + i }); ok('index.html script ' + i, true); } catch (e) { ok('index.html script ' + i + ': ' + e.message, false); } });

  // Electron doesn't support window.prompt(), so a button that uses it does nothing in the app.
  const colFns = html.match(/^(?:function|const) (?:colDlg|saveCol|addCol)\b.*$/gm) || [];
  ok('adding and renaming columns use the app\'s own dialog', colFns.length === 3 && !/^(?:function|const) \w*Col\b.*prompt\(/m.test(html), colFns.length);

  // Scroll snapping pulled the board back to where it was after a short sideways scroll.
  ok('the board stays where you scroll it', !html.includes('scroll-snap'));

  const sal = html.match(/const sal=(j=>.*?\|\|0);/);
  ok('sorting by salary copes with a job that has none', !!sal && vm.runInNewContext(`[${sal[1]}].map(f => f({ salary: '' }) === 0 && f({ salary: '$90,000' }) === 90000)[0]`));

  section('language files left out of the Mac app');
  {
    const os = require('os'), hook = require('../after-pack.js'), out = fs.mkdtempSync(path.join(os.tmpdir(), 'arachne-pack-'));
    const res = path.join(out, 'Arachne.app/Contents/Frameworks/Electron Framework.framework/Versions/A/Resources');
    const put = (...ls) => ls.forEach(l => { fs.mkdirSync(path.join(res, l + '.lproj'), { recursive: true }); fs.writeFileSync(path.join(res, l + '.lproj', 'locale.pak'), 'x'); });
    const run = electronPlatformName => hook({ electronPlatformName, appOutDir: out, packager: { appInfo: { productFilename: 'Arachne' } } });
    put('de', 'fr'); fs.writeFileSync(path.join(res, 'resources.pak'), 'x');
    await run('darwin'); eq('nothing is removed when English is missing', fs.readdirSync(res).sort(), ['de.lproj', 'fr.lproj', 'resources.pak']);
    put('en'); await run('win32'); eq('Windows builds are left alone', fs.readdirSync(res).length, 4);
    await run('darwin'); eq('only English is kept', fs.readdirSync(res).sort(), ['en.lproj', 'resources.pak']);
    fs.rmSync(out, { recursive: true });
  }

  section('tracker reading');
  const { Tracker: T } = require('../nudge/core.js');
  const today = T.todaySerial(), S = T.settings(null), TT = T.tiers(null);
  const row = (o) => new Map(Object.entries(o));
  const head = ['Name', 'Role', 'Company', 'Response', 'Referral', 'Date Request Sent', 'Date First Reply', 'Relation', 'Warmth Score', 'Accepted Req Not Replied', 'In Touch'];
  const cols = head.map((_, i) => String.fromCharCode(65 + i));
  const grid = new Map([[1, row(Object.fromEntries(cols.map((c, i) => [c, head[i]])))]]);
  const add = (r, vals) => grid.set(r, row(Object.fromEntries(Object.entries(vals).map(([h, v]) => [cols[head.indexOf(h)], v]))));
  add(2, { Name: 'Philip Chen', Company: 'Micron', Response: 'Yes', Referral: 13, 'Date Request Sent': today - 40, 'Date First Reply': today - 36, Relation: 'Alumni', 'Warmth Score': 5 });
  add(3, { Name: 'Moha Feroz Hossen', Company: 'Intel', Response: 'Yes', Referral: 'Yes (2)', 'Date Request Sent': '5th July 2026', Relation: 'Cold' });
  add(4, { Name: 'Waiting Person', Company: 'Apple', 'Date Request Sent': today - 10, Relation: 'Alumni' });
  add(5, { Name: 'Accepted Person', Company: 'Apple', 'Date Request Sent': today - 10, 'Accepted Req Not Replied': 'Yes' });
  add(6, { Name: 'Close Friend', Company: 'TSMC', Response: 'Yes', 'Date First Reply': today - 60, 'In Touch': 'Yes' });
  const d = T.people(grid, S, TT, today), by = n => d.list.find(p => p.Name === n);
  eq('aliases found', ['Date sent', 'Connected?', 'Connected date', 'Referrals', 'Warmth', 'Accepted?', 'In touch?'].map(h => !!d.col[h]), [true, true, true, true, true, true, true]);
  eq('referral count as number', by('Philip Chen').refs, 13);
  eq('referral count in text', by('Moha Feroz Hossen').refs, 2);
  eq('text date read', typeof by('Moha Feroz Hossen')['Date sent'], 'number');
  eq('days to reply', by('Philip Chen').dtc, 4);
  eq('warmth', by('Philip Chen').warmth, 5);
  eq('stages', ['Philip Chen', 'Waiting Person', 'Accepted Person', 'Close Friend'].map(n => by(n).stage), ['Referrer', 'Waiting', 'Accepted', 'In touch']);
  eq('not accepted: no reminder', by('Waiting Person').next, null);
  eq('accepted: nudged 5 days after request', by('Accepted Person').next, today - 10 + S.fu1);
  eq('in touch: never nudged', by('Close Friend').next, null);
  eq('first empty row', d.firstEmpty, 7);

  section('tracker writing');
  const { DOMParser, XMLSerializer } = require('@xmldom/xmldom'), JSZip = require('../nudge/jszip.min.js');
  const X = require('../nudge/core.js').NudgeCore({ JSZip, DOMParser, XMLSerializer });
  const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  // Styles: 0 General, 1 General left-aligned, 2 custom date, 3 a number format whose text contains a quoted "d"
  const workbook = async (rows, view = '') => {
    const z = new JSZip();
    z.file('xl/workbook.xml', `<workbook ${ns}><sheets><sheet name="People" sheetId="1" r:id="r1"/></sheets><pivotCaches/><extLst/></workbook>`);
    z.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="x/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
    z.file('xl/styles.xml', `<styleSheet ${ns}><numFmts count="2"><numFmt numFmtId="170" formatCode="d\\-mmm\\-yyyy"/><numFmt numFmtId="171" formatCode="0&quot; d&quot;"/></numFmts><cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="0"><alignment horizontal="left"/></xf><xf numFmtId="170"/><xf numFmtId="171"/></cellXfs></styleSheet>`);
    z.file('xl/worksheets/sheet1.xml', `<worksheet ${ns}><sheetViews><sheetView ${view} workbookViewId="0"/></sheetViews><sheetData>${rows}</sheetData></worksheet>`);
    return X.open(await z.generateAsync({ type: 'uint8array' }));
  };
  const xml = async b => { const o = await X.open(await X.save(b)); return { sheet: await o.zip.file('xl/worksheets/sheet1.xml').async('string'), styles: await o.zip.file('xl/styles.xml').async('string'), wb: await o.zip.file('xl/workbook.xml').async('string') }; };
  const cellOf = (s, ref) => (new RegExp(`<c r="${ref}"[^>]*?(?:/>|>.*?</c>)`).exec(s) || [''])[0];
  const rowsXml = '<row r="1"/><row r="2"><c r="A2" s="2"><v>46200</v></c><c r="B2" s="2"><v>46204.5</v></c><c r="C2"><f t="shared" ref="C2:C4" si="0">IF(B2="A2","",B2-$A2)</f><v>4.5</v></c></row>'
    + '<row r="3"><c r="A3" s="2"><v>46201</v></c><c r="B3" s="1"/><c r="C3"><f t="shared" si="0"/></c></row><row r="4"><c r="A4" s="3"><v>46202</v></c><c r="B4"><v>46210</v></c></row>';
  const fmtOf = (o, ref) => { const xf = [...o.styles.split('<cellXfs')[1].matchAll(/<xf [^>]*?(?:\/>|>.*?<\/xf>)/g)][+/ s="(\d+)"/.exec(cellOf(o.sheet, ref))[1]][0]; return /numFmtId="(\d+)"/.exec(xf)[1] + (/left/.test(xf) ? ' left' : ''); };
  let b = await workbook(rowsXml); await X.setValue(b, 'People', 'B3', 46380, { date: true }); await X.setValue(b, 'People', 'B9', 46381, { date: true });
  let o = await xml(b);
  eq('a date takes the column format and keeps the cell look', [fmtOf(o, 'B3'), fmtOf(o, 'B9')], ['170 left', '170']);
  ok('calcPr goes where Excel accepts it', /<calcPr[^>]*><pivotCaches/.test(o.wb), o.wb);
  b = await workbook(rowsXml); await X.setValue(b, 'People', 'C2', 7); o = await xml(b);
  eq('overwriting a shared formula leaves the others theirs', cellOf(o.sheet, 'C3').replace(/&quot;/g, '"').replace(/ xmlns="[^"]*"/g, ''), '<c r="C3"><f>IF(B3="A2","",B3-$A3)</f></c>');
  const cols2 = { dateCols: ['A', 'B'], speed: 'C', sent: 'A', reply: 'B', rows: [2, 3, 4] };
  b = await workbook(rowsXml, 'showFormulas="1"'); const found = await X.problems(b, 'People', cols2), was = await X.grid(b, 'People');
  eq('problems found', found.map(e => e.kind + ' ' + e.ref), ['format A4', 'format B4', 'fill C4', 'view A1']);
  const undoRaw = await X.rawCell(b, 'People', 'B4');
  for (const e of found) await X.apply(b, e);
  o = await xml(b); const now = await X.grid(b, 'People');
  eq('repair changes no values', [...now].map(([r, m]) => [r, ...m]), [...was].map(([r, m]) => [r, ...m]));
  eq('repair leaves nothing to repair', (await X.problems(b, 'People', cols2)).length, 0);
  ok('formula filled for its own row', /B4-\$A4/.test(cellOf(o.sheet, 'C4')), cellOf(o.sheet, 'C4'));
  await X.setRaw(b, 'People', 'B4', undoRaw); ok('repair can be undone', !/ s=/.test(cellOf((await xml(b)).sheet, 'B4')));
  eq('formulas move like Excel moves them', X.shift(`SUM(A1,$B$2,C$3,'My A1 tab'!D4,"E5",LOG10(F6))`, 1, 1), `SUM(B2,$B$2,D$3,'My A1 tab'!E5,"E5",LOG10(G7))`);

  section('scheduled nudges');
  const plan = (v, d) => { const p = T.derive({ row: 2, Name: 'X', ...v, plan: d === null ? null : { d: today + d, why: 'Ask about Monday', msg: '' } }, S, TT, today); return [p.status, p.next === null ? null : p.next - today, p.action]; };
  const late = { 'Connected?': 'Y', 'Connected date': today - 90 };
  eq('replaces the usual rhythm', [plan(late, null)[0], plan(late, 4)], ['Late', ['This week', 4, 'Ask about Monday']]);
  eq('due on the day, late after it', [plan(late, 0)[0], plan(late, -1)[0], plan(late, 30)[0]], ['Today', 'Late', 'Later']);
  eq('works for people who are never nudged', [plan({}, 0)[0], plan({ 'In touch?': 'Yes' }, 0)[0]], ['Today', 'Today']);
  eq('without one, they stay quiet', [plan({}, null)[1], plan({ 'In touch?': 'Yes' }, null)[1]], [null, null]);

  section('referrals per job');
  const { JobRefs: JR } = require('../nudge/core.js');
  const jobs = [
    { id: 'a', title: 'Process Engineer', company: 'Intel Corporation', jobId: 'JR-100', location: 'Hillsboro, OR' },
    { id: 'b', title: 'Yield Engineer', company: 'Intel', location: 'Phoenix, AZ' },
    { id: 'c', title: 'Test Engineer', company: 'Apple', location: 'Austin, TX', added: '2026-12-01T00:00:00Z' },
    { id: 'd', title: 'Test Engineer', company: 'Apple', location: 'Cupertino, CA', added: '2026-12-01T00:00:00Z' },
    { id: 'e', title: 'Etch; Senior', company: 'TSMC' }];
  const hit = (e, co, ids) => { const r = JR.find(e, co, jobs, ids); return r && r.j.id; };
  eq('every job reads back as itself', jobs.map(j => hit(JR.text(j, jobs), '')), ['a', 'b', 'c', 'd', 'e']);
  eq('several jobs in one cell', JR.split('A @ X; B @ Y\nA @ X;'), ['A @ X', 'B @ Y']);
  eq('a bare Yes is not a job', JR.split('Yes'), []);
  eq('typed by hand', [hit('process engineer', 'Intel'), hit('Yield', 'Intel'), hit('Yield Engineer at Intel', 'TSMC'), hit('JR-100', ''), hit('TSMC', '')], ['a', 'b', 'b', 'a', 'e']);
  eq('unclear entries are not guessed', [hit('Engineer', 'Intel'), hit('Test Engineer', 'Apple'), hit('Yield Engineer @ Nvidia', 'Intel'), hit('Yield Engineer', '')], [null, null, null, null]);
  eq('a renamed job keeps its referral', hit('Old title @ Intel', '', { 'old title @ intel': 'b' }), 'b');
  ok('a new job never takes over a renamed one', JR.text(jobs[4], jobs, { 'etch, senior @ tsmc': 'b' }) !== 'Etch, Senior @ TSMC');
  const refd = v => T.derive({ row: 2, Name: 'X', ...v }, S, TT, today);
  eq('naming a job counts as a referral', [refd({ 'Referred for': 'A @ X' }).refs, refd({ 'Referred for': 'A @ X', Referrals: 20 }).refs, refd({ 'Referred for': 'A @ X' }).stage], [1, 20, 'Referrer']);
  // Every mix of statuses: a referral always shows gold; without one the stage shows as itself. Reminders follow the stage.
  const mixes = [{}]; for (const [h, vals] of Object.entries({ Referrals: [null, 0, 1, 'Yes', 'Yes (2)'], 'Referred for': [null, 'A @ X'], 'Connected?': [null, 'Yes'], 'Accepted?': [null, 'Yes'], 'In touch?': [null, 'Yes'], 'Pause follow-ups?': [null, 'Y'], 'Nudge 3 sent?': [null, 'Y'] }))
    mixes.push(...mixes.splice(0).flatMap(m => vals.map(v => ({ ...m, [h]: v, ...(h === 'Nudge 3 sent?' ? { 'Nudge 1 sent?': v, 'Nudge 2 sent?': v } : {}) }))));
  const wrong = mixes.filter(m => { const p = refd(m), gold = !!m.Referrals || !!m['Referred for'];
    return p.tone !== (gold ? 'Referrer' : p.stage) || !p.label.startsWith(p.tone) || ((m['In touch?'] || m['Pause follow-ups?']) && p.next !== null); });
  eq(`gold for a referral in all ${mixes.length} status mixes`, [mixes.length, wrong], [320, []]);
  eq('the other status still shows', [refd({ Referrals: 1, 'In touch?': 'Yes' }), refd({ Referrals: 1, 'Pause follow-ups?': 'Y' }), refd({ Referrals: 1 }), refd({ 'In touch?': 'Yes' })].map(p => p.label), ['Referrer · in touch', 'Referrer · paused', 'Referrer', 'In touch']);
  ok('no screen colours a person by stage alone', !/STAGE_COL\[[^\]]*\.stage\]|nx-\$\{esc\([^}]*\.stage/.test(R('nudge/nudge.js')));
  const g2 = h => T.people(new Map([[1, row({ A: 'Name', B: 'Referral', C: h })], [2, row({ A: 'X', B: 3, C: 'A @ X' })]]), S, TT, today).col;
  eq('column names', ['Referred for', 'Referral For', 'Jobs Referred', 'Referred for (job)'].map(h => [g2(h)['Referred for'], g2(h).Referrals].join('')), ['CB', 'CB', 'CB', 'CB']);

  section('stages a job reached');
  const St = require('../stages.js'), NOW = Date.parse('2026-12-28T12:00:00Z'), ago = d => new Date(NOW - d * 864e5).toISOString();
  const SC = ['Saved', 'Applied', 'Screening', 'Interviewing', 'Offer', 'Closed'].map((name, i) => ({ id: 'c' + i, name }));
  const mk = (col, added, moves, o) => ({ id: col + added, col, added: ago(added), applied: '', log: moves.map(m => ({ at: ago(m[0]), ...(typeof m[1] === 'string' ? { t: m[1] } : m[1]) })).reverse(), ...o });
  const closedAfterInterview = mk('c5', 40, [[30, 'Moved Saved → Applied'], [20, 'Moved Applied → Interviewing'], [5, 'Moved Interviewing → Closed']]);
  const clickedThrough = mk('c5', 40, [[30, 'Moved Saved → Applied'], [5, 'Moved Applied → Screening'], [4.9999, 'Moved Screening → Interviewing'], [4.9998, 'Moved Interviewing → Offer'], [4.9997, 'Moved Offer → Closed']]);
  const got = (j, cols = SC) => { const r = St.reached(j, cols, NOW); return [r.applied, r.rank, r.replyDays]; };
  eq('interview then closed still counts', got(closedAfterInterview), [true, 3, 10]);
  eq('clicking through Offer is not an offer', got(clickedThrough), [true, 1, null]);
  eq('saved only', got(mk('c0', 9, [])), [false, 0, null]);
  eq('saved then closed: never applied', got(mk('c5', 9, [[3, 'Moved Saved → Closed']])), [false, 0, null]);
  eq('added straight to Interviewing: no reply time', got(mk('c3', 9, [])), [true, 3, null]);
  const renamed = SC.map(c => c.id === 'c3' ? { ...c, name: 'Talking', kind: 'interview' } : c);
  eq('renamed column keeps its history', got(mk('c5', 9, [[8, { t: 'x', from: 'c1', to: 'c3' }], [2, { t: 'x', from: 'c3', to: 'c5' }]]), renamed).slice(0, 2), [true, 3]);
  eq('deleted column keeps its history', got(mk('c5', 9, [[8, { t: 'x', from: 'c1', to: 'zz', toKind: 'interview' }], [2, { t: 'x', from: 'zz', fromKind: 'interview', to: 'c5' }]])).slice(0, 2), [true, 3]);
  eq('group rates', (({ applied, reply, interview, offer }) => [applied, reply, interview, offer])(St.rates([closedAfterInterview, clickedThrough, mk('c0', 9, [])], SC, NOW)), [2, 1, 1, 0]);
  const tm = St.times([closedAfterInterview, mk('c1', 12, []), mk('c1', 3, [])], SC, NOW), ap = tm.find(t => t.col.name === 'Applied');
  eq('time in stage', [Math.round(ap.typical), ap.moved, ap.here.map(h => Math.round(h.days))], [10, 1, [12, 3]]);
  eq('names understood', ['To apply', 'Phone screen', 'Final round', 'Offer declined', 'Rejected', 'Referral asked'].map(St.guess), ['saved', 'reply', 'interview', 'offer', 'closed', 'applied']);

  section('finding a resume');
  const rs = vm.createContext({ S: { resumes: [{ id: 'a', name: 'Process Engineer – Semiconductor', fileName: 'v7.pdf' }, { id: 'b', name: 'Quality Engineer', notes: 'medical devices' }, { id: 'c', name: '', fileName: 'Data Analyst.pdf' }] } });
  vm.runInContext(html.match(/resLabel=r=>.*?(?=,canStore)/)[0].replace(/^/, 'const ') + ';' + html.match(/^const resFind=.*$/m)[0] + ';this.find=v=>resFind(v).map(r=>r.id).join("")', rs);
  eq('by part of the name, file name or notes, in any order', ['', 'semi PROC', 'v7', 'medical', 'analyst', 'zzz'].map(rs.find), ['abc', 'a', 'a', 'b', 'c', '']);

  section('reading a posting');
  const start = html.indexOf('/* ===== job description parser (offline) ===== */'), end = html.indexOf('async function scanAI');
  const ctx = vm.createContext({ console, URL, Date, Math, JSON, RegExp, String, Number, Array, Object, Set, Map, isNaN, parseFloat, parseInt });
  vm.runInContext(html.slice(start, end) + ';this.scan=scan;', ctx);
  const t = R('test/fixtures/edwards-quality-engineer.txt'), url = 'https://www.edwards.com/job/52733/quality-engineer-ii-receiving-inspection';
  for (const title of ['Quality Engineer II, Receiving Inspection | Edwards Lifesciences', 'Job Details | Edwards', '']) {
    const o = ctx.scan(t, title, url), w = `(page title "${title}")`;
    eq('title ' + w, o.title, 'Quality Engineer II, Receiving Inspection');
    eq('company ' + w, o.company, 'Edwards Lifesciences');
    eq('location ' + w, o.location, 'Salt Lake City, Utah, USA');
    eq('type ' + w, o.type, 'Full-time');
    eq('experience ' + w, o.exp, '2+ yrs');
    eq('job id ' + w, o.jobId, 'Req-52733');
    eq('category ' + w, o.dept, 'Engineering');
    ok('posted date ' + w, /^\d{4}-\d{2}-\d{2}$/.test(o.posted), o.posted);
    eq('no false benefits ' + w, o.benefits, '');
    ok('preferred list ' + w, o.prefs.split('\n').length === 13, o.prefs.split('\n').length);
  }

  // Made-up posting in the layout Tesla uses, as it arrives when copied from the browser
  const tp = ctx.scan("Process Engineer, Cell Manufacturing\nJob Category\nManufacturing\nLocation\nAustin, Texas\nReq. ID\n293692\nJob Type\nFull-time\nApply\nWhat to Expect\nTesla is looking for a Process Engineer to own coating processes and improve yield across our battery lines.\nWhat You’ll Do\nOwn process parameters for coating equipment\nWhat You’ll Bring\nBachelor's degree in Engineering\n2+ years of experience in manufacturing", '', 'https://www.tesla.com/careers/search/job/293692?source=LinkedIn');
  eq('pasted Tesla-style posting', [tp.title, tp.company, tp.location, tp.type, tp.jobId, tp.exp], ['Process Engineer, Cell Manufacturing', 'Tesla', 'Austin, Texas', 'Full-time', '293692', '2+ yrs']);
  eq('“What you’ll bring” is the requirements list', tp.reqs.split('\n').length, 2);

  section('job systems');
  const ats = require('../ats.js'), fx = JSON.parse(R('test/fixtures/ats.json'));
  const get = async u => { if (!fx[u]) throw new Error('404 ' + u); return fx[u]; };
  const want = {
    'https://boards.greenhouse.io/acme/jobs/123': ['Process Engineer', 'Acme', 'Austin, TX', '$90,000 – $120,000 /yr'],
    'https://jobs.lever.co/acme/0f3c3c1e-1111-2222-3333-444455556666/apply': ['Yield Engineer', 'Acme', 'Boise, ID', '$100,000 – $130,000 /yr'],
    'https://micron.wd1.myworkdayjobs.com/en-US/External/job/Boise-ID/Process-Engineer_JR123': ['Process Engineer', 'Micron Technology', 'Boise, ID', ''],
    'https://jobs.ashbyhq.com/acme/0f3c3c1e-1111-2222-3333-444455556666': ['ML Eng', 'Acme', 'Remote', '$150K – $200K'],
    'https://jobs.smartrecruiters.com/Bosch/743999999999-test-eng': ['Test Eng', 'Bosch', 'Plymouth, MI, US', ''],
  };
  for (const [u, w] of Object.entries(want)) { const r = await ats.read(u, get); eq(new URL(u).hostname, r && [r.job.title, r.job.company, r.job.location, r.job.salary], w); }
  eq('company page with ?gh_jid', !!(await ats.read('https://careers.acme.com/jobs?gh_jid=123', get, { ghBoard: 'acme' })), true);
  eq('other sites fall through', await ats.read(url, get), null);
  eq('iCIMS opened without frame', ats.rewrite('https://careers-acme.icims.com/jobs/1234/eng/job'), 'https://careers-acme.icims.com/jobs/1234/eng/job?in_iframe=1');

  section('sites that turn Arachne away');
  const denied = { title: 'Access Denied', text: "Access Denied\nYou don't have permission to access this page on this server.\nReference #18.0", ld: [], hint: null };
  eq('access denied, 403', ats.refused(403, denied), true);
  eq('access denied, sent as 200', ats.refused(200, denied), true);
  eq('real posting', ats.refused(200, { title: 'Quality Engineer', text: t, ld: [] }), false);
  eq('real posting with an odd status', ats.refused(403, { title: 'Quality Engineer', text: t, ld: [] }), false);
  eq('short page with job data', ats.refused(403, { title: '', text: '', ld: ['{"@type":"JobPosting"}'] }), false);
  eq('short ordinary page', ats.refused(200, { title: 'Careers', text: 'Loading', ld: [] }), false);
  eq('dropped connection', ats.droppedBySite("ERR_HTTP2_PROTOCOL_ERROR (-337) loading 'https://x'"), true);
  eq('no internet is not a refusal', ats.droppedBySite("ERR_INTERNET_DISCONNECTED (-106) loading 'https://x'"), false);

  console.log(`\n${fail ? '✗' : '✓'} ${pass} passed${fail ? `, ${fail} failed` : ''}`);
  process.exit(fail ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
