// Job sites built on a known applicant-tracking system publish each posting as clean JSON at a public
// address. Reading that is exact, where reading the rendered page is guesswork, so it's tried first.
// Each reader returns { ats, job: { title, company, location, type, work, salary, posted, descHtml } } or null.
// `get(url)` fetches JSON (throws on failure); every reader is defensive about missing fields.

const clean = s => String(s ?? '').replace(/\s+/g, ' ').trim();
const titleCase = s => clean(String(s || '').replace(/[-_]+/g, ' ')).replace(/\b\w/g, c => c.toUpperCase());
const money = (n, cur) => { if (n == null || n === '' || isNaN(+n)) return ''; n = +n; const sym = { USD: '$', CAD: 'CA$', EUR: '€', GBP: '£' }[String(cur || 'USD').toUpperCase()] ?? ''; return sym + (n >= 1000 ? Math.round(n).toLocaleString('en-US') : String(n)); };
const range = (lo, hi, cur, per) => { const a = money(lo, cur), b = money(hi, cur); if (!a && !b) return ''; return (a && b && a !== b ? `${a} – ${b}` : a || b) + (per ? ` ${per}` : ''); };
const perOf = s => { s = String(s || '').toLowerCase(); return /hour/.test(s) ? '/hr' : /year|annual|annum|salary/.test(s) ? '/yr' : /month/.test(s) ? '/mo' : /week/.test(s) ? '/wk' : ''; };
const iso = v => { if (!v) return ''; const d = typeof v === 'number' ? new Date(v > 1e12 ? v : v * 1000) : new Date(v); return isNaN(d) ? '' : d.toISOString().slice(0, 10); };
const workOf = s => { s = String(s || '').toLowerCase(); return /hybrid/.test(s) ? 'hybrid' : /remote|telecommut/.test(s) ? 'remote' : /on.?site|in.?office/.test(s) ? 'onsite' : ''; };
const unescapeHtml = s => String(s || '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&');

// ---- Greenhouse: boards.greenhouse.io/<board>/jobs/<id>, job-boards.greenhouse.io/…, embed?for=<board>&token=<id>, or a company page with ?gh_jid=<id>
function greenhouseRef(u, pageBoard) {
  const h = u.hostname, p = u.pathname, q = u.searchParams;
  if (/(^|\.)greenhouse\.io$/i.test(h)) {
    const m = p.match(/^\/([\w-]+)\/jobs\/(\d+)/); if (m && m[1] !== 'embed') return { board: m[1], id: m[2] };
    if (q.get('for') && q.get('token')) return { board: q.get('for'), id: q.get('token') };
  }
  if (q.get('gh_jid') && pageBoard) return { board: pageBoard, id: q.get('gh_jid') };
  return null;
}
async function greenhouse(ref, get) {
  const j = await get(`https://boards-api.greenhouse.io/v1/boards/${encodeURIComponent(ref.board)}/jobs/${encodeURIComponent(ref.id)}?pay_transparency=true`);
  if (!j || !j.title) return null;
  const pay = [].concat(j.pay_input_ranges || [])[0];
  const meta = [].concat(j.metadata || []);
  const metaVal = re => { const x = meta.find(m => re.test(m && m.name)); return x ? clean([].concat(x.value ?? '').join(', ')) : ''; };
  return { ats: 'Greenhouse', job: {
    title: clean(j.title), company: clean(j.company_name) || titleCase(ref.board), location: clean(j.location && j.location.name),
    type: metaVal(/employment type|job type|time type/i), work: workOf(metaVal(/workplace|remote|location type/i) || (j.location && j.location.name)),
    salary: pay ? range(pay.min_cents / 100, pay.max_cents / 100, pay.currency_type, perOf(pay.title || pay.blurb) || '/yr') : '',
    posted: iso(j.first_published || j.updated_at), descHtml: unescapeHtml(j.content) } };
}

// ---- Lever: jobs.lever.co/<company>/<uuid>  (EU: jobs.eu.lever.co)
function leverRef(u) {
  const m = /^jobs\.(eu\.)?lever\.co$/i.test(u.hostname) && u.pathname.match(/^\/([\w.-]+)\/([0-9a-f-]{36})/i);
  return m ? { eu: !!/\.eu\./i.test(u.hostname), co: m[1], id: m[2] } : null;
}
async function lever(ref, get) {
  const j = await get(`https://api.${ref.eu ? 'eu.' : ''}lever.co/v0/postings/${encodeURIComponent(ref.co)}/${encodeURIComponent(ref.id)}`);
  if (!j || !j.text) return null;
  const c = j.categories || {}, s = j.salaryRange;
  const lists = [].concat(j.lists || []).map(l => `<h3>${l.text || ''}</h3><ul>${l.content || ''}</ul>`).join('');
  return { ats: 'Lever', job: {
    title: clean(j.text), company: titleCase(ref.co), location: clean([].concat(c.allLocations || c.location || []).slice(0, 3).join(' / ')),
    type: clean(c.commitment), work: workOf(j.workplaceType), salary: s ? range(s.min, s.max, s.currency, perOf(s.interval)) : '',
    posted: iso(j.createdAt), descHtml: (j.description || '') + lists + (j.additional || '') } };
}

// ---- Ashby: jobs.ashbyhq.com/<org>/<uuid>
function ashbyRef(u) {
  const m = /(^|\.)ashbyhq\.com$/i.test(u.hostname) && u.pathname.match(/^\/([^/]+)\/([0-9a-f-]{36})/i);
  return m ? { org: decodeURIComponent(m[2] && m[1]), id: m[2] } : null;
}
async function ashby(ref, get) {
  const b = await get(`https://api.ashbyhq.com/posting-api/job-board/${encodeURIComponent(ref.org)}?includeCompensation=true`);
  const j = b && [].concat(b.jobs || []).find(x => x.id === ref.id);
  if (!j) return null;
  const comp = j.compensation || {};
  return { ats: 'Ashby', job: {
    title: clean(j.title), company: titleCase(ref.org), location: clean([j.location, ...[].concat(j.secondaryLocations || []).map(x => x.location || x)].filter(Boolean).slice(0, 3).join(' / ')),
    type: clean(String(j.employmentType || '').replace(/([a-z])([A-Z])/g, '$1-$2')), work: workOf(j.workplaceType || (j.isRemote ? 'remote' : '')),
    salary: clean(comp.scrapeableCompensationSalarySummary || comp.compensationTierSummary || ''), posted: iso(j.publishedAt), descHtml: j.descriptionHtml || '' } };
}

// ---- Workday: <tenant>.wd<N>.myworkdayjobs.com/[locale/]<site>/job/<location>/<slug>  (also …/details/<slug>)
function workdayRef(u) {
  const hm = u.hostname.match(/^([\w-]+)\.(wd\d+)\.(myworkdayjobs|myworkdaysite)\.com$/i); if (!hm) return null;
  const parts = u.pathname.split('/').filter(Boolean); if (/^[a-z]{2}-[A-Z]{2}$/.test(parts[0])) parts.shift();
  if (parts[0] === 'recruiting') parts.splice(0, 2); // myworkdaysite.com/recruiting/<tenant>/<site>/…
  const k = parts.findIndex(x => x === 'job' || x === 'details'); if (k < 1) return null;
  return { host: u.hostname, tenant: hm[1], site: parts[k - 1], rest: parts.slice(k + 1).join('/') };
}
async function workday(ref, get) {
  const j = await get(`https://${ref.host}/wday/cxs/${encodeURIComponent(ref.tenant)}/${encodeURIComponent(ref.site)}/job/${ref.rest}`);
  const p = j && j.jobPostingInfo; if (!p || !p.title) return null;
  const locs = [p.location, ...[].concat(p.additionalLocations || [])].filter(Boolean);
  return { ats: 'Workday', job: {
    title: clean(p.title), company: clean(j.hiringOrganization && j.hiringOrganization.name) || titleCase(ref.tenant),
    location: clean(locs.slice(0, 3).join(' / ')), type: clean(p.timeType), work: workOf(p.remoteType || locs.join(' ')),
    salary: '', posted: iso(p.startDate), descHtml: p.jobDescription || '' } };
}

// ---- SmartRecruiters: jobs.smartrecruiters.com/<company>/<id>-<slug>
function smartRef(u) {
  const m = /^(jobs|careers)\.smartrecruiters\.com$/i.test(u.hostname) && u.pathname.match(/^\/([\w-]+)\/(\d{6,})/);
  return m ? { co: m[1], id: m[2] } : null;
}
async function smart(ref, get) {
  const j = await get(`https://api.smartrecruiters.com/v1/companies/${encodeURIComponent(ref.co)}/postings/${encodeURIComponent(ref.id)}`);
  if (!j || !j.name) return null;
  const l = j.location || {}, s = (j.jobAd && j.jobAd.sections) || {};
  const sec = (k, h) => s[k] && s[k].text ? `<h3>${h || s[k].title || ''}</h3>${s[k].text}` : '';
  return { ats: 'SmartRecruiters', job: {
    title: clean(j.name), company: clean(j.company && j.company.name) || titleCase(ref.co), location: clean([l.city, l.region, l.country && String(l.country).toUpperCase()].filter(Boolean).join(', ')),
    type: clean([j.typeOfEmployment && j.typeOfEmployment.label, j.experienceLevel && j.experienceLevel.label].filter(Boolean).join(' · ')),
    work: l.remote ? 'remote' : workOf(l.hybrid ? 'hybrid' : ''), salary: '', posted: iso(j.releasedDate),
    descHtml: sec('companyDescription', 'About the company') + sec('jobDescription', 'Job description') + sec('qualifications', 'Qualifications') + sec('additionalInformation', 'Additional information') } };
}

// Which reader fits this link (and, for company pages that embed Greenhouse, the board found on the page)?
function match(href, page) {
  let u; try { u = new URL(href); } catch (e) { return null; }
  let r;
  if ((r = greenhouseRef(u, page && page.ghBoard))) return { name: 'Greenhouse', ref: r, run: greenhouse };
  if ((r = leverRef(u))) return { name: 'Lever', ref: r, run: lever };
  if ((r = ashbyRef(u))) return { name: 'Ashby', ref: r, run: ashby };
  if ((r = workdayRef(u))) return { name: 'Workday', ref: r, run: workday };
  if ((r = smartRef(u))) return { name: 'SmartRecruiters', ref: r, run: smart };
  return null;
}
async function read(href, get, page) {
  const m = match(href, page); if (!m) return null;
  try { const out = await m.run(m.ref, get); return out && out.job && out.job.title ? out : null; } catch (e) { return null; }
}
// Links that render the posting cleanly if asked: iCIMS shows only a frame unless told it's inside one.
function rewrite(href) {
  let u; try { u = new URL(href); } catch (e) { return href; }
  if (/\.icims\.com$/i.test(u.hostname) && /\/jobs\/\d+/.test(u.pathname) && !u.searchParams.has('in_iframe')) { u.searchParams.set('in_iframe', '1'); return u.href; }
  return href;
}

// Some career sites (Tesla's, for one) turn away anything that isn't a person's own browser. Arachne doesn't try to get
// around that; it only needs to recognise the refusal, so an "Access Denied" page is never read as if it were a job.
// `status` is the page's HTTP status, `r` what was read from it: { title, text, ld, hint }.
const REFUSAL = /access (?:is |has been )?denied|request (?:was |has been )?blocked|you have been blocked|don.?t have permission to access|verify (?:that )?you are (?:a )?human|are you a robot|unusual traffic|just a moment|attention required|pardon our interruption|enable javascript and cookies/i;
function refused(status, r) {
  if (r.hint || (r.ld || []).some(x => /JobPosting/.test(x))) return false;
  const text = clean(r.text);
  if (text.length >= 1500) return false; // a real page that happens to use one of these phrases, or an odd status
  return [401, 403, 429, 503].includes(status) || REFUSAL.test(clean(r.title) + ' ' + text);
}
// The same refusal made by dropping the connection instead of sending a page.
const droppedBySite = msg => /ERR_(HTTP2_PROTOCOL_ERROR|QUIC_PROTOCOL_ERROR|CONNECTION_RESET|CONNECTION_CLOSED|EMPTY_RESPONSE)/.test(String(msg || ''));

module.exports = { read, match, rewrite, refused, droppedBySite, _t: { greenhouseRef, leverRef, ashbyRef, workdayRef, smartRef, range } };
