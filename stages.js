// What each board column means, and how far and how fast each job got.
// Works from the job's own activity log, so jobs from before this file existed count too. No page access here: npm test runs it as is.
(function (root) {
  const DAY = 864e5;
  // Stays shorter than this are ignored: clicking › from Applied to Closed passes through Offer without an offer being made.
  const BRIEF = 2 * 60e3;
  const KINDS = [['saved', 'Saved, not applied yet'], ['applied', 'Applied'], ['reply', 'Got a reply'], ['interview', 'Interviewing'], ['offer', 'Offer'], ['closed', 'Closed']];
  const RANK = { saved: 0, applied: 1, reply: 2, interview: 3, offer: 4, closed: 0 };

  const guess = name => {
    const n = String(name || '');
    if (/offer/i.test(n)) return 'offer';
    if (/clos|reject|declin|withdr|ghost|archiv|no (reply|response)|not interested/i.test(n)) return 'closed';
    if (/interview|on-?site|final round/i.test(n)) return 'interview';
    if (/phone|screen|recruiter|repl(y|ied)|respon/i.test(n)) return 'reply';
    if (/wish|saved|to apply/i.test(n)) return 'saved';
    return 'applied';
  };
  const kindOf = c => (c && c.kind in RANK ? c.kind : guess(c && c.name));

  // Every column a job has been in, oldest first: [{ id, kind, from, to }]; `to` is null for the column it's in now.
  function path(j, cols, now = Date.now()) {
    const byId = id => cols.find(c => c.id === id), at = v => new Date(v).getTime();
    const spot = (id, kind, name) => {
      const c = id ? byId(id) : cols.find(x => x.name === name);
      return c ? { id: c.id, kind: kindOf(c) } : { id: id || null, kind: kind || guess(name) };
    };
    const moves = [];
    for (const e of [...(j.log || [])].reverse()) {
      if (e.to) moves.push({ at: at(e.at), a: spot(e.from, e.fromKind), b: spot(e.to, e.toKind) });
      else { const m = /^Moved (.+) → (.+)$/.exec(e.t || ''); if (m) moves.push({ at: at(e.at), a: spot(null, null, m[1]), b: spot(null, null, m[2]) }); }
    }
    const start = at(j.added) || (moves[0] ? moves[0].at : now), segs = [];
    let seg = { ...(moves[0] ? moves[0].a : spot(j.col)), from: start, to: null };
    for (const m of moves) { seg.to = m.at; segs.push(seg); seg = { ...m.b, from: m.at, to: null }; }
    // Older versions moved jobs out of a deleted column without noting it in the log.
    if (seg.id !== j.col && byId(j.col)) seg = { ...seg, ...spot(j.col) };
    segs.push(seg);
    return segs;
  }

  // How far a job ever got: { applied, rank, replyDays }
  function reached(j, cols, now = Date.now()) {
    const all = path(j, cols, now), last = all[all.length - 1], segs = all.filter(s => !s.to || s.to - s.from >= BRIEF);
    const rank = Math.max(...segs.map(s => RANK[s.kind]));
    const straightToClosed = last.kind === 'closed' && all[0].kind === 'saved';
    const applied = rank >= 1 || (last.kind !== 'saved' && !!j.applied) || (last.kind === 'closed' && !straightToClosed);
    let replyDays = null;
    const reply = segs.find(s => RANK[s.kind] >= 2), ap = segs.find(s => s.kind === 'applied');
    if (reply && reply !== all[0]) { // a job added straight into a later stage has no known reply date
      const from = j.applied ? new Date(j.applied + 'T00:00').getTime() : ap ? ap.from : NaN;
      if (!isNaN(from)) replyDays = Math.max(0, Math.floor((reply.from - from) / DAY));
    }
    return { applied, rank: applied ? rank : 0, replyDays };
  }

  const median = a => { if (!a.length) return null; const s = [...a].sort((x, y) => x - y), m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; };

  // Counts for a group of jobs, by the furthest stage each one ever reached.
  function rates(jobs, cols, now) {
    const r = jobs.map(j => reached(j, cols, now)).filter(x => x.applied), n = k => r.filter(x => x.rank >= k).length;
    const days = r.map(x => x.replyDays).filter(x => x !== null);
    return { applied: r.length, reply: n(2), interview: n(3), offer: n(4), replyDays: median(days), timed: days.length };
  }

  // Days spent per column: how long jobs stayed before moving on, and who is waiting there now (longest first).
  function times(jobs, cols, now = Date.now()) {
    const out = new Map(cols.map(c => [c.id, { col: c, left: [], here: [] }]));
    for (const j of jobs) for (const s of path(j, cols, now)) {
      const o = out.get(s.id); if (!o) continue;
      if (!s.to) o.here.push({ j, days: Math.max(0, (now - s.from) / DAY) });
      else if (s.to - s.from >= BRIEF) o.left.push((s.to - s.from) / DAY);
    }
    return [...out.values()].filter(o => kindOf(o.col) !== 'closed')
      .map(o => ({ col: o.col, typical: median(o.left), moved: o.left.length, here: o.here.sort((a, b) => b.days - a.days) }));
  }

  const Stages = { KINDS, guess, kindOf, path, reached, rates, times, median };
  if (typeof module !== 'undefined' && module.exports) module.exports = Stages; else root.Stages = Stages;
})(typeof window !== 'undefined' ? window : globalThis);
