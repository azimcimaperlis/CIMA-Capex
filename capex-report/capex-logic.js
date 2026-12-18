/* CAPEX Progress — shared logic (browser + Node).
 * parse()   : Excel workbooks (SheetJS) -> rows
 * analyze() : rows + settings -> stage summary
 * layout()  : summary -> slide primitives (inches, 13.333 x 7.5)
 * toPptx()  : primitives -> PptxGenJS slide
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.CapexLogic = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // ---------- helpers ----------
  const norm = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase();
  const num = v => {
    if (v == null || v === '') return 0;
    if (typeof v === 'number') return v;
    const n = parseFloat(String(v).replace(/[^0-9.\-]/g, ''));
    return isNaN(n) ? 0 : n;
  };
  const truthy = v => v === true || /^(true|yes|y|1|✓|✔)$/i.test(String(v == null ? '' : v).trim());
  const cleanVote = v => {
    const m = String(v == null ? '' : v).trim().toUpperCase().match(/^[A-Z]{0,2}\d{2,5}|^SD$/);
    return m ? m[0] : '';
  };
  const STOP = new Set('the and for with from into to of at on in by a an new nsci perlis plant pp purchase supply installation install commissioning replace replacement unit units existing project line'.split(' '));
  const tokens = s => new Set(norm(s).replace(/[^a-z0-9 ]/g, ' ').split(' ').filter(w => w.length >= 3 && !STOP.has(w)));
  const overlap = (a, b) => {
    let n = 0; a.forEach(t => { if (b.has(t)) n++; });
    return { n, score: n / Math.max(1, Math.min(a.size, b.size)) };
  };

  function fmtRM(v) {
    if (v > 0 && v < 100000) return 'RM' + Math.round(v / 1000) + 'k';
    return 'RM' + (v / 1e6).toFixed(2) + 'm';
  }

  // Find header row: the first row that contains every required label.
  function findHeader(rows, required) {
    for (let i = 0; i < Math.min(rows.length, 40); i++) {
      const cells = (rows[i] || []).map(norm);
      if (required.every(req => cells.some(c => c === req || c.startsWith(req)))) return i;
    }
    return -1;
  }
  function colIndex(header, test) {
    const h = header.map(norm);
    for (let i = 0; i < h.length; i++) if (test(h[i])) return i;
    return -1;
  }

  // ---------- parse ----------
  // wb: SheetJS workbook. Returns {kind:'control'|'tracker', rows}
  function sheetRows(XLSX, ws) {
    return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
  }

  function detectKind(wb) {
    const names = wb.SheetNames.map(norm);
    if (names.some(n => n === 'master 2026' || /^master 20\d\d$/.test(n))) return 'schedule';
    if (names.includes('summary') && names.some(n => n.startsWith('capex detail'))) return 'schedule'; // Bahau: Capex Status Report
    if (names.some(n => n.includes('master capex list'))) return 'control';
    if (names.some(n => n.includes('capex project'))) return 'tracker';
    return null;
  }

  // Financial year of a Control List workbook, from its "AOP 20xx CAPEX…" sheet name (or the file name).
  function fyOf(names, fileName) {
    for (const n of names) { const m = norm(n).match(/^aop (20\d\d) capex/); if (m) return +m[1]; }
    const m = String(fileName || '').match(/fy[ _-]?(20\d\d)/i);
    return m ? +m[1] : null;
  }
  // Entity sheet of a Control List, e.g. "NSCI PS", "NSCI PS - CAPEX LIST", "NSCI PS- CAPEX LIST".
  function isEntitySheet(name, entity) {
    const e = norm(entity).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return new RegExp(`^${e}\\s*(-\\s*capex list)?$`).test(norm(name));
  }
  // Entity CAPEX list of one FY. Vote no. comes from a "Vote No" column, an unlabeled column of vote codes,
  // or (FY2026 sheet has none) from MASTER CAPEX LIST by title + amount.
  function parseEntityList(XLSX, wb, entity, master) {
    const name = wb.SheetNames.find(n => isEntitySheet(n, entity));
    if (!name || !wb.Sheets[name]) return [];
    const rows = sheetRows(XLSX, wb.Sheets[name]);
    const hi = findHeader(rows, ['mp status', 'entity']);
    if (hi < 0) return [];
    const h = rows[hi];
    const C = {
      st: colIndex(h, x => x === 'mp status'), ent: colIndex(h, x => x === 'entity'), bud: colIndex(h, x => x.startsWith('budgeted')),
      aop: colIndex(h, x => x.includes('as per aop')), mp: colIndex(h, x => x.includes('as per mp')), appr: colIndex(h, x => x.includes('as per approved')),
      title: colIndex(h, x => x === 'capex title'), dept: colIndex(h, x => x === 'department'), sp: colIndex(h, x => x.startsWith('special project?')),
      vote: colIndex(h, x => x.startsWith('vote no')),
    };
    if (C.vote < 0) { // unlabeled column holding vote codes (FY2025)
      let best = -1, bn = 0;
      const nc = Math.max(...rows.slice(hi + 1).map(r => (r || []).length));
      for (let j = 0; j < nc; j++) { const n = rows.slice(hi + 1).filter(r => r && /^[a-z]\d{3}$/i.test(String(r[j] == null ? '' : r[j]).trim())).length; if (n > bn) { bn = n; best = j; } }
      if (bn >= 3) C.vote = best;
    }
    const g = (r, k) => (C[k] >= 0 ? r[C[k]] : null);
    const out = rows.slice(hi + 1).filter(r => r && norm(g(r, 'ent')) === norm(entity)).map(r => ({
      vote: C.vote >= 0 ? cleanVote(g(r, 'vote')) : '', mpStatus: String(g(r, 'st') || '').trim(), budget: String(g(r, 'bud') || '').trim(),
      aop: num(g(r, 'aop')), mp: num(g(r, 'mp')), appr: num(g(r, 'appr')), title: String(g(r, 'title') || '').trim(), dept: String(g(r, 'dept') || '').trim(),
      special: C.sp >= 0 ? /^y/i.test(String(g(r, 'sp') || '').trim()) : null,
    })).filter(r => r.title || r.vote); // drops total / check rows
    if (C.vote < 0 && master) { // map votes from MASTER CAPEX LIST
      const pool = master.filter(m => norm(m.entity) === norm(entity) && m.vote), used = new Set();
      out.forEach(r => {
        let best = null, bs = 0;
        pool.forEach(m => { if (used.has(m.vote)) return; const sc = overlap(tokens(r.title), tokens(m.title)).score + (Math.abs((m.mpAmt || 0) - r.mp) < 1 ? 0.2 : 0); if (sc > bs) { bs = sc; best = m; } });
        if (best && bs >= 0.6) { used.add(best.vote); r.vote = best.vote; }
      });
    }
    return out;
  }

  // Control List sheet "AOP 2026 CAPEX": prior-year votes (YEAR ≤ 2025) carried into AOP.
  function parseControlPrior(XLSX, wb) {
    const name = wb.SheetNames.find(n => /^aop 20\d\d capex$/.test(norm(n)));
    if (!name || !wb.Sheets[name]) return [];
    const rows = sheetRows(XLSX, wb.Sheets[name]);
    const hi = findHeader(rows, ['vote no', 'year', 'entity']);
    if (hi < 0) return [];
    const h = rows[hi];
    const C = {
      vote: colIndex(h, x => x === 'vote no'), year: colIndex(h, x => x === 'year'), entity: colIndex(h, x => x === 'entity'),
      dept: colIndex(h, x => x === 'department'), title: colIndex(h, x => x === 'capex title'), remarks: colIndex(h, x => x === 'remarks'),
      status: colIndex(h, x => x.startsWith('status progress')), mp: colIndex(h, x => x === 'mp amount'),
      budget: colIndex(h, x => x.startsWith('budgeted/')),
    };
    const g = (r, k) => (C[k] >= 0 ? r[C[k]] : null);
    const out = [];
    rows.slice(hi + 1).forEach(r => {
      if (!r) return;
      const year = parseInt(g(r, 'year'), 10);
      if (!year) return;
      out.push({
        vote: cleanVote(g(r, 'vote')), year, entity: String(g(r, 'entity') || '').trim(), dept: String(g(r, 'dept') || '').trim(),
        title: String(g(r, 'title') || '').trim(), remarks: String(g(r, 'remarks') || '').trim(), status: String(g(r, 'status') || '').trim(),
        mp: num(g(r, 'mp')), budget: String(g(r, 'budget') || '').trim(),
      });
    });
    return out;
  }

  function parseControl(XLSX, wb) {
    const name = wb.SheetNames.find(n => norm(n).includes('master capex list'));
    if (!name) throw new Error('Sheet "MASTER CAPEX LIST" tidak dijumpai dalam Capex Control List.');
    const rows = sheetRows(XLSX, wb.Sheets[name]);
    const hi = findHeader(rows, ['vote no', 'mp status', 'entity']);
    if (hi < 0) throw new Error('Header (Vote No / MP status / Entity) tidak dijumpai dalam MASTER CAPEX LIST.');
    const h = rows[hi];
    const C = {
      vote: colIndex(h, x => x === 'vote no'),
      mp: colIndex(h, x => x === 'mp status'),
      entity: colIndex(h, x => x === 'entity'),
      dept: colIndex(h, x => x === 'department'),
      budget: colIndex(h, x => x.startsWith('budgeted/')),
      aop: colIndex(h, x => x.startsWith('total amount as per aop')),
      mpAmt: colIndex(h, x => x.startsWith('total amount as per mp')),
      apprAmt: colIndex(h, x => x.startsWith('total amount as per approved mp')),
      type: colIndex(h, x => x.startsWith('type of capex')),
      project: colIndex(h, x => x === 'project name'),
      title: colIndex(h, x => x === 'capex title'),
      special: colIndex(h, x => x.startsWith('special project') && !x.includes('category')),
      cancelRemark: colIndex(h, x => x.startsWith('remarks if cancelled')),
    };
    const out = [];
    for (let i = hi + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const vote = cleanVote(r[C.vote]);
      if (!vote) continue;
      out.push({
        vote, voteRaw: String(r[C.vote]).trim(),
        mpStatus: String(r[C.mp] || '').trim(),
        entity: String(r[C.entity] || '').trim(),
        dept: String(r[C.dept] || '').trim(),
        budget: String(r[C.budget] || '').trim(),
        aop: num(r[C.aop]), mpAmt: num(r[C.mpAmt]), apprAmt: num(r[C.apprAmt]),
        type: String(r[C.type] || '').trim(),
        title: String(r[C.project] || r[C.title] || '').trim(),
        special: norm(r[C.special]) === 'yes',
        cancelRemark: C.cancelRemark >= 0 && r[C.cancelRemark] ? String(r[C.cancelRemark]) : '',
      });
    }
    return out;
  }

  function parseTracker(XLSX, wb) {
    const out = [];
    wb.SheetNames.forEach(name => {
      const rows = sheetRows(XLSX, wb.Sheets[name]);
      const hi = findHeader(rows, ['descriptions', 'po']); // Bahau tracker has no Vote No column
      if (hi < 0) return;
      const h = rows[hi];
      const C = {
        vote: colIndex(h, x => x === 'vote no'),
        dept: colIndex(h, x => x === 'department'),
        desc: colIndex(h, x => x === 'descriptions'),
        user: colIndex(h, x => x === 'user'),
        pic: colIndex(h, x => x === 'pic'),
        value: colIndex(h, x => x.startsWith('budget value')),
        po: colIndex(h, x => x === 'po'),
        contractor: colIndex(h, x => x === 'contractor'),
        remarks: colIndex(h, x => x === 'remarks'),
      };
      const steps = [['rfa/mp', 'mp', 'rfa'], ['ws'], ['rfq/rft', 'rft/rfq', 'rfq'], ['tech'], ['comm', 'comm/nego'], ['nego/soq', 'soq/ nego', 'soq/nego', 'soq'], ['award'], ['loa'], ['po']]
        .map(a => colIndex(h, x => a.includes(x)));
      let section = '';
      for (let i = hi + 1; i < rows.length; i++) {
        const r = rows[i] || [];
        const vote = C.vote >= 0 ? cleanVote(r[C.vote]) : '';
        const desc = r[C.desc];
        if (!desc) {
          // Section marker rows, e.g. "PROJECT DIFFER TO 2027", "POSTPONE PROJECT"
          const txt = r.filter(c => typeof c === 'string').join(' ');
          if (/differ|defer|postpone/i.test(txt)) section = txt.trim();
          continue;
        }
        if (!vote && !desc) continue;
        const stepDone = steps.map(ci => ci >= 0 && truthy(r[ci]));
        const rem = String(r[C.remarks] || '').trim();
        out.push({
          sheet: name, vote, desc: String(desc).trim(),
          dept: String(r[C.dept] || ''), user: String(r[C.user] || ''), pic: String(r[C.pic] || ''),
          value: num(r[C.value]), po: C.po >= 0 && truthy(r[C.po]),
          stepDone, contractor: String(r[C.contractor] || '').trim(),
          remarks: rem, section, noVote: C.vote < 0,
          deferred: !!section || /\b(differ|defer|postpone)/i.test(rem),
          cancelled: /^cancel/i.test(rem),
          deferTo: ((section || (/\b(differ|defer|postpone)/i.test(rem) ? rem : '')).match(/20\d\d/) || [''])[0],
        });
      }
    });
    if (!out.length) throw new Error('Tiada baris projek dijumpai dalam Project Tracker (header Descriptions / PO).');
    return out;
  }

  // Tracker without Vote No (Bahau): give each row the vote of the CAPEX with the most similar title.
  // Words are weighted by rarity (generic words such as "overhaul", "mill" count little); equipment tags
  // (e.g. 522BF1, 531KL1) must agree when both titles have one; the same amount adds weight.
  // pool = [{vote, title, value}] from the Control List (entity) + Capex Schedule.
  const isTag = w => /\d/.test(w) && /[a-z]/.test(w);
  function assignTrackerVotes(tracker, pool) {
    const P = [], seen = new Set();
    (pool || []).forEach(p => { const v = cleanVote(p.vote); if (!v || /^0+$/.test(v)) return; const k = v + '|' + norm(p.title); if (seen.has(k)) return; seen.add(k); P.push({ vote: v, tok: tokens(p.title), value: p.value || 0 }); });
    const df = {}, docs = P.map(p => p.tok).concat(tracker.map(t => tokens(t.desc)));
    docs.forEach(d => d.forEach(w => { df[w] = (df[w] || 0) + 1; }));
    const W = w => Math.log((docs.length + 1) / (df[w] || 1));
    const sumW = set => { let x = 0; set.forEach(w => { x += W(w); }); return x; };
    return tracker.map(t0 => {
      const t = Object.assign({}, t0);
      if (t.vote || !t.noVote) return t;
      const tt = tokens(t.desc), tw = sumW(tt), tTags = [...tt].filter(isTag);
      let best = null, bs = 0;
      P.forEach(p => {
        let cw = 0, n = 0; tt.forEach(w => { if (p.tok.has(w)) { cw += W(w); n++; } });
        if (!n) return;
        const pTags = [...p.tok].filter(isTag);
        if (tTags.length && pTags.length && !tTags.some(x => p.tok.has(x))) return; // different equipment
        const same = t.value > 0 && p.value > 0 && Math.abs(t.value - p.value) <= Math.max(1, 0.01 * p.value);
        const sc = cw / Math.max(1e-9, Math.min(tw, sumW(p.tok))) + (same ? 0.2 : 0);
        if (sc > bs) { bs = sc; best = Object.assign({ n, same }, p); }
      });
      if (best && bs >= 0.55 && (best.n >= 2 || best.same)) { t.vote = best.vote; t.matchedBy = 'description'; t.matchScore = Math.round(bs * 100) / 100; }
      return t;
    });
  }

  function parseWorkbook(XLSX, wb, opt) {
    opt = opt || {};
    const kind = detectKind(wb);
    if (kind === 'control') {
      const rows = parseControl(XLSX, wb);
      return { kind, rows, prior: parseControlPrior(XLSX, wb), fy: opt.fy || fyOf(wb.SheetNames, opt.fileName), list: parseEntityList(XLSX, wb, opt.entity || 'NSCI PS', rows) };
    }
    if (kind === 'tracker') return { kind, rows: parseTracker(XLSX, wb) };
    if (kind === 'schedule') { const p = parseSchedule(XLSX, wb); return { kind, rows: p.rows, asAt: p.asAt, sheet: p.sheet, prev: p.prev, format: p.format || 'master' }; }
    // Fallback: try both
    try { return { kind: 'tracker', rows: parseTracker(XLSX, wb) }; } catch (e) { /* ignore */ }
    return { kind: 'control', rows: parseControl(XLSX, wb) };
  }

  // ---------- analyze ----------
  const STAGES = [
    { key: 'bc', name: 'Business Case', owner: 'User · Finance' },
    { key: 'mp', name: 'MP', owner: 'User · Finance · Proc.', foot: 'Green Form/MP/RFA Approval' },
    { key: 'tender', name: 'Tender', owner: 'User · Proc.', foot: 'PR → PO' },
    { key: 'exec', name: 'Execution', owner: 'User', foot: 'Start Project → Handover' },
    { key: 'done', name: 'Completed', owner: 'User', foot: 'COV' },
  ];

  function analyze(control, tracker, opt) {
    opt = Object.assign({ entity: 'NSCI PS', extraVotes: ['C114'], completed: [], withUnbudgeted: false }, opt || {});
    const extra = new Set(opt.extraVotes.map(v => cleanVote(v)).filter(Boolean));
    const withUb = !!opt.withUnbudgeted, isB = c => norm(c.budget) === 'budgeted';
    const completed = new Set(opt.completed);
    const ent = norm(opt.entity);
    const sched = {};
    (opt.schedule || []).forEach(r => { const v = cleanVote(r.vote); if (v) sched[v] = r; });

    const items = control
      .filter(c => norm(c.entity) === ent)
      .filter(c => ((isB(c) || (withUb && norm(c.budget).startsWith('unbudgeted'))) && !c.special) || extra.has(c.vote))
      .map(c => Object.assign({}, c, {
        value: c.mpAmt || c.aop,
        tokens: tokens(c.title),
        track: [],
        ub: !isB(c),
      }));

    // Map tracker rows to items: same vote first, description match when the vote is wrong/missing.
    const unmatched = [];
    tracker.forEach(t => {
      const tt = tokens(t.desc);
      const same = items.filter(i => i.vote === t.vote);
      let best = null, bestS = { n: 0, score: 0 };
      items.forEach(i => { const s = overlap(tt, i.tokens); if (s.score > bestS.score || (s.score === bestS.score && s.n > bestS.n)) { best = i; bestS = s; } });
      const strong = best && bestS.n >= 2 && bestS.score >= 0.6;
      let target = null;
      if (same.length === 1) {
        const sameS = overlap(tt, same[0].tokens);
        target = (strong && best !== same[0] && sameS.score < 0.3) ? best : same[0];
      } else if (same.length > 1) {
        target = same.reduce((a, b) => overlap(tt, b.tokens).score > overlap(tt, a.tokens).score ? b : a);
      }
      // Rows whose vote is not in scope are ignored (other budgets / unbudgeted items).
      if (target) { target.track.push(t); if (target.vote !== t.vote) t.matchedBy = 'description'; }
      else if (items.length) unmatched.push(t);
    });

    items.forEach(i => {
      const deferred = i.track.some(t => t.deferred);
      const cancelled = norm(i.mpStatus) === 'cancelled' || (i.track.length > 0 && i.track.every(t => t.cancelled));
      const reclass = !withUb && norm(i.budget).startsWith('unbudgeted'); // split layout: unbudgeted staged by progress
      const s = sched[i.vote];
      // Bahau: no PO flag per vote in the tracker match → spend / commitment in the Status Report also counts as PO
      i.spendPO = !!(opt.spendIsPO && s && s.est > 0 && /^(wip|for closure|closed)$/.test(norm(s.status)));
      const po = i.track.some(t => t.po) || i.spendPO;
      i.schedStatus = s ? [s.status, s.details].filter(Boolean).join(' · ') : '';
      i.schedDone = !!s && /^(for closure|closed)/.test(norm(s.status));
      if (deferred) { i.stage = 'bc'; i.tag = 'Deferred → 2027'; i.tagType = 'deferred'; }
      else if (cancelled) { i.stage = 'bc'; i.tag = 'Cancelled'; i.tagType = 'cancelled'; }
      else if (reclass) { i.stage = 'bc'; i.tag = 'Reclassified → Unbudgeted'; i.tagType = 'reclass'; }
      else if (norm(i.mpStatus) !== 'approved') i.stage = 'mp';
      else if (i.schedDone || (po && completed.has(i.vote))) i.stage = 'done';
      else if (po) i.stage = 'exec';
      else i.stage = 'tender';
      const m = i.track.map(t => t.deferTo || (t.section.match(/20\d\d/) || [''])[0]).find(Boolean);
      if (i.tagType === 'deferred' && m) i.tag = 'Deferred → ' + m;
      i.status = (i.track.length ? i.track.map(t => t.remarks).filter(Boolean).join('; ') : '(tiada dalam tracker)') + (i.schedDone ? ` · Schedule: ${i.schedStatus}` : '')
        + (i.spendPO && !i.track.some(t => t.po) ? ` · Status Report: spent/committed ${fmtRM(s.est)}` : '');
      delete i.tokens;
    });

    const sum = (l, f) => l.reduce((a, b) => a + (b[f] || 0), 0);
    const part = l => ({ count: l.length, value: sum(l, 'value'), aop: sum(l, 'aop'), items: l });
    const stages = STAGES.map(s => {
      const list = items.filter(i => i.stage === s.key);
      return Object.assign({}, s, { count: list.length, value: sum(list, 'value'), items: list, b: part(list.filter(i => !i.ub)), u: part(list.filter(i => i.ub)) });
    });
    const total = Object.assign(part(items), { b: part(items.filter(i => !i.ub)), u: part(items.filter(i => i.ub)) });
    const poItems = items.filter(i => (i.stage === 'exec' || i.stage === 'done') && (i.track.some(t => t.po) || i.spendPO));
    return { items, stages, total, po: { count: poItems.length, value: poItems.reduce((a, b) => a + b.value, 0) }, unmatched,
      schedDone: items.filter(i => i.stage === 'done' && i.schedDone), withSchedule: !!(opt.schedule && opt.schedule.length), withUnbudgeted: withUb,
      notInTracker: items.filter(i => !i.track.length) };
  }

  // ---------- layout (inches) ----------
  const COL = {
    navy: '1F3864', text: '333333', grey: '7F7F7F', line: 'BFBFBF', band: 'DCE6F2',
    bc: { bar: 'A9B4C2', fill: 'F1F4F8', txt: '595959', border: 'A9B4C2', chip: '262626' },
    mp: { bar: 'E88080', fill: 'FDECEC', txt: 'C62828', border: 'E88080', chip: '7F1D1D' },
    tender: { bar: 'F5C26B', fill: 'FFF6E5', txt: 'B26A00', border: 'F5C26B', chip: '6B4200' },
    exec: { bar: '6FA8DC', fill: 'EAF2FB', txt: '1F5FA8', border: '6FA8DC', chip: '0D3C7A' },
    done: { bar: '7CC47F', fill: 'E8F5E9', txt: '2E7D32', border: '7CC47F', chip: '1B5E20' },
    tag: { deferred: ['E0B300', 'FFF4C2', '7A6000'], cancelled: ['E05050', 'FDE2E2', 'B02020'], reclass: ['8E6CC0', 'EEE7F8', '5B3A8E'] },
  };

  function layout(res, meta) {
    meta = Object.assign({ title: 'CAPEX Progress — BK Plant 2026', prepared: 'Prepared for MORPH 8 2026', updated: '', shortNames: {} }, meta || {});
    const P = [], HEAD = 'Segoe UI';
    const rect = (x, y, w, h, o) => P.push(Object.assign({ t: 'rect', x, y, w, h }, o));
    const text = (x, y, w, h, runs, o) => P.push(Object.assign({ t: 'text', x, y, w, h, runs: typeof runs === 'string' ? [{ text: runs }] : runs }, o));
    const line = (x1, y1, x2, y2, o) => P.push(Object.assign({ t: 'line', x1, y1, x2, y2 }, o));
    const poly = (x, y, w, h, pts, o) => P.push(Object.assign({ t: 'poly', x, y, w, h, pts }, o));
    const S = k => res.stages.find(s => s.key === k);
    const R = 12.93; // right edge

    // Title + subtitle
    text(0.35, 0.2, 12.5, 0.5, meta.title, { size: 28, bold: true, color: COL.navy, valign: 'middle' });
    text(0.35, 0.74, 12.5, 0.28, [
      { text: `${res.total.count} ${meta.scope || 'budgeted CAPEX'} worth ` }, { text: fmtRM(res.total.value), bold: true },
      { text: ' — ' }, { text: `${res.po.count} have PO issued`, bold: true }, { text: ` (${fmtRM(res.po.value)}) and ` },
      { text: `${S('tender').count} are in Tender`, bold: true }, { text: ` (${fmtRM(S('tender').value)}).` },
    ], { size: 12.5, color: '262626', valign: 'middle' });

    // Body (section bar → total box) is drawn on the original grid, then lifted by BODY_DY (template).
    const BODY_DY = -0.124, b0 = P.length;
    // Section bar
    rect(0.35, 1.32, R - 0.35, 0.34, { fill: COL.navy });
    rect(0.41, 1.355, 0.27, 0.27, { fill: 'FFFFFF' });
    text(0.41, 1.355, 0.27, 0.27, '1', { size: 10, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
    text(0.76, 1.32, 8, 0.34, 'CAPEX STATUS — CURRENT STAGE (No. of CAPEX)', { size: 12.5, bold: true, color: 'FFFFFF', valign: 'middle', spacing: 1.3 });
    text(9.2, 1.32, 3.6, 0.34, meta.prepared, { size: 10, italic: true, color: 'FFFFFF', align: 'right', valign: 'middle' });

    // Stage columns (shared by chart and stage boxes)
    const n = 5, fx = 0.89, cw = 1.93, tip = 0.12;
    const colX = i => fx + i * cw;

    // Waterfall chart
    const base = 5.55, top = 2.38, totalN = Math.max(1, res.stages.reduce((a, s) => a + s.count, 0));
    const unit = (base - top) / totalN;
    line(fx, base, fx + n * cw, base, { color: '7F7F7F', w: 1.5 });
    let cum = 0;
    const labels = [];
    res.stages.forEach((s, i) => {
      const c = COL[s.key];
      const bw = cw * 0.575, bx = colX(i) + (cw - bw) / 2;
      const y0 = base - cum * unit, y1 = base - (cum + s.count) * unit;
      if (s.count > 0) rect(bx, y1, bw, y0 - y1, { fill: c.bar });
      if (i < n - 1) line(bx + bw, y1, colX(i + 1) + (cw - bw) / 2, y1, { color: 'A6A6A6', w: 1, dash: true });
      labels.push({ s, y: y1, barX: bx + bw / 2 });
      cum += s.count;
    });
    // Count chips on the left; keep apart, preserve order (top = last stage)
    const chipH = 0.3, minGap = 0.35;
    const sorted = labels.slice().sort((a, b) => b.y - a.y); // bottom first
    let prev = Infinity;
    sorted.forEach(l => { l.cy = Math.min(l.y, prev - minGap); prev = l.cy; });
    if (sorted.length && sorted[sorted.length - 1].cy < 1.92) {
      const shift = 1.92 - sorted[sorted.length - 1].cy; sorted.forEach(l => { l.cy += shift; });
    }
    sorted.forEach(l => {
      const c = COL[l.s.key];
      line(0.84, l.cy, l.barX, l.cy, { color: c.bar, w: 1, dot: true });
      if (Math.abs(l.cy - l.y) > 0.01) line(l.barX, l.cy, l.barX, l.y, { color: c.bar, w: 1, dot: true });
      rect(0.3, l.cy - chipH / 2, 0.54, chipH, { fill: c.bar, radius: 0.06 });
      text(0.3, l.cy - chipH / 2, 0.54, chipH, String(l.s.count), { size: 14, bold: true, font: HEAD, color: c.chip, align: 'center', valign: 'middle' });
    });

    // Business case side panel
    const bc = S('bc');
    const px = 10.94, pw = R - 10.94, py = 1.97, ph = base - py;
    rect(px, py, pw, ph, { fill: 'FFFFFF', line: 'C9D5E8', lineW: 0.75 });
    rect(px, py, pw, 0.5, { fill: COL.navy });
    text(px + 0.12, py + 0.05, pw - 0.24, 0.22, `BUSINESS CASE (${bc.count})`, { size: 12, bold: true, color: 'FFFFFF', valign: 'middle' });
    text(px + 0.12, py + 0.26, pw - 0.24, 0.2, 'Not proceeding in 2026', { size: 8, color: 'D9E1F2', valign: 'middle' });
    const pitch = Math.min(0.98, (ph - 0.72) / Math.max(1, bc.items.length));
    bc.items.forEach((it, k) => {
      const iy = py + 0.67 + k * pitch;
      const tc = COL.tag[it.tagType] || COL.tag.reclass;
      rect(px + 0.11, iy + 0.01, 0.045, 0.72, { fill: tc[0] });
      text(px + 0.21, iy, 0.9, 0.22, it.vote, { size: 14, bold: true, color: COL.navy, valign: 'middle' });
      text(px + 0.95, iy, pw - 1.07, 0.22, fmtRM(it.value), { size: 14, bold: true, color: '262626', align: 'right', valign: 'middle' });
      const nm = (meta.shortNames || {})[it.vote] || it.title;
      text(px + 0.21, iy + 0.26, pw - 0.3, 0.2, nm.length > 34 ? nm.slice(0, 33).replace(/\s+\S*$/, '') + '…' : nm, { size: 9, color: '262626', valign: 'middle' });
      const tw = Math.min(pw - 0.3, 0.2 + it.tag.length * 0.062);
      rect(px + 0.21, iy + 0.5, tw, 0.22, { fill: tc[1], radius: 0.11 });
      text(px + 0.21, iy + 0.5, tw, 0.22, it.tag, { size: 8.5, bold: true, color: tc[2], align: 'center', valign: 'middle' });
      if (k < bc.items.length - 1) line(px + 0.11, iy + 0.88, px + pw - 0.11, iy + 0.88, { color: 'E3E7ED', w: 0.75 });
    });

    // Stage boxes (chevrons with a header band)
    const fy = 5.82, fh = 1.49, band = 0.31, bt = tip * band / (fh / 2);
    res.stages.forEach((s, i) => {
      const c = COL[s.key], x = colX(i);
      const shape = [[0, 0], [cw, 0], [cw + tip, fh / 2], [cw, fh], [0, fh]].concat(i ? [[tip, fh / 2]] : []);
      poly(x, fy, cw + tip, fh, shape, { fill: c.fill });
      poly(x, fy, cw + tip, band, [[0, 0], [cw, 0], [cw + bt, band], [i ? bt : 0, band]], { fill: COL.band });
      poly(x, fy, cw + tip, fh, shape, { line: c.border, lineW: 1.25 });
      const L = x + (i ? tip : 0) + 0.05, Rr = x + cw + 0.05, cx = (L + Rr) / 2, div = L + 0.79;
      text(L, fy, Rr - L, band, s.name, { size: 14, bold: true, font: HEAD, color: COL.navy, align: 'center', valign: 'middle' });
      rect(cx - 0.685, 6.19, 1.37, 0.21, { fill: 'FFFFFF', line: c.border, lineW: 0.75, radius: 0.105 });
      text(cx - 0.685, 6.19, 1.37, 0.21, s.owner, { size: 8.5, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
      text(L, 6.44, div - L, 0.42, String(s.count), { size: 28, bold: true, font: HEAD, color: c.txt, align: 'center', valign: 'middle' });
      text(L, 6.85, div - L, 0.12, 'CAPEX', { size: 7, font: HEAD, color: '595959', align: 'center', valign: 'middle', spacing: 1 });
      line(div, 6.49, div, 6.9, { color: c.border, w: 0.75 });
      text(div, 6.5, Rr - div, 0.34, fmtRM(s.value), { size: 14, bold: true, font: HEAD, color: c.txt, align: 'center', valign: 'middle', wrap: false });
      text(div, 6.82, Rr - div, 0.12, 'VALUE', { size: 7, font: HEAD, color: '595959', align: 'center', valign: 'middle', spacing: 1 });
      const foot = s.key === 'bc' ? s.items.map(it => it.vote).join(' · ') : s.foot;
      text(L - 0.05, 7.04, Rr - L + 0.05, 0.2, foot || '', { size: 11, bold: true, color: s.key === 'bc' ? '404040' : c.txt, align: 'center', valign: 'middle' });
    });
    // connector circles at the next box's notch, in this stage's colour
    res.stages.forEach((s, i) => {
      if (i < n - 1) P.push({ t: 'ellipse', x: colX(i + 1) + 0.01, y: 6.45, w: 0.18, h: 0.2, fill: 'FFFFFF', line: COL[s.key].border, lineW: 2 });
    });

    // Total box
    const tx = 10.93, tw2 = R - 10.93;
    rect(tx, fy, tw2, fh, { fill: 'EEF2F8', line: '8EA9CF', lineW: 1.25 });
    rect(tx + 0.01, fy + 0.01, tw2 - 0.02, band - 0.01, { fill: COL.band });
    const TB = meta.totalBox; // optional: { label, countText, rows: [[label, value], ...] } (e.g. other plants)
    if (TB && TB.rows && TB.rows.length) {
      const ix = tx + 0.1, iw = tw2 - 0.2;
      text(tx, fy, tw2, band, TB.label || 'Total', { size: 12, bold: true, font: HEAD, color: COL.navy, align: 'center', valign: 'middle', wrap: false });
      rect(tx + 0.14, 6.19, tw2 - 0.28, 0.46, { fill: COL.navy, radius: 0.06 });
      text(tx + 0.14, 6.19, tw2 - 0.28, 0.46, fmtRM(res.total.value), { size: 24, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle' });
      line(ix, 6.72, ix + iw, 6.72, { color: 'D9E1EC', w: 0.75 });
      text(ix, 6.75, iw, 0.2, TB.countText || `${res.total.count} CAPEX`, { size: 9, bold: true, color: COL.navy, valign: 'middle', wrap: false });
      text(ix, 6.75, iw, 0.2, `AOP ${fmtRM(res.total.aop)}`, { size: 8, color: '595959', align: 'right', valign: 'middle', wrap: false });
      TB.rows.forEach(([l, v], k) => {
        text(ix, 6.97 + k * 0.155, iw, 0.155, l, { size: 8, color: '595959', valign: 'middle' });
        text(ix, 6.97 + k * 0.155, iw, 0.155, v, { size: 8, bold: true, color: '404040', align: 'right', valign: 'middle' });
      });
    } else {
      text(tx, fy, tw2, band, 'Total', { size: 13, bold: true, font: HEAD, color: COL.navy, align: 'center', valign: 'middle' });
      rect(tx + 0.14, 6.26, tw2 - 0.28, 0.52, { fill: COL.navy, radius: 0.06 });
      text(tx + 0.14, 6.26, tw2 - 0.28, 0.52, fmtRM(res.total.value), { size: 24, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle' });
      line(tx + 0.14, 6.89, tx + tw2 - 0.14, 6.89, { color: 'D9E1EC', w: 0.75 });
      text(tx + 0.14, 6.96, 1.0, 0.24, `${res.total.count} CAPEX`, { size: 10.5, bold: true, color: COL.navy, valign: 'middle' });
      text(tx + 0.9, 6.96, tw2 - 1.04, 0.24, `AOP ${fmtRM(res.total.aop)}`, { size: 10.5, color: '595959', align: 'right', valign: 'middle' });
    }

    P.slice(b0).forEach(p => { ['y', 'y1', 'y2'].forEach(k => { if (typeof p[k] === 'number') p[k] = +(p[k] + BODY_DY).toFixed(4); }); });

    // Footer
    text(fx, 7.31, 9, 0.17, [{ text: 'Data sources: ', bold: true }, { text: meta.sources || ('Finance CAPEX Controllist · Procurement CAPEX Tracking' + (res.withSchedule ? ' · Finance CAPEX Schedule' : '')) }], { size: 8, color: '7F7F7F', valign: 'middle' });
    text(9.4, 7.31, R - 9.4, 0.17, meta.updated ? [{ text: 'Last updated: ', bold: true }, { text: meta.updated }] : '', { size: 8, color: '7F7F7F', align: 'right', valign: 'middle' });
    return P;
  }


  // D(i) split layout: Budgeted stage boxes (left), Unbudgeted (right), paired waterfall (middle), total strip (bottom).
  function layoutSplit(res, meta) {
    meta = Object.assign({ title: 'CAPEX Progress — BK Plant 2026', prepared: 'Prepared for MORPH 8 2026', updated: '' }, meta || {});
    const P = [], HEAD = 'Segoe UI', R = 12.93;
    const rect = (x, y, w, h, o) => P.push(Object.assign({ t: 'rect', x, y, w, h }, o));
    const text = (x, y, w, h, runs, o) => P.push(Object.assign({ t: 'text', x, y, w, h, runs: typeof runs === 'string' ? [{ text: runs }] : runs }, o));
    const line = (x1, y1, x2, y2, o) => P.push(Object.assign({ t: 'line', x1, y1, x2, y2 }, o));
    const T = res.total, tb = T.b, tu = T.u, S = k => res.stages.find(s => s.key === k);

    // Title + subtitle
    text(0.35, 0.2, 12.5, 0.5, meta.title, { size: 28, bold: true, color: COL.navy, valign: 'middle' });
    text(0.35, 0.74, 12.5, 0.28, [
      { text: `${T.count} CAPEX worth ` }, { text: fmtRM(T.value), bold: true },
      { text: ` (${tb.count} budgeted ${fmtRM(tb.value)} · ${tu.count} unbudgeted ${fmtRM(tu.value)}) — ` },
      { text: `${res.po.count} have PO issued`, bold: true }, { text: ` (${fmtRM(res.po.value)}) and ` },
      { text: `${S('tender').count} are in Tender`, bold: true }, { text: ` (${fmtRM(S('tender').value)}).` },
    ], { size: 12.5, color: '262626', valign: 'middle' });

    // Section bar
    const sy = 1.196;
    rect(0.35, sy, R - 0.35, 0.34, { fill: COL.navy });
    rect(0.41, sy + 0.035, 0.27, 0.27, { fill: 'FFFFFF' });
    text(0.41, sy + 0.035, 0.27, 0.27, '1', { size: 10, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
    text(0.76, sy, 8, 0.34, 'CAPEX STATUS — CURRENT STAGE (No. of CAPEX)', { size: 12.5, bold: true, color: 'FFFFFF', valign: 'middle', spacing: 1.3 });
    text(9.2, sy, 3.6, 0.34, meta.prepared, { size: 10, italic: true, color: 'FFFFFF', align: 'right', valign: 'middle' });

    // Stage columns (header, 5 stage boxes, total box) with horizontal bars growing from the inner edge
    const top = 1.66, colW = 2.85, hh = 0.34, gap = 0.06, by0 = top + hh + 0.06, bh = 0.8, th = 0.74;
    const rowY = i => by0 + i * (bh + gap), ty = rowY(5);
    const column = (x, label, sum, head, part) => {
      rect(x, top, colW, hh, { fill: head });
      text(x + 0.12, top, colW - 0.24, hh, label, { size: 12, bold: true, color: 'FFFFFF', valign: 'middle', spacing: 1 });
      res.stages.forEach((s, i) => {
        const c = COL[s.key], y = rowY(i), d = s[part];
        rect(x, y, colW, bh, { fill: c.fill, line: c.border, lineW: 1 });
        rect(x, y, 0.09, bh, { fill: c.bar });
        text(x + 0.2, y + 0.04, 1.65, 0.3, s.name, { size: 13, bold: true, font: HEAD, color: COL.navy, valign: 'middle' });
        text(x + 0.2, y + 0.34, 1.65, 0.18, s.owner, { size: 8.5, color: '595959', valign: 'middle' });
        text(x + 0.2, y + 0.54, 1.65, 0.2, s.foot || 'Not proceeding in 2026', { size: 8.5, bold: true, color: c.txt, valign: 'middle' });
        text(x + 1.7, y + 0.02, colW - 1.8, 0.45, String(d.count), { size: 26, bold: true, font: HEAD, color: c.txt, align: 'right', valign: 'middle' });
        text(x + 1.4, y + 0.48, colW - 1.5, 0.26, fmtRM(d.value), { size: 12, bold: true, font: HEAD, color: c.txt, align: 'right', valign: 'middle', wrap: false });
      });
      // Total box after Completed (COV)
      rect(x, ty, colW, th, { fill: 'EEF2F8', line: '8EA9CF', lineW: 1.25 });
      rect(x, ty, 0.09, th, { fill: head });
      text(x + 0.2, ty, 1.4, th, 'Total', { size: 14, bold: true, font: HEAD, color: COL.navy, valign: 'middle' });
      text(x + 1.5, ty + 0.03, colW - 1.6, 0.42, `${sum.count}`, { size: 24, bold: true, font: HEAD, color: COL.navy, align: 'right', valign: 'middle' });
      text(x + 1.2, ty + 0.44, colW - 1.3, 0.26, fmtRM(sum.value), { size: 13, bold: true, font: HEAD, color: COL.navy, align: 'right', valign: 'middle', wrap: false });
    };
    column(0.35, 'BUDGETED', tb, COL.navy, 'b');
    column(R - colW, 'UNBUDGETED', tu, '5B3A8E', 'u');

    // Horizontal bars: budgeted from the left boxes, unbudgeted from the right boxes (shared scale, No. of CAPEX)
    const midL = 0.35 + colW, midR = R - colW, cx = (midL + midR) / 2;
    // bar height = box height; scale so the longest budgeted + unbudgeted pair still fits the row
    const lab = 0.55, k = (midR - midL - 2 * lab - 0.1) / Math.max(1, ...res.stages.map(s => s.b.count + s.u.count)), barH = bh;
    text(midL, top, midR - midL, hh, 'No. of CAPEX', { size: 9.5, italic: true, color: COL.grey, align: 'center', valign: 'middle' });
    res.stages.forEach((s, i) => {
      const c = COL[s.key], y = rowY(i), cy = y + bh / 2;
      const lb = s.b.count * k, lu = s.u.count * k;
      if (lb > 0) rect(midL, y, lb, barH, { fill: c.bar });
      text(midL + lb + 0.08, cy - 0.25, lab - 0.08, 0.5, String(s.b.count), { size: 18, bold: true, font: HEAD, color: c.chip, valign: 'middle' });
      if (lu > 0) rect(midR - lu, y, lu, barH, { fill: c.bar });
      text(midR - lu - lab, cy - 0.25, lab - 0.08, 0.5, String(s.u.count), { size: 18, bold: true, font: HEAD, color: c.chip, align: 'right', valign: 'middle' });
    });

    // Grand total (middle, same row as the column totals)
    const gw = 3.3, gx = cx - gw / 2;
    rect(gx, ty, gw, th, { fill: COL.navy, radius: 0.06 });
    text(gx, ty + 0.04, gw, 0.18, 'TOTAL 2026 (BUDGETED + UNBUDGETED)', { size: 8.5, bold: true, color: 'D9E1F2', align: 'center', valign: 'middle', spacing: 0.5 });
    text(gx, ty + 0.2, gw, 0.34, [{ text: fmtRM(T.value), size: 20, bold: true }, { text: `  ·  ${T.count} CAPEX`, size: 11, bold: false }], { size: 11, color: 'FFFFFF', align: 'center', valign: 'middle', wrap: false });
    text(gx, ty + 0.54, gw, 0.17, `AOP ${fmtRM(T.aop)}`, { size: 9, color: 'D9E1F2', align: 'center', valign: 'middle' });

    // Footer
    text(0.89, 7.31, 9, 0.17, [{ text: 'Data sources: ', bold: true }, { text: meta.sources || ('Finance CAPEX Controllist · Procurement CAPEX Tracking' + (res.withSchedule ? ' · Finance CAPEX Schedule' : '')) }], { size: 8, color: '7F7F7F', valign: 'middle' });
    text(9.4, 7.31, R - 9.4, 0.17, meta.updated ? [{ text: 'Last updated: ', bold: true }, { text: meta.updated }] : '', { size: 8, color: '7F7F7F', align: 'right', valign: 'middle' });
    return P;
  }

  // D(i) flow layout: template waterfall + chevrons, each stage split Budgeted (solid) / Unbudgeted (light), key messages panel.
  function layoutFlow(res, meta) {
    meta = Object.assign({ title: 'CAPEX Progress — BK Plant 2026', prepared: 'Prepared for MORPH 8 2026', updated: '' }, meta || {});
    const P = [], HEAD = 'Segoe UI', R = 12.93;
    const rect = (x, y, w, h, o) => P.push(Object.assign({ t: 'rect', x, y, w, h }, o));
    const text = (x, y, w, h, runs, o) => P.push(Object.assign({ t: 'text', x, y, w, h, runs: typeof runs === 'string' ? [{ text: runs }] : runs }, o));
    const line = (x1, y1, x2, y2, o) => P.push(Object.assign({ t: 'line', x1, y1, x2, y2 }, o));
    const poly = (x, y, w, h, pts, o) => P.push(Object.assign({ t: 'poly', x, y, w, h, pts }, o));
    const T = res.total, S = k => res.stages.find(s => s.key === k);
    const split = !!res.withUnbudgeted, tb = T.b || T, tu = T.u || { count: 0, value: 0 };
    const UB = '5B3A8E';
    const tint = (h, a) => [0, 2, 4].map(k => Math.round(parseInt(h.substr(k, 2), 16) * (1 - a) + 255 * a).toString(16).padStart(2, '0')).join('').toUpperCase();

    // Title + subtitle
    text(0.35, 0.2, 12.5, 0.5, meta.title, { size: 28, bold: true, color: COL.navy, valign: 'middle' });
    text(0.35, 0.74, 12.5, 0.28, [
      { text: `${T.count} ${split ? 'CAPEX' : 'budgeted CAPEX'} worth ` }, { text: fmtRM(T.value), bold: true },
      { text: ' — ' }, { text: `${res.po.count} have PO issued`, bold: true }, { text: ` (${fmtRM(res.po.value)}) and ` },
      { text: `${S('tender').count} are in Tender`, bold: true }, { text: ` (${fmtRM(S('tender').value)}).` },
    ], { size: 12.5, color: '262626', valign: 'middle' });

    // Body drawn on the template grid, lifted by BODY_DY
    const BODY_DY = -0.124, b0 = P.length;
    rect(0.35, 1.32, R - 0.35, 0.34, { fill: COL.navy });
    rect(0.41, 1.355, 0.27, 0.27, { fill: 'FFFFFF' });
    text(0.41, 1.355, 0.27, 0.27, '1', { size: 10, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
    text(0.76, 1.32, 8, 0.34, 'CAPEX STATUS — CURRENT STAGE (No. of CAPEX)', { size: 12.5, bold: true, color: 'FFFFFF', valign: 'middle', spacing: 1.3 });
    text(9.2, 1.32, 3.6, 0.34, meta.prepared, { size: 10, italic: true, color: 'FFFFFF', align: 'right', valign: 'middle' });

    const n = 5, fx = 0.89, cw = 1.93, tip = 0.12, colX = i => fx + i * cw;
    const fy = 5.57, fh = 1.74, band = 0.31, bt = tip * band / (fh / 2);

    // Legend
    if (split) {
      const lx = 8.05;
      rect(lx, 1.82, 0.2, 0.15, { fill: '8C8C8C' });
      text(lx + 0.26, 1.77, 0.9, 0.25, 'Budgeted', { size: 10, color: COL.text, valign: 'middle' });
      rect(lx + 1.25, 1.82, 0.2, 0.15, { fill: tint('8C8C8C', 0.55), line: '8C8C8C', lineW: 1.25 });
      text(lx + 1.51, 1.77, 1.1, 0.25, 'Unbudgeted', { size: 10, color: COL.text, valign: 'middle' });
    }

    // Waterfall: one bar per stage, budgeted (solid, bottom) + unbudgeted (light, top)
    const base = 5.3, top = 2.4, unit = (base - top) / Math.max(1, T.count);
    line(fx, base, fx + n * cw, base, { color: '7F7F7F', w: 1.5 });
    let cum = 0;
    const labels = [];
    res.stages.forEach((s, i) => {
      const c = COL[s.key], bw = cw * 0.575, bx = colX(i) + (cw - bw) / 2;
      const nb = split ? s.b.count : s.count, nu = split ? s.u.count : 0;
      const y0 = base - cum * unit, ym = y0 - nb * unit, y1 = ym - nu * unit;
      if (nb > 0) rect(bx, ym, bw, y0 - ym, { fill: c.bar });
      if (nu > 0) rect(bx, y1, bw, ym - y1, { fill: tint(c.bar, 0.55), line: c.bar, lineW: 1.5 });
      if (i < n - 1) line(bx + bw, y1, colX(i + 1) + (cw - bw) / 2, y1, { color: 'A6A6A6', w: 1, dash: true });
      labels.push({ s, y: y1, barX: bx + bw / 2 });
      cum += s.count;
    });
    const chipH = 0.3, minGap = 0.35, sorted = labels.slice().sort((a, b) => b.y - a.y);
    let prev = Infinity;
    sorted.forEach(l => { l.cy = Math.min(l.y, prev - minGap); prev = l.cy; });
    if (sorted.length && sorted[sorted.length - 1].cy < 2.06) { const sh = 2.06 - sorted[sorted.length - 1].cy; sorted.forEach(l => { l.cy += sh; }); }
    sorted.forEach(l => {
      const c = COL[l.s.key];
      line(0.84, l.cy, l.barX, l.cy, { color: c.bar, w: 1, dot: true });
      if (Math.abs(l.cy - l.y) > 0.01) line(l.barX, l.cy, l.barX, l.y, { color: c.bar, w: 1, dot: true });
      rect(0.3, l.cy - chipH / 2, 0.54, chipH, { fill: c.bar, radius: 0.06 });
      text(0.3, l.cy - chipH / 2, 0.54, chipH, String(l.s.count), { size: 14, bold: true, font: HEAD, color: c.chip, align: 'center', valign: 'middle' });
    });

    // Key messages panel
    const px = 10.94, pw = R - 10.94, py = 2.06, ph = base - py;
    rect(px, py, pw, ph, { fill: 'FFFFFF', line: 'C9D5E8', lineW: 0.75 });
    rect(px, py, pw, 0.42, { fill: COL.navy });
    text(px + 0.12, py, pw - 0.24, 0.42, 'KEY MESSAGES', { size: 12, bold: true, color: 'FFFFFF', valign: 'middle', spacing: 0.5 });
    const bc = S('bc'), mp = S('mp'), td = S('tender');
    const tagN = t => bc.items.filter(i => i.tagType === t).length;
    const why = [[tagN('deferred'), 'deferred'], [tagN('cancelled'), 'cancelled'], [tagN('reclass'), 'reclassified']].filter(x => x[0]).map(x => `${x[0]} ${x[1]}`).join(', ');
    const pct = T.value ? Math.round(tu.value / T.value * 100) : 0;
    const msgs = [
      [COL.exec.bar, [{ text: `${res.po.count} of ${T.count}`, bold: true }, { text: ` CAPEX have PO issued (${fmtRM(res.po.value)})` }]],
      [COL.tender.bar, [{ text: `${td.count} in Tender`, bold: true }, { text: ` (${fmtRM(td.value)}) — next to PO` }]],
      [COL.bc.bar, [{ text: `${bc.count} not proceeding`, bold: true }, { text: ` in 2026 (${fmtRM(bc.value)})${why ? ': ' + why : ''}` }]],
      [COL.mp.bar, mp.count ? [{ text: `${mp.count} MP pending`, bold: true }, { text: ` approval (${fmtRM(mp.value)})` }] : [{ text: 'No MP pending', bold: true }, { text: ' approval' }]],
    ].concat(split ? [[UB, [{ text: `Unbudgeted: ${tu.count} CAPEX`, bold: true }, { text: `, ${fmtRM(tu.value)} (${pct}% of value)` }]]] : []);
    // height per message from its estimated line count; spare space shared out as gaps
    const cpl = Math.floor((pw - 0.44) / 0.07), lh = 0.18;
    const nl = msgs.map(([, runs]) => Math.max(1, Math.ceil(runs.map(r => r.text).join('').length / cpl)));
    const used = nl.reduce((a, b) => a + b, 0) * lh, gapM = Math.max(0.08, (ph - 0.56 - used) / msgs.length);
    let iy = py + 0.56;
    msgs.forEach(([col, runs], k) => {
      rect(px + 0.14, iy + 0.05, 0.12, 0.12, { fill: col, radius: 0.02 });
      text(px + 0.34, iy, pw - 0.44, nl[k] * lh + 0.04, runs, { size: 10.5, color: COL.text });
      iy += nl[k] * lh + gapM;
    });

    // Chevrons (taller: stage total + Budgeted / Unbudgeted lines)
    const subLines = (L, W, d1, d2, c) => {
      line(L, fy + 1.12, L + W, fy + 1.12, { color: c.border, w: 0.5 });
      [['Budgeted', d1], ['Unbudgeted', d2]].forEach(([lab, d], k) => {
        const yy = fy + 1.15 + k * 0.165;
        text(L, yy, W, 0.165, lab, { size: 8.5, color: '595959', valign: 'middle' });
        text(L, yy, W, 0.165, `${d.count} · ${fmtRM(d.value)}`, { size: 9, bold: true, color: c.txt, align: 'right', valign: 'middle', wrap: false });
      });
    };
    res.stages.forEach((s, i) => {
      const c = COL[s.key], x = colX(i);
      const shape = [[0, 0], [cw, 0], [cw + tip, fh / 2], [cw, fh], [0, fh]].concat(i ? [[tip, fh / 2]] : []);
      poly(x, fy, cw + tip, fh, shape, { fill: c.fill });
      poly(x, fy, cw + tip, band, [[0, 0], [cw, 0], [cw + bt, band], [i ? bt : 0, band]], { fill: COL.band });
      poly(x, fy, cw + tip, fh, shape, { line: c.border, lineW: 1.25 });
      const L = x + (i ? tip : 0) + 0.08, Rr = x + cw - 0.04, cx = (L + Rr) / 2, div = L + 0.62, vR = x + cw - 0.1;
      text(L, fy, Rr - L, band, s.name, { size: 14, bold: true, font: HEAD, color: COL.navy, align: 'center', valign: 'middle' });
      rect(cx - 0.685, fy + 0.36, 1.37, 0.21, { fill: 'FFFFFF', line: c.border, lineW: 0.75, radius: 0.105 });
      text(cx - 0.685, fy + 0.36, 1.37, 0.21, s.owner, { size: 8.5, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
      text(L, fy + 0.6, div - L, 0.4, String(s.count), { size: 28, bold: true, font: HEAD, color: c.txt, align: 'center', valign: 'middle' });
      line(div, fy + 0.64, div, fy + 0.98, { color: c.border, w: 0.75 });
      text(div, fy + 0.63, vR - div, 0.34, fmtRM(s.value), { size: 13.5, bold: true, font: HEAD, color: c.txt, align: 'center', valign: 'middle', wrap: false });
      if (split) subLines(L, Rr - L, s.b, s.u, c);
      text(L - 0.05, fy + 1.49, Rr - L + 0.1, 0.22, s.foot || 'Not proceeding in 2026', { size: 9.5, bold: true, color: s.key === 'bc' ? '404040' : c.txt, align: 'center', valign: 'middle', wrap: false });
    });
    res.stages.forEach((s, i) => {
      if (i < n - 1) P.push({ t: 'ellipse', x: colX(i + 1) + 0.01, y: fy + fh / 2 - 0.1, w: 0.18, h: 0.2, fill: 'FFFFFF', line: COL[s.key].border, lineW: 2 });
    });

    // Total box
    const tx = 10.93, tw2 = R - 10.93, tL = tx + 0.12, tW = tw2 - 0.24;
    rect(tx, fy, tw2, fh, { fill: 'EEF2F8', line: '8EA9CF', lineW: 1.25 });
    rect(tx + 0.01, fy + 0.01, tw2 - 0.02, band - 0.01, { fill: COL.band });
    text(tx, fy, tw2, band, 'Total', { size: 14, bold: true, font: HEAD, color: COL.navy, align: 'center', valign: 'middle' });
    rect(tx + 0.14, fy + 0.38, tw2 - 0.28, 0.5, { fill: COL.navy, radius: 0.06 });
    text(tx + 0.14, fy + 0.38, tw2 - 0.28, 0.5, fmtRM(T.value), { size: 24, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle' });
    text(tL, fy + 0.9, tW, 0.2, `${T.count} CAPEX`, { size: 10.5, bold: true, color: COL.navy, valign: 'middle' });
    text(tL, fy + 0.9, tW, 0.2, `AOP ${fmtRM(T.aop)}`, { size: 10.5, color: '595959', align: 'right', valign: 'middle' });
    if (split) subLines(tL, tW, tb, tu, { border: '8EA9CF', txt: COL.navy });

    P.slice(b0).forEach(p => { ['y', 'y1', 'y2'].forEach(k => { if (typeof p[k] === 'number') p[k] = +(p[k] + BODY_DY).toFixed(4); }); });

    // Footer
    text(fx, 7.31, 9, 0.17, [{ text: 'Data sources: ', bold: true }, { text: meta.sources || ('Finance CAPEX Controllist · Procurement CAPEX Tracking' + (res.withSchedule ? ' · Finance CAPEX Schedule' : '')) }], { size: 8, color: '7F7F7F', valign: 'middle' });
    text(9.4, 7.31, R - 9.4, 0.17, meta.updated ? [{ text: 'Last updated: ', bold: true }, { text: meta.updated }] : '', { size: 8, color: '7F7F7F', align: 'right', valign: 'middle' });
    return P;
  }

  // ---------- Capex Schedule (MASTER 2026): CAPEX 2025 & before ----------
  // Previous-year schedule sheets, e.g. "A005-14-1 PS 2025".
  const PREV_SHEET = /\bps (20\d\d)$/;
  function parseSchedule(XLSX, wb) {
    const name = wb.SheetNames.find(n => /^master 20\d\d$/.test(norm(n)));
    if (!name && wb.SheetNames.some(n => norm(n) === 'summary')) return parseStatusReport(XLSX, wb);
    if (!name) throw new Error('Sheet "MASTER 2026" tidak dijumpai dalam Capex Schedule.');
    const main = parseScheduleSheet(XLSX, wb.Sheets[name], name);
    const prev = [];
    wb.SheetNames.filter(n => PREV_SHEET.test(norm(n)) && wb.Sheets[n]).forEach(n => {
      try { prev.push({ sheet: n, year: +norm(n).match(PREV_SHEET)[1], rows: parseScheduleSheet(XLSX, wb.Sheets[n], n).rows }); } catch (e) { /* skip unreadable sheet */ }
    });
    return { rows: main.rows, asAt: main.asAt, sheet: name, prev };
  }
  function parseScheduleSheet(XLSX, ws, name) {
    const ref = XLSX.utils.decode_range(ws['!ref']);
    ref.e.c = Math.min(ref.e.c, 45); // sheet has thousands of empty columns
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true, range: ref });
    const hi = findHeader(rows, ['status capex', 'vote no', 'year']);
    if (hi < 0) throw new Error(`Header (STATUS CAPEX / VOTE NO / YEAR) tidak dijumpai dalam ${name}.`);
    const h = rows[hi], h2 = rows[hi + 1] || [], h3 = rows[hi + 2] || [];
    const at = (row, test) => colIndex(row, test);
    const C = {
      status: at(h, x => x === 'status capex'), vote: at(h, x => x === 'vote no'), year: at(h, x => x === 'year'),
      dept: at(h, x => x === 'department'), loc: at(h, x => x === 'location'), pic: at(h, x => x.startsWith('person in')),
      desc: at(h, x => x === 'description'),
      budget: at(h3, x => x.startsWith('budget/')),
      appr: at(h2, x => x === 'approved'), est: at(h2, x => x.startsWith('estimated total')),
      phase: at(h2, x => x === 'phase'), details: at(h2, x => x === 'details'), remarks: at(h2, x => x === 'remarks'),
    };
    if (C.budget < 0) C.budget = C.status - 1;
    // "as at" date: the title ("... AS AT 30 NOVEMBER 2026") first, else the latest dd.mm.yyyy near the header
    // (newer files carry older year-end dates such as 31.12.2022 in the same rows, so the first match is not enough)
    const MON = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
    const dmy = (d, m, y) => `${String(d).padStart(2, '0')}/${String(m).padStart(2, '0')}/${y}`;
    let asAt = '', latest = '', best = 0;
    for (let i = 0; i < hi + 6; i++) (rows[i] || []).forEach(c => {
      const s = String(c == null ? '' : c).trim();
      const t = s.match(/\bas\s+at\s+(\d{1,2})(?:st|nd|rd|th)?\s+([a-z]{3})[a-z]*\.?,?\s+(20\d\d)\b/i);
      if (t && !asAt && MON.includes(t[2].toLowerCase())) asAt = dmy(t[1], MON.indexOf(t[2].toLowerCase()) + 1, t[3]);
      const m = s.match(/^(\d{1,2})[./](\d{1,2})[./](20\d\d)$/);
      if (m && +m[3] * 10000 + +m[2] * 100 + +m[1] > best) { best = +m[3] * 10000 + +m[2] * 100 + +m[1]; latest = dmy(m[1], m[2], m[3]); }
    });
    if (!asAt) asAt = latest;
    const out = [];
    for (let i = hi + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const year = parseInt(r[C.year], 10), status = String(r[C.status] || '').trim(), budget = String(r[C.budget] || '').trim();
      if (!year || !status || !budget) continue; // skips subtotal rows (no budget flag)
      out.push({
        status, budget, year, vote: String(r[C.vote] == null ? '' : r[C.vote]).trim(),
        dept: String(r[C.dept] || '').trim(), title: String(r[C.desc] || '').trim(), pic: String(r[C.pic] || '').trim(),
        appr: num(r[C.appr]), est: num(r[C.est]),
        phase: String(r[C.phase] || '').replace(/^please select$/i, '').trim(), details: String(r[C.details] || '').replace(/^please select$/i, '').trim(),
        remarks: String(r[C.remarks] || '').trim(),
      });
    }
    if (!out.length) throw new Error(`Tiada baris CAPEX dijumpai dalam ${name}.`);
    return { rows: out, asAt };
  }

  // Bahau (NSCI NS) "Capex Status Report", sheet "Summary": one table (CAPEX GENERAL STATUS) then sections of
  // CAPEX closed / deleted in earlier years (no status column). Statuses are mapped to the Perlis Schedule words:
  //   Approved & In Progress → WIP (→ Closed if "Transfer … Done" and WIP balance 0; → For Closure if transfer proposed)
  //   Completed & Closed (COV) → Closed (WIP balance 0) or For Closure · Capitalization in Progress (balance left)
  //   Awaiting Approval → Pending Approval · Deleted / Deferred / To be deleted / Unutilized → Cancelled
  function parseStatusReport(XLSX, wb) {
    const name = wb.SheetNames.find(n => norm(n) === 'summary');
    const ws = wb.Sheets[name];
    const ref = XLSX.utils.decode_range(ws['!ref']); ref.e.c = Math.min(ref.e.c, 45);
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true, range: ref });
    const hi = findHeader(rows, ['vote no', 'year', 'capex general status']);
    if (hi < 0) throw new Error('Header (VOTE NO / YEAR / CAPEX GENERAL STATUS) tidak dijumpai dalam sheet Summary (Capex Status Report).');
    const h = rows[hi], at = test => colIndex(h, test);
    const C = {
      gl: at(x => x === 'gl code'), vote: at(x => x.startsWith('vote no')), year: at(x => x === 'year'), status: at(x => x === 'capex general status'),
      dept: at(x => x === 'department'), loc: at(x => x === 'location'), pic: at(x => x.startsWith('person in')), desc: at(x => x === 'description'),
      appr: at(x => x.startsWith('approved budget')), est: at(x => x.startsWith('estimated total')), wip: at(x => x === 'wip'),
      remarks: at(x => x.startsWith('progress')), ets: at(x => x.startsWith('ets remark')),
    };
    const MON = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
    let asAt = '';
    for (let i = 0; i < hi && !asAt; i++) (rows[i] || []).forEach(c => {
      const t = String(c == null ? '' : c).match(/\bas\s+at\s+(\d{1,2})(?:st|nd|rd|th)?\s+([a-z]{3})[a-z]*\.?,?\s+(20\d\d)\b/i);
      if (t && !asAt && MON.includes(t[2].toLowerCase())) asAt = `${t[1].padStart(2, '0')}/${String(MON.indexOf(t[2].toLowerCase()) + 1).padStart(2, '0')}/${t[3]}`;
    });
    const main = [], prev = [];
    let sec = null; // null = main table; else {sheet, year, status}
    for (let i = hi + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const txt = r.filter(c => typeof c === 'string').join(' ').trim();
      if (/grand total/i.test(txt) && !sec) { sec = { done: true }; continue; }
      const sm = txt.match(/^project (completed|deleted)[^-–]*[-–]\s*(?:([a-z]{3})'?(\d\d)|(20\d\d))\s*$/i);
      if (sm && !r[C.year]) {
        const year = sm[4] ? +sm[4] : 2000 + +sm[3];
        sec = { sheet: `${/completed/i.test(sm[1]) ? 'Closed' : 'Deleted'} ${sm[4] || `${sm[2]}'${sm[3]}`}`, year, status: /completed/i.test(sm[1]) ? 'Closed' : 'Cancelled', rows: [] };
        prev.push(sec); continue;
      }
      if (sec && sec.done) continue;
      // earlier-year sections have no status column: columns after YEAR move one to the left
      const sh = sec ? (k => (C[k] > C.status ? C[k] - 1 : C[k])) : (k => C[k]);
      const g = k => (C[k] >= 0 ? r[sh(k)] : null);
      const year = parseInt(g('year'), 10), title = String(g('desc') || '').trim();
      if (!year || !title) continue;
      const raw = sec ? sec.status : String(g('status') || '').trim();
      if (!raw) continue;
      const gl = String(g('gl') == null ? '' : g('gl')).trim(), rowNo = String(g('vote') == null ? '' : g('vote')).trim();
      const vote = gl ? rowNo : ''; // without GL code the column holds a row no., not a vote
      // Row colour = budget flag (matches the Control List): green 66FF99 = Budgeted, pink FF99CC = Unbudgeted
      const cell = ws[XLSX.utils.encode_cell({ r: ref.s.r + i, c: ref.s.c + sh('vote') })], fg = String((cell && cell.s && cell.s.fgColor && cell.s.fgColor.rgb) || '').toUpperCase().slice(-6);
      const colour = fg === '66FF99' ? 'Budgeted' : fg === 'FF99CC' ? 'Unbudgeted (pink row)' : '';
      const wip = num(g('wip')), rem = [g('remarks'), g('ets')].filter(Boolean).map(x => String(x).trim()).join(' · ');
      let status, details = sec ? '' : raw;
      const st = norm(raw), done = /transfer\b[^·]*\bdone/i.test(rem), propose = /transfer\b[^·]*\bpropos/i.test(rem);
      if (sec) status = sec.status;
      else if (st.startsWith('completed')) { if (wip > 0.5) { status = 'For Closure'; details = 'Capitalization in Progress (' + raw + ')'; } else status = 'Closed'; }
      else if (st.startsWith('approved')) {
        if (done && wip <= 0.5) status = 'Closed';
        else if (done || propose) { status = 'For Closure'; details = 'Capitalization in Progress (' + raw + ')'; }
        else status = 'WIP';
      } else if (st.startsWith('awaiting')) status = 'Pending Approval';
      else if (/delet|defer|unutili|cancel/.test(st)) status = 'Cancelled';
      else status = raw;
      const row = {
        status, details, rawStatus: raw, budget: /^0+$/.test(vote) ? 'Unbudgeted (Capex General)' : colour, year, vote, rowNo: gl ? '' : rowNo,
        dept: String(g('dept') || '').trim(), title, pic: String(g('pic') || '').trim(),
        appr: num(g('appr')), est: num(g('est')), wip, phase: '', remarks: rem,
      };
      (sec ? sec.rows : main).push(row);
    }
    if (!main.length) throw new Error('Tiada baris CAPEX dijumpai dalam sheet Summary (Capex Status Report).');
    if (!main.some(r => r.budget && !/^0+$/.test(r.vote))) throw new Error('Warna baris (hijau = Budgeted, pink = Unbudgeted) tidak dapat dibaca daripada sheet Summary — muat semula dengan cellStyles.');
    return { rows: main, asAt, sheet: 'Summary', prev: prev.filter(p => p.rows.length).map(p => ({ sheet: p.sheet, year: p.year, rows: p.rows })), format: 'statusReport' };
  }

  // Open CAPEX categories (status WIP / For Closure, split by DETAILS). Value = column Q (E).
  const LSTAT = [
    { key: 'capit', name: 'Capitalizing', short: 'Capitalizing', owner: 'FINANCE', action: 'Can capitalize now', color: '6CC070', txt: '2E7D32', light: 'EAF6EA', desc: 'COV received — Finance to capitalize' },
    { key: 'waitcov', name: 'Waiting COV', short: 'Waiting COV', owner: 'USER', action: 'Submit COV to Finance', color: 'F5C26B', txt: 'B7791F', light: 'FEF5E4', desc: 'For Closure, COV not yet received from user' },
    { key: 'wip', name: 'WIP', short: 'WIP', owner: 'PROJECT', action: 'Still in execution (WIP)', color: 'E57373', txt: 'C62828', light: 'FDECEC', desc: 'Project not yet completed' },
  ];
  function statKey(r) {
    const st = norm(r.status), d = norm(r.details);
    if (st === 'wip') return 'wip';
    if (!st.startsWith('for closure')) return null; // Closed / Cancelled / others are out of scope
    return d.startsWith('capitali') ? 'capit' : 'waitcov';
  }

  function analyzeLegacy(rows, opt) {
    opt = Object.assign({ cutoff: 2025, lists: null, budgetedOnly: false, extraVotes: [], tracker: null, prior: null, entity: '' }, opt || {});
    // Bahau: budget label of older votes from the Control List sheet "AOP 20xx CAPEX" (vote + year first, then vote)
    const aop = {};
    (opt.prior || []).forEach(p => {
      if (!p.budget || !hasVote(p.vote) || (opt.entity && norm(p.entity) !== norm(opt.entity))) return;
      aop[norm(p.vote) + '|' + p.year] = p.budget;
      const k = norm(p.vote); aop[k] = aop[k] === undefined || aop[k] === p.budget ? p.budget : null; // null = differs by year
    });
    const aopOf = r => aop[norm(r.vote) + '|' + r.year] || aop[norm(r.vote)] || '';
    const cut = opt.cutoff, first = cut - 3;
    const excluded = [], items = [], other = { closed: 0, cancelled: 0, cVotes: [], unbudgeted: [], special: [], budgetDiff: [], notInList: [] };
    const cl = {}, listYears = Object.keys(opt.lists || {}).map(Number).filter(y => y && y <= cut);
    listYears.sort((a, b) => a - b).forEach(fy => opt.lists[fy].forEach(x => { if (hasVote(x.vote)) cl[norm(x.vote)] = Object.assign({ fy }, x); }));
    const extra = new Set((opt.extraVotes || []).map(norm));
    const trk = {};
    (opt.tracker || []).forEach(t => { if (hasVote(t.vote)) (trk[norm(t.vote)] = trk[norm(t.vote)] || []).push(t); });
    rows.forEach(r => {
      if (r.year > cut) return;
      if (!hasVote(r.vote) && r.rowNo) return; // Bahau: row no. without vote (never approved)
      if (/^c/i.test(r.vote)) { other.cVotes.push(r.vote); return; } // C-series = 2026 votes
      const k = statKey(r);
      if (opt.budgetedOnly) {
        const c = cl[norm(r.vote)], a = c ? '' : aopOf(r), b = c ? c.budget : a || r.budget || 'Budgeted';
        const why = c && c.special ? 'special' : (!/^budgeted/i.test(b) && !extra.has(norm(r.vote))) ? 'unbudgeted' : '';
        const cb = c ? c.budget : a;
        if (k && cb && r.budget && /^budgeted/i.test(cb) !== /^budgeted/i.test(r.budget)) other.budgetDiff.push(Object.assign({}, r, { ctrlBudget: cb, ctrlSrc: c ? `Control List FY${c.fy}` : 'Control List AOP sheet' }));
        if (why) { if (k) other[why].push(Object.assign({}, r, { value: r.est, budgetUsed: b, budgetSrc: c ? `Control List FY${c.fy}` : a ? 'Control List AOP sheet' : r.budget ? 'Schedule' : 'tiada label — dianggap Budgeted' })); return; }
        if (k && !c && listYears.includes(r.year)) other.notInList.push(r);
      } else if (k && cl[norm(r.vote)] && cl[norm(r.vote)].special) { other.special.push(Object.assign({}, r, { value: r.est })); }
      if (!k) { const st = norm(r.status); if (st === 'closed') other.closed++; else if (st.startsWith('cancel')) other.cancelled++; return; }
      const t = trk[norm(r.vote)] || [];
      const it = Object.assign({}, r, { skey: k, value: r.est, tracker: t.map(x => (x.po ? 'PO issued' : x.remarks || 'no PO') + (x.deferred ? ` (${x.section || 'deferred'})` : '')).join('; '), trackerDeferred: t.some(x => x.deferred) });
      if (it.value < 0) { excluded.push(it); return; }
      it.bucket = r.year < first ? `≤${first - 1}` : String(r.year);
      items.push(it);
    });
    const bucketNames = [`≤${first - 1}`].concat([0, 1, 2, 3].map(k => String(first + k)));
    const sum = (list, f) => list.reduce((a, b) => a + f(b), 0);
    const summarize = list => {
      const counts = {}, val = {};
      LSTAT.forEach(s => { const l = list.filter(i => i.skey === s.key); counts[s.key] = l.length; val[s.key] = sum(l, i => i.value); });
      const V = sum(list, i => i.value);
      return { count: list.length, counts, valBy: val, value: V, ready: val.capit, notReady: V - val.capit };
    };
    const buckets = bucketNames.map(b => Object.assign({ name: b, items: items.filter(i => i.bucket === b) }, summarize(items.filter(i => i.bucket === b))));
    const total = summarize(items);
    return { items, buckets, total, excluded, other, cutoff: cut, statuses: LSTAT, budgetedOnly: !!opt.budgetedOnly, listYears,
      withTracker: !!(opt.tracker && opt.tracker.length), trackerDeferred: items.filter(i => i.trackerDeferred) };
  }

  function layoutLegacy(res, meta) {
    meta = Object.assign({ title: `CAPEX ${res.cutoff} & Before — BK Plant`, prepared: 'Prepared for MORPH 8 2026', updated: '' }, meta || {});
    const P = [];
    const rect = (x, y, w, h, o) => P.push(Object.assign({ t: 'rect', x, y, w, h }, o));
    const text = (x, y, w, h, runs, o) => P.push(Object.assign({ t: 'text', x, y, w, h, runs: typeof runs === 'string' ? [{ text: runs }] : runs }, o));
    const line = (x1, y1, x2, y2, o) => P.push(Object.assign({ t: 'line', x1, y1, x2, y2 }, o));
    const pct = v => Math.round(v * 100) + '%';
    const T = res.total, c = T.counts, V = T.valBy;
    const share = v => (T.value ? v / T.value : 0);
    const S = Object.fromEntries(LSTAT.map(s => [s.key, s]));
    const nowY = res.cutoff + 1;

    text(0.4, 0.22, 12.5, 0.55, meta.title, { size: 26, bold: true, color: COL.navy });
    text(0.4, 0.78, 12.5, 0.3, [
      { text: `${fmtRM(T.notReady)} not yet closed`, bold: true }, { text: ` (${c.waitcov + c.wip} CAPEX): ` },
      { text: `${fmtRM(V.waitcov)} waiting COV`, bold: true }, { text: ', ' },
      { text: `${fmtRM(V.wip)} still WIP`, bold: true }, { text: '.' },
    ], { size: 11, color: COL.text });

    rect(0.4, 1.2, 12.53, 0.36, { fill: COL.navy });
    rect(0.48, 1.25, 0.26, 0.26, { fill: 'FFFFFF' });
    text(0.48, 1.25, 0.26, 0.26, '2', { size: 10, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
    text(0.85, 1.2, 8.5, 0.36, `${res.budgetedOnly ? 'BUDGETED ' : ''}CAPEX ≤${res.cutoff} NOT YET CLOSED — Spent to date, RM`, { size: 12, bold: true, color: 'FFFFFF', valign: 'middle' });
    text(9.4, 1.2, 3.45, 0.36, meta.prepared, { size: 9, italic: true, color: 'FFFFFF', align: 'right', valign: 'middle' });

    // KPI tiles: who needs to act
    const ky = 1.72, kh = 1.22, kx0 = 0.4, kgap = 0.14, kw = (10.55 - kx0 - kgap * 2) / 3;
    LSTAT.forEach((s, i) => {
      const x = kx0 + i * (kw + kgap);
      rect(x, ky, kw, kh, { fill: s.light, line: s.color, lineW: 1 });
      rect(x, ky, 0.09, kh, { fill: s.color });
      text(x + 0.25, ky + 0.08, kw - 0.35, 0.22, [{ text: s.owner, bold: true }, { text: `  ·  ${s.action}`, bold: false }], { size: 11, color: s.txt });
      text(x + 0.25, ky + 0.32, kw - 0.35, 0.5, fmtRM(V[s.key]), { size: 30, bold: true, color: s.txt, valign: 'middle' });
      text(x + 0.25, ky + 0.84, kw - 0.35, 0.18, `${c[s.key]} CAPEX · ${pct(share(V[s.key]))} of total`, { size: 10.5, bold: true, color: COL.navy });
      text(x + 0.25, ky + 1.01, kw - 0.35, 0.16, s.desc, { size: 9, color: '595959' });
    });
    // Total tile
    const tx = 10.75, tw = 2.18;
    rect(tx, ky, tw, kh, { fill: COL.navy });
    text(tx + 0.12, ky + 0.08, tw - 0.24, 0.22, 'CANNOT CAPITALIZE YET', { size: 11, bold: true, color: 'D9E1F2' });
    text(tx + 0.12, ky + 0.32, tw - 0.24, 0.5, fmtRM(T.notReady), { size: 26, bold: true, color: 'FFFFFF', valign: 'middle' });
    text(tx + 0.12, ky + 0.84, tw - 0.24, 0.18, `Waiting COV + WIP · ${c.waitcov + c.wip} CAPEX`, { size: 10.5, bold: true, color: 'FFFFFF' });
    text(tx + 0.12, ky + 1.01, tw - 0.24, 0.16, `Total open incl. Finance: ${fmtRM(T.value)}`, { size: 9, color: 'D9E1F2' });

    // Horizontal stacked bars by vote year
    const gy = 3.12;
    text(0.4, gy, 6, 0.26, 'Spent to date by vote year (RM)', { size: 11, bold: true, color: COL.navy, valign: 'middle' });
    let lx = 3.75;
    LSTAT.forEach(s => {
      rect(lx, gy + 0.06, 0.15, 0.15, { fill: s.color, radius: 0.03 });
      const lab = s.key === 'wip' ? 'WIP (Project)' : s.key === 'waitcov' ? 'Waiting COV (User)' : 'Capitalizing (Finance)';
      text(lx + 0.2, gy, 1.7, 0.26, lab, { size: 8.5, color: COL.text, valign: 'middle' });
      lx += s.key === 'capit' ? 1.75 : 1.6;
    });
    const labX = 0.4, labW = 1.05, barX = 1.5, barMax = 6.5, rowY0 = 3.5, rowH = 0.64, bh = 0.42;
    const maxV = Math.max(1, ...res.buckets.map(b => b.value));
    line(barX, rowY0 - 0.05, barX, rowY0 + rowH * res.buckets.length - 0.12, { color: '7F7F7F', w: 1 });
    res.buckets.forEach((b, i) => {
      const y = rowY0 + i * rowH, by = y + (rowH - bh) / 2 - 0.06;
      const age = b.name.startsWith('≤') ? `${nowY - parseInt(b.name.slice(1), 10)}+ yrs` : `${nowY - parseInt(b.name, 10)} yr${nowY - parseInt(b.name, 10) > 1 ? 's' : ''}`;
      text(labX, by, labW, bh * 0.6, `Year ${b.name}`, { size: 12, bold: true, color: COL.navy, align: 'right', valign: 'middle' });
      text(labX, by + bh * 0.55, labW, bh * 0.45, `${b.count} CAPEX · ${age}`, { size: 9, color: '7F7F7F', align: 'right', valign: 'middle' });
      let x = barX + 0.02;
      LSTAT.forEach(s => {
        const v = b.valBy[s.key]; if (!v) return;
        const w = (v / maxV) * barMax;
        rect(x, by, Math.max(w, 0.02), bh, { fill: s.color, line: 'FFFFFF', lineW: 0.75 });
        if (w >= 0.72) text(x, by, w, bh, fmtRM(v), { size: 12, bold: true, color: s.key === 'waitcov' ? '5A3E00' : 'FFFFFF', align: 'center', valign: 'middle' });
        x += w;
      });
      text(x + 0.08, by, 1.3, bh, fmtRM(b.value), { size: 12, bold: true, color: COL.navy, valign: 'middle' });
    });

    // Top 5 Waiting COV (user action)
    const py = 3.12, ph = 3.78, K = 5;
    const top = res.items.filter(i => i.skey === 'waitcov').sort((a, b) => b.value - a.value).slice(0, K);
    const topSum = top.reduce((a, b) => a + b.value, 0);
    rect(tx - 1.5, py, tw + 1.5, ph, { fill: 'FFFFFF', line: 'F3D59A', lineW: 1 });
    rect(tx - 1.5, py, tw + 1.5, 0.5, { fill: 'F5C26B' });
    text(tx - 1.38, py + 0.04, tw + 1.26, 0.24, `TOP ${K} WAITING COV — USER TO ACT`, { size: 13, bold: true, color: '5A3E00' });
    text(tx - 1.38, py + 0.26, tw + 1.26, 0.2, `${fmtRM(topSum)} of ${fmtRM(V.waitcov)} (${pct(V.waitcov ? topSum / V.waitcov : 0)}) waiting COV`, { size: 9, color: '5A3E00' });
    const ih = (ph - 0.58) / K;
    top.forEach((it, k) => {
      const iy = py + 0.58 + k * ih, px = tx - 1.38, pw = tw + 1.26;
      text(px, iy, 2.2, 0.2, `${it.vote} · Year ${it.year}`, { size: 13, bold: true, color: '2F5597' });
      text(px + 2.2, iy, pw - 2.2, 0.2, fmtRM(it.value), { size: 13, bold: true, color: 'B7791F', align: 'right' });
      text(px, iy + 0.21, pw, 0.18, it.title.length > 52 ? it.title.slice(0, 50).trim() + '…' : it.title, { size: 9, color: COL.text });
      text(px, iy + 0.39, pw, 0.16, [it.dept, it.pic].filter(Boolean).join(' · ') || '—', { size: 9, color: '7F7F7F' });
      if (k < top.length - 1) line(px, iy + ih - 0.04, px + pw, iy + ih - 0.04, { color: 'F1E6CC', w: 0.75 });
    });

    const o = res.other, ub = o.unbudgeted, ubV = ub.reduce((a, b) => a + b.value, 0), gen = ub.find(i => !hasVote(i.vote));
    const yrs = res.listYears.length ? `FY${res.listYears[0]}${res.listYears.length > 1 ? '–FY' + res.listYears[res.listYears.length - 1] : ''}` : '';
    const f1 = `Source: ${meta.schedSrc || 'Finance NSCIPS CAPEX Schedule (MASTER 2026)'}${yrs ? `, cross-checked with Capex Control List ${yrs}` : ''}${res.withTracker ? ' and Procurement CAPEX Tracker' : ''} · Value = Estimated Total Spent to Date (${meta.estCol || 'col. Q'})`;
    const f2 = res.budgetedOnly
      ? `Budgeted CAPEX only (budget flag from Control List${yrs ? ` ${yrs}` : ''}; ${meta.noBudgetFlag ? 'older votes taken as Budgeted — no flag in Status Report' : (meta.budgetFrom || 'Schedule') + ' for older votes'}) · Not shown: ${ub.length} unbudgeted open CAPEX (${fmtRM(ubV)}${gen ? `, incl. ${gen.vote} ${gen.title} ${fmtRM(gen.value)}` : ''})${o.special.length ? `, ${o.special.length} Special Projects` : ''}, C-series votes, ${o.closed} Closed & ${o.cancelled} Cancelled`
      : `Excludes C-series votes, ${o.closed} Closed & ${o.cancelled} Cancelled`;
    const f3 = [o.notInList.length ? `${o.notInList.map(i => i.vote).join(', ')} shown under vote year as per Schedule (not in Control List)` : '',
      res.withTracker ? (res.trackerDeferred.length ? `Deferred in Procurement Tracker: ${res.trackerDeferred.map(i => i.vote).join(', ')}` : `Procurement Tracker: none of these CAPEX deferred / postponed`) : ''].filter(Boolean).join(' · ');
    text(0.4, 6.86, 8.8, 0.5, [f1, f2, f3].filter(Boolean).join('\n'), { size: 7, color: COL.grey });
    text(9.4, 7.0, 3.53, 0.2, meta.updated ? `Data as at: ${meta.updated}` : '', { size: 7, color: COL.grey, align: 'right' });
    return P;
  }

  // ---------- D(iii): CAPEX movement by vote year (approved budget) ----------
  const MSTAT = [
    { key: 'closed', name: 'Capitalised', status: 'Closed', color: '6CC070', txt: '2E7D32', light: 'EAF6EA' },
    { key: 'closure', name: 'Waiting to capitalise', status: 'For Closure', color: 'F5C26B', txt: 'B7791F', light: 'FEF5E4' },
    { key: 'wip', name: 'WIP', status: 'WIP / Pending Approval', color: 'E57373', txt: 'C62828', light: 'FDECEC' },
    { key: 'cancel', name: 'Cancel / Defer', status: 'Cancelled / KIV / Defer', color: 'ADB9CA', txt: '5B6B80', light: 'EEF2F7' },
  ];
  function mKey(status) {
    const st = norm(status);
    if (st === 'closed') return 'closed';
    if (st.startsWith('for closure')) return 'closure';
    if (st === 'wip' || st.startsWith('pending approval')) return 'wip';
    if (st.startsWith('cancel') || st.startsWith('defer') || st.startsWith('postpone')) return 'cancel';
    return null;
  }
  const hasVote = v => { const x = String(v || '').trim(); return !!x && !/^0+$/.test(x); };

  // COO view: CAPEX with vote no. per FY from the Control Lists (entity sheet), status from the Finance
  // Schedule (MASTER + previous-year sheets), deferrals from the Project Tracker. Value = MP amount.
  function movementFromLists(schedRows, opt) {
    const fys = Object.keys(opt.lists).map(Number).filter(Boolean).sort((a, b) => a - b).slice(-opt.years);
    const from = fys[0], to = fys[fys.length - 1];
    const sched = {};
    (opt.prev || []).slice().sort((a, b) => a.year - b.year).forEach(p => p.rows.forEach(r => { if (hasVote(r.vote)) sched[norm(r.vote)] = Object.assign({ sheet: p.sheet }, r); }));
    schedRows.forEach(r => { if (hasVote(r.vote)) sched[norm(r.vote)] = Object.assign({ sheet: opt.schedSheet || 'MASTER' }, r); });
    const defer = {}, poVotes = new Set();
    (opt.tracker || []).forEach(t => { if (t.deferred && hasVote(t.vote)) defer[norm(t.vote)] = t; if (t.po && hasVote(t.vote)) poVotes.add(norm(t.vote)); });
    const items = [], notes = { rejected: [], special: [], unbudgeted: [], notApproved: [], noVote: [], assumed: [], deferred: [], clCancelled: [] }, seen = new Set();
    const extra = new Set((opt.extraVotes || []).map(norm));
    fys.forEach(fy => {
      // one entry per vote (a vote can be split over several rows)
      const byVote = {}, rows = [];
      opt.lists[fy].forEach(r0 => {
        const r = Object.assign({}, r0), k = norm(r.vote);
        if (hasVote(r.vote) && byVote[k]) { byVote[k].mp += r.mp; byVote[k].appr += r.appr; return; }
        if (hasVote(r.vote)) byVote[k] = r;
        rows.push(r);
      });
      // approved rows without vote no.: match a Schedule vote of the same year by title / amount
      const taken = new Set(rows.map(r => norm(r.vote)).filter(Boolean));
      rows.forEach(r => {
        if (hasVote(r.vote) || !/^approved/i.test(r.mpStatus)) return;
        let best = null, bs = 0;
        Object.values(sched).forEach(s => {
          if (s.year !== fy || taken.has(norm(s.vote))) return;
          const sc = overlap(tokens(r.title), tokens(s.title)).score + (r.mp && Math.abs(s.appr - r.mp) < 1 ? 0.5 : 0);
          if (sc > bs) { bs = sc; best = s; }
        });
        if (best && bs >= 0.6) { r.vote = best.vote; r.voteFrom = 'Schedule'; taken.add(norm(best.vote)); }
      });
      rows.forEach(r => {
        const st = norm(r.mpStatus), s = hasVote(r.vote) ? sched[norm(r.vote)] : null, x = Object.assign({ year: fy }, r);
        if (!hasVote(r.vote)) { notes.noVote.push(x); return; }
        seen.add(norm(r.vote));
        if (r.special) { notes.special.push(Object.assign(x, { value: r.mp || r.appr || (s ? s.appr : 0) })); return; }
        if (opt.budgetedOnly && !/^budgeted/i.test(r.budget) && !extra.has(norm(r.vote))) { notes.unbudgeted.push(Object.assign(x, { value: r.mp || r.appr || (s ? s.appr : 0) })); return; }
        let k, src;
        const d = defer[norm(r.vote)];
        // Never approved (rejected, or MP not approved and never opened in the Schedule) → Cancel / Defer
        if (st === 'rejected') { k = 'cancel'; src = 'Control List: MP Rejected'; notes.rejected.push(x); }
        else if (!s && !/^(approved|cancel)/.test(st)) { k = 'cancel'; src = `Control List: MP ${r.mpStatus || '-'}, tiada dalam Schedule`; notes.notApproved.push(x); }
        else if (d) { k = 'cancel'; src = `Tracker: ${d.section}`; notes.deferred.push(x); }
        else if (s) { k = mKey(s.status); src = `${s.sheet}: ${s.status}`; }
        else if (st.startsWith('cancel')) { k = 'cancel'; src = 'Control List: Cancelled'; notes.clCancelled.push(x); }
        else { k = 'closed'; src = `Tiada dalam Schedule — dianggap Closed dalam ${fy}`; notes.assumed.push(x); }
        if (!k) { notes.notApproved.push(x); return; }
        items.push({
          vote: r.vote, year: fy, bucket: String(fy), title: r.title || (s ? s.title : ''), dept: r.dept || (s ? s.dept : ''), budget: r.budget,
          status: s ? s.status : `Control List: ${r.mpStatus}`, details: s ? s.details : '', srcSheet: src, mkey: k,
          value: r.mp || r.appr || (s ? s.appr : 0), schedValue: s ? s.appr : null, voteFrom: r.voteFrom || '', po: poVotes.has(norm(r.vote)),
          neverApproved: k === 'cancel' && (st === 'rejected' || (!s && !/^approved/.test(st)) || (/^(cancel|prepared)/.test(st) && !r.appr)),
        });
      });
    });
    // Cancelled / rejected CAPEX raised again in a later year (similar title) — shows the movement.
    items.forEach(i => {
      if (i.mkey !== 'cancel') return;
      const ti = tokens(i.title);
      const later = items.find(j => j.year > i.year && j !== i && (() => { const o = overlap(ti, tokens(j.title)); return o.n >= 2 && o.score >= 0.6; })());
      if (later) i.reraised = `${later.vote} (${later.year})`;
    });
    const diffs = items.filter(i => i.schedValue != null && Math.abs(i.value - i.schedValue) > 1000).map(i => ({ vote: i.vote, title: i.title, sched: i.schedValue, ctrl: i.value }));
    const schedOnly = Object.values(sched).filter(s => s.year >= from && s.year <= to && !seen.has(norm(s.vote)) && mKey(s.status));
    const summarize = list => {
      const counts = {}, val = {};
      MSTAT.forEach(s => { const l = list.filter(i => i.mkey === s.key); counts[s.key] = l.length; val[s.key] = l.reduce((a, b) => a + b.value, 0); });
      return { count: list.length, counts, valBy: val, value: list.reduce((a, b) => a + b.value, 0) };
    };
    const buckets = fys.map(fy => { const l = items.filter(i => i.year === fy); return Object.assign({ name: String(fy), items: l }, summarize(l)); });
    return {
      mode: 'lists', items, buckets, total: summarize(items), from, to, fys, notes, diffs, schedOnly,
      special: notes.special, specialKnown: true, budgetedOnly: !!opt.budgetedOnly, extraVotes: items.filter(i => extra.has(norm(i.vote))).map(i => i.vote),
      reclassified: items.filter(i => extra.has(norm(i.vote)) && !/^budgeted/i.test(i.budget)), prevSheets: (opt.prev || []).map(p => p.sheet), schedSheet: opt.schedSheet || 'MASTER',
      withTracker: !!(opt.tracker && opt.tracker.length), excluded: [], added: [], statuses: MSTAT,
    };
  }

  // rows = MASTER sheet (latest status). opt.prev = previous-year schedule sheets [{sheet, rows}] for CAPEX
  // closed/cancelled before the MASTER sheet started. opt.prior = Control List "AOP 2026 CAPEX" rows.
  function analyzeMovement(rows, opt) {
    opt = Object.assign({ to: null, years: 3, prev: [], prior: null, entity: 'NSCI PS', special: null, lists: null, tracker: null, budgetedOnly: false, extraVotes: [] }, opt || {});
    if (opt.lists && Object.keys(opt.lists).length) return movementFromLists(rows, opt);
    const spec = new Set((opt.special || []).map(norm)), special = [];
    const to = opt.to || Math.max(...rows.filter(r => hasVote(r.vote)).map(r => r.year));
    const from = to - opt.years + 1;
    const inRange = y => y >= from && y <= to;
    const items = [], excluded = [], added = [], diffs = [], seen = new Set();
    const push = (r, extra) => {
      const it = Object.assign({}, r, extra, { bucket: String(r.year) });
      items.push(it); seen.add(norm(r.vote)); return it;
    };
    rows.forEach(r => {
      if (!inRange(r.year)) return;
      if (!hasVote(r.vote)) { excluded.push(Object.assign({ why: 'tiada vote no' }, r)); return; }
      const k = mKey(r.status);
      if (!k) { excluded.push(Object.assign({ why: `status "${r.status}"` }, r)); return; }
      if (spec.has(norm(r.vote))) { special.push(Object.assign({ value: r.appr }, r)); seen.add(norm(r.vote)); return; }
      push(r, { mkey: k, value: r.appr, src: 'master' });
    });
    // Previous-year schedules: CAPEX that were closed / cancelled before the MASTER sheet started.
    (opt.prev || []).slice().sort((a, b) => b.year - a.year).forEach(sh => sh.rows.forEach(r => {
      if (!inRange(r.year) || !hasVote(r.vote) || seen.has(norm(r.vote))) return;
      const k = mKey(r.status);
      if (!k) return;
      if (spec.has(norm(r.vote))) { special.push(Object.assign({ value: r.appr }, r)); seen.add(norm(r.vote)); return; }
      added.push(push(r, { mkey: k, value: r.appr, src: 'prev', srcSheet: sh.sheet }));
    }));
    // Control List (AOP sheet): votes not in any schedule sheet; flag value differences.
    if (opt.prior) {
      const byVote = {};
      opt.prior.forEach(p => {
        if (norm(p.entity) !== norm(opt.entity) || !inRange(p.year) || p.year >= to || !hasVote(p.vote) || spec.has(norm(p.vote))) return;
        const k = norm(p.vote);
        if (byVote[k]) byVote[k].mp += p.mp; else byVote[k] = Object.assign({}, p);
      });
      Object.values(byVote).forEach(p => {
        if (seen.has(norm(p.vote))) {
          const it = items.find(i => norm(i.vote) === norm(p.vote));
          if (it && Math.abs(it.value - p.mp) > 1000) diffs.push({ vote: p.vote, title: it.title, sched: it.value, ctrl: p.mp });
          return;
        }
        const defer = /\bkiv\b|defer|differ|postpon|cancel|on hold/i.test(`${p.remarks} ${p.status}`);
        added.push(push({ vote: p.vote, year: p.year, dept: p.dept, title: p.title, status: `Control List: ${p.status || '-'}`, details: p.remarks, appr: p.mp },
          { mkey: defer ? 'cancel' : 'wip', value: p.mp, src: 'control', srcSheet: 'Capex Control List' }));
      });
    }
    const summarize = list => {
      const counts = {}, val = {};
      MSTAT.forEach(s => { const l = list.filter(i => i.mkey === s.key); counts[s.key] = l.length; val[s.key] = l.reduce((a, b) => a + b.value, 0); });
      return { count: list.length, counts, valBy: val, value: list.reduce((a, b) => a + b.value, 0) };
    };
    const buckets = [];
    for (let y = from; y <= to; y++) { const l = items.filter(i => i.year === y); buckets.push(Object.assign({ name: String(y), items: l }, summarize(l))); }
    const prevSheets = (opt.prev || []).map(p => p.sheet);
    return { mode: 'schedule', items, buckets, total: summarize(items), excluded, added, diffs, special, specialKnown: !!opt.special, from, to, prevSheets, withControl: !!opt.prior, statuses: MSTAT };
  }

  // Whole-number % per category that add up to exactly 100 (largest remainder). Non-zero below 0.5% shows "<1%".
  function pctShares(vals) {
    const tot = vals.reduce((a, b) => a + b, 0);
    if (!tot) return vals.map(() => '—');
    const raw = vals.map(v => (v / tot) * 100), base = raw.map(Math.floor);
    let left = 100 - base.reduce((a, b) => a + b, 0);
    raw.map((r, i) => [r - base[i], i]).sort((x, y) => y[0] - x[0]).forEach(([, i]) => { if (left > 0) { base[i]++; left--; } });
    return base.map((p, i) => (vals[i] > 0 && p === 0 ? '<1%' : vals[i] > 0 ? `${p}%` : '—'));
  }

  // D(iii) one-page story: 100% stacked bar per year (status mix), totals on the left, numbers table + key messages below.
  function layoutMovement(res, meta) {
    meta = Object.assign({ title: `CAPEX Movement by Year — BK Plant`, prepared: 'Prepared for MORPH 8 2026', updated: '' }, meta || {});
    const P = [];
    const rect = (x, y, w, h, o) => P.push(Object.assign({ t: 'rect', x, y, w, h }, o));
    const text = (x, y, w, h, runs, o) => P.push(Object.assign({ t: 'text', x, y, w, h, runs: typeof runs === 'string' ? [{ text: runs }] : runs }, o));
    const line = (x1, y1, x2, y2, o) => P.push(Object.assign({ t: 'line', x1, y1, x2, y2 }, o));
    const T = res.total, V = T.valBy, c = T.counts, lists = res.mode === 'lists';
    const valName = lists ? 'MP amount' : 'Approved Budget';
    const scope = `${res.budgetedOnly ? 'budgeted ' : ''}CAPEX with vote no.`;
    const TXT = { closed: 'FFFFFF', closure: '5A3E00', wip: 'FFFFFF', cancel: '2F3B4C' };

    // Header
    text(0.4, 0.22, 12.5, 0.55, meta.title, { size: 26, bold: true, color: COL.navy });
    text(0.4, 0.78, 12.5, 0.3, [
      { text: `${T.count} ${scope} worth ${fmtRM(T.value)}`, bold: true },
      { text: ` (${res.from}–${res.to}${res.specialKnown ? ', excl. Special Projects' : ''}). Each bar = 100% of that year's ${valName}; RM and no. of CAPEX in the table below.` },
    ], { size: 11, color: COL.text });
    rect(0.4, 1.2, 12.53, 0.36, { fill: COL.navy });
    rect(0.48, 1.25, 0.26, 0.26, { fill: 'FFFFFF' });
    text(0.48, 1.25, 0.26, 0.26, '3', { size: 10, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
    text(0.85, 1.2, 8.5, 0.36, `${res.budgetedOnly ? 'BUDGETED ' : ''}CAPEX WITH VOTE NO. ${res.from}–${res.to} — STATUS MIX BY YEAR (% of ${valName})`, { size: 12, bold: true, color: 'FFFFFF', valign: 'middle' });
    text(9.4, 1.2, 3.45, 0.36, meta.prepared, { size: 9, italic: true, color: 'FFFFFF', align: 'right', valign: 'middle' });

    // Legend (lifecycle order)
    let lx = 2.75;
    MSTAT.forEach(s => {
      rect(lx, 1.669, 0.16, 0.16, { fill: s.color, radius: 0.03 });
      text(lx + 0.22, 1.629, 1.9, 0.24, s.name, { size: 9.5, color: COL.text, valign: 'middle' });
      lx += 0.5 + s.name.length * 0.068;
    });

    // Bars
    const bx = 2.75, bw = 10.18, bh = 0.52;
    const rows = res.buckets.map(b => ({ label: b.name, b })).concat([{ label: `${res.from}–${res.to}`, b: T, total: true }]);
    const rowY = i => (i < res.buckets.length ? 2.2 + i * 0.74 : 2.2 + res.buckets.length * 0.74 + 0.16);
    const yTop = 2.12, yBot = rowY(rows.length - 1) + bh + 0.06;
    [0, 25, 50, 75, 100].forEach(p => {
      const x = bx + bw * p / 100;
      if (p > 0 && p < 100) line(x, yTop, x, yBot, { color: 'BFC7D2', w: 0.75, dash: true });
      text(x - 0.3, 1.94, 0.6, 0.16, `${p}%`, { size: 7.5, color: COL.grey, align: 'center' });
    });
    line(0.4, rowY(rows.length - 1) - 0.1, 12.93, rowY(rows.length - 1) - 0.1, { color: '7F7F7F', w: 1 });
    rows.forEach((r, i) => {
      const y = rowY(i), b = r.b;
      text(0.4, y - 0.02, 2.25, 0.32, r.total ? `TOTAL ${r.label}` : r.label, { size: r.total ? 13 : 20, bold: true, color: COL.navy, valign: 'middle' });
      text(0.4, y + 0.3, 2.3, 0.22, [{ text: fmtRM(b.value), bold: true }, { text: ` · ${b.count} CAPEX` }], { size: r.total ? 11 : 12, color: COL.text, valign: 'middle' });
      const vals = MSTAT.map(s => b.valBy[s.key]), pc = pctShares(vals);
      let x = bx;
      rect(bx, y, bw, bh, { fill: 'F2F4F7' });
      MSTAT.forEach((s, k) => {
        const w = b.value ? bw * vals[k] / b.value : 0;
        if (w <= 0) return;
        rect(x, y, Math.max(w, 0.02), bh, { fill: s.color, line: 'FFFFFF', lineW: 1 });
        if (w >= 1.15) {
          text(x, y + 0.03, w, 0.27, pc[k], { size: 14, bold: true, color: TXT[s.key], align: 'center', valign: 'middle' });
          text(x, y + 0.28, w, 0.2, `${fmtRM(vals[k])} (${b.counts[s.key]})`, { size: 14, color: TXT[s.key], align: 'center', valign: 'middle' });
        } else if (w >= 0.42) {
          text(x, y, w, bh, pc[k], { size: 14, bold: true, color: TXT[s.key], align: 'center', valign: 'middle' });
        }
        x += w;
      });
    });

    // Numbers table (every figure, incl. small segments)
    const ty = 5.344, rh = 0.27, cols = [{ k: 'year', w: 1.1, h: 'Year' }, { k: 'total', w: 1.5, h: `Total CAPEX` }].concat(MSTAT.map(s => ({ k: s.key, w: 1.52, h: s.name, s })));
    let cx = 0.4;
    cols.forEach(cl => { cl.x = cx; cx += cl.w; });
    const tw = cx - 0.4;
    rect(0.4, ty, tw, rh, { fill: COL.navy });
    cols.forEach(cl => {
      if (cl.s) rect(cl.x + 0.06, ty + rh / 2 - 0.05, 0.1, 0.1, { fill: cl.s.color, radius: 0.02 });
      text(cl.x + (cl.s ? 0.2 : 0.08), ty, cl.w - (cl.s ? 0.22 : 0.1), rh, cl.h, { size: 10.5, bold: true, color: 'FFFFFF', valign: 'middle' });
    });
    rows.forEach((r, i) => {
      const y = ty + rh * (i + 1), b = r.b, pc = pctShares(MSTAT.map(s => b.valBy[s.key]));
      rect(0.4, y, tw, rh, { fill: r.total ? 'E9EEF6' : (i % 2 ? 'F7F9FC' : 'FFFFFF'), line: 'E3E7ED', lineW: 0.5 });
      cols.forEach(cl => {
        let runs, color = COL.text;
        if (cl.k === 'year') runs = [{ text: r.total ? r.label : r.label, bold: true }];
        else if (cl.k === 'total') runs = [{ text: fmtRM(b.value), bold: true }, { text: ` (${b.count})` }];
        else {
          const n = b.counts[cl.k], k = MSTAT.findIndex(s => s.key === cl.k);
          runs = n ? [{ text: fmtRM(b.valBy[cl.k]), bold: true }, { text: ` (${n}) · ${pc[k]}` }] : [{ text: '—' }];
          color = n ? cl.s.txt : 'A0A0A0';
        }
        text(cl.x + 0.08, y, cl.w - 0.1, rh, runs, { size: 10.5, color: cl.k === 'year' || cl.k === 'total' ? COL.navy : color, valign: 'middle' });
      });
    });

    // Key messages (computed from the same numbers)
    const kx = 0.4 + tw + 0.2, kw = 12.93 - kx, ky = ty, kh = rh * (rows.length + 1);
    rect(kx, ky, kw, kh, { fill: 'FFFFFF', line: 'C9D3E0', lineW: 0.75 });
    rect(kx, ky, 0.06, kh, { fill: COL.navy });
    text(kx + 0.16, ky + 0.04, kw - 0.2, 0.2, 'KEY MESSAGES', { size: 10.5, bold: true, color: COL.navy });
    const capPct = res.buckets.map(b => `${b.name} ${b.valBy.closed ? pctShares(MSTAT.map(s => b.valBy[s.key]))[0] : '0%'}`).join(' · ');
    const never = res.items.filter(i => i.neverApproved);
    const msgs = [
      [{ text: 'Capitalised: ', bold: true }, { text: capPct }],
      [{ text: 'Still open: ', bold: true }, { text: `${fmtRM(V.closure + V.wip)} (${c.closure + c.wip}) = ${fmtRM(V.closure)} waiting to capitalise + ${fmtRM(V.wip)} WIP` }],
      [{ text: 'Cancel / Defer: ', bold: true }, { text: `${fmtRM(V.cancel)} (${c.cancel})` + (never.length ? `, incl. ${fmtRM(never.reduce((a, b) => a + b.value, 0))} never approved` : '') }],
    ];
    msgs.forEach((m, i) => text(kx + 0.16, ky + 0.27 + i * 0.355, kw - 0.24, 0.35, [{ text: '• ' }].concat(m), { size: 10.5, color: COL.text }));

    // Footnote
    if (lists) {
      const sv = res.special.reduce((a, b) => a + b.value, 0);
      const l1 = `CAPEX list: Capex Control List FY${res.from}–FY${res.to} (${meta.entity || 'NSCI PS'}) · Status: ${meta.schedName || 'Finance CAPEX Schedule'} (${[res.schedSheet].concat(meta.prevLabel ? [meta.prevLabel] : res.prevSheets).join(' + ')})${res.withTracker ? ' + Project Tracker (deferred / postponed)' : ''}`;
      const l2 = `Value = MP amount (Control List) · ${res.budgetedOnly ? `Budgeted CAPEX only${res.extraVotes.length ? ` (+ ${res.extraVotes.join(', ')})` : ''}, ` : 'All CAPEX '}with vote no., incl. MPs not approved${res.special.length ? ` · Excl. Special Projects: ${res.special.map(i => i.vote).join(', ')} (${fmtRM(sv)})` : ''}`;
      const S = Object.fromEntries(MSTAT.map(s => [s.key, s.name]));
      const as = res.notes.assumed, asV = as.reduce((a, b) => a + (b.mp || b.appr || 0), 0);
      const l4 = [(res.reclassified || []).map(i => `${i.vote} counted as ${S[i.mkey]} (Schedule ${i.status}${i.po ? ', PO issued' : ''}) although reclassified to unbudgeted in D(i)`).join(' · '),
        as.length ? `${as.map(i => i.vote).join(', ')} (${fmtRM(asV)}) not in Schedule: assumed Capitalised` : ''].filter(Boolean).join(' · ');
      text(0.4, 6.953, 8.9, 0.6, [l1, l2, 'Capitalised = Closed · Waiting = For Closure · WIP incl. Pending Approval · Cancel/Defer = cancelled, rejected, not approved, KIV, deferred or postponed · % rounded to total 100%', l4].filter(Boolean).join('\n'), { size: 7, color: COL.grey });
    } else {
      const src = [(meta.schedName || 'Finance CAPEX Schedule') + ' (' + (meta.schedSheet || 'MASTER ' + res.to)].concat(meta.prevLabel ? [meta.prevLabel] : res.prevSheets).join(' + ') + ')' + (res.withControl ? ' + Capex Control List' : '');
      text(0.4, 6.953, 8.9, 0.5, `Source: ${src}\nValue = Approved Budget (A) · CAPEX with vote no. only\nCapitalised = Closed · Waiting = For Closure · WIP incl. Pending Approval · Cancel/Defer = Cancelled or KIV/Defer · % rounded to total 100%`, { size: 7, color: COL.grey });
    }
    text(9.4, 7.289, 3.53, 0.2, meta.updated ? `Data as at: ${meta.updated}` : '', { size: 7, color: COL.grey, align: 'right' });
    return P;
  }

  // ---------- PPTX ----------
  function toPptx(pptx, prims, meta) {
    pptx.layout = 'LAYOUT_WIDE';
    pptx.title = (meta && meta.title) || 'CAPEX Progress';
    const slide = pptx.addSlide();
    slide.background = { color: 'FFFFFF' };
    const FONT = 'Calibri';
    prims.forEach(p => {
      if (p.t === 'rect') {
        const o = { x: p.x, y: p.y, w: p.w, h: p.h, fill: { color: p.fill || 'FFFFFF' } };
        o.line = p.line && !p.noLine ? { color: p.line, width: p.lineW || 0.75 } : { type: 'none' };
        if (p.radius) { o.rectRadius = p.radius; slide.addShape(pptx.ShapeType.roundRect, o); }
        else slide.addShape(pptx.ShapeType.rect, o);
      } else if (p.t === 'ellipse') {
        slide.addShape(pptx.ShapeType.ellipse, { x: p.x, y: p.y, w: p.w, h: p.h, fill: { color: p.fill }, line: { color: p.line, width: p.lineW } });
      } else if (p.t === 'poly') {
        const points = p.pts.map((pt, i) => ({ x: pt[0], y: pt[1], moveTo: i === 0 })).concat([{ close: true }]);
        slide.addShape(pptx.ShapeType.custGeom, { x: p.x, y: p.y, w: p.w, h: p.h, points, fill: p.fill ? { color: p.fill } : { type: 'none' }, line: p.line ? { color: p.line, width: p.lineW || 0.75 } : { type: 'none' } });
      } else if (p.t === 'line') {
        const x = Math.min(p.x1, p.x2), y = Math.min(p.y1, p.y2);
        slide.addShape(pptx.ShapeType.line, {
          x, y, w: Math.abs(p.x2 - p.x1) || 0.0001, h: Math.abs(p.y2 - p.y1) || 0.0001,
          line: { color: p.color, width: p.w || 1, dashType: p.dot ? 'sysDot' : p.dash ? 'dash' : 'solid', transparency: p.faint ? 30 : 0 },
          flipV: (p.y2 < p.y1) !== (p.x2 < p.x1),
        });
      } else if (p.t === 'text') {
        const runs = p.runs.map(r => ({ text: r.text, options: Object.assign({ bold: r.bold != null ? r.bold : !!p.bold, italic: !!p.italic, color: p.color, fontSize: r.size || p.size, fontFace: p.font || FONT }, p.spacing ? { charSpacing: p.spacing } : {}) }));
        slide.addText(runs, { x: p.x, y: p.y, w: p.w, h: p.h, margin: 0, align: p.align || 'left', valign: p.valign || 'top', fit: p.fit ? 'shrink' : 'none', wrap: p.wrap !== false });
      }
    });
    return slide;
  }

  return { parseWorkbook, assignTrackerVotes, parseStatusReport, parseControl, parseControlPrior, parseEntityList, fyOf, isEntitySheet, parseTracker, parseSchedule, analyze, analyzeLegacy, analyzeMovement, layout, layoutSplit, layoutFlow, layoutLegacy, layoutMovement, toPptx, fmtRM, STAGES, LSTAT, MSTAT, COL };
});
