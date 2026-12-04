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
    const m = String(v == null ? '' : v).trim().toUpperCase().match(/^[A-Z]{0,2}\d{2,4}|^SD$/);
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
    if (names.some(n => n.includes('master capex list'))) return 'control';
    if (names.some(n => n.includes('capex project'))) return 'tracker';
    return null;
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
      const hi = findHeader(rows, ['vote no', 'descriptions', 'po']);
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
      const steps = ['rfa/mp', 'ws', 'rfq/rft', 'tech', 'comm', 'nego/soq', 'award', 'loa', 'po']
        .map(s => colIndex(h, x => x === s));
      let section = '';
      for (let i = hi + 1; i < rows.length; i++) {
        const r = rows[i] || [];
        const vote = cleanVote(r[C.vote]);
        const desc = r[C.desc];
        if (!desc) {
          // Section marker rows, e.g. "PROJECT DIFFER TO 2027", "POSTPONE PROJECT"
          const txt = r.filter(c => typeof c === 'string').join(' ');
          if (/differ|defer|postpone/i.test(txt)) section = txt.trim();
          continue;
        }
        if (!vote && !desc) continue;
        const stepDone = steps.map(ci => ci >= 0 && truthy(r[ci]));
        out.push({
          sheet: name, vote, desc: String(desc).trim(),
          dept: String(r[C.dept] || ''), user: String(r[C.user] || ''), pic: String(r[C.pic] || ''),
          value: num(r[C.value]), po: C.po >= 0 && truthy(r[C.po]),
          stepDone, contractor: String(r[C.contractor] || '').trim(),
          remarks: String(r[C.remarks] || '').trim(), section,
          deferred: !!section || /\b(differ|defer|postpone)/i.test(String(r[C.remarks] || '')),
        });
      }
    });
    if (!out.length) throw new Error('Tiada baris projek dijumpai dalam Project Tracker (header Vote No / Descriptions / PO).');
    return out;
  }

  function parseWorkbook(XLSX, wb) {
    const kind = detectKind(wb);
    if (kind === 'control') return { kind, rows: parseControl(XLSX, wb) };
    if (kind === 'tracker') return { kind, rows: parseTracker(XLSX, wb) };
    if (kind === 'schedule') { const p = parseSchedule(XLSX, wb); return { kind, rows: p.rows, asAt: p.asAt }; }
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
    opt = Object.assign({ entity: 'NSCI PS', extraVotes: ['C114'], completed: [] }, opt || {});
    const extra = new Set(opt.extraVotes.map(v => cleanVote(v)).filter(Boolean));
    const completed = new Set(opt.completed);
    const ent = norm(opt.entity);

    const items = control
      .filter(c => norm(c.entity) === ent)
      .filter(c => (norm(c.budget) === 'budgeted' && !c.special) || extra.has(c.vote))
      .map(c => Object.assign({}, c, {
        value: c.mpAmt || c.aop,
        tokens: tokens(c.title),
        track: [],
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
      const cancelled = norm(i.mpStatus) === 'cancelled';
      const reclass = norm(i.budget).startsWith('unbudgeted');
      const po = i.track.some(t => t.po);
      if (deferred) { i.stage = 'bc'; i.tag = 'Deferred → 2027'; i.tagType = 'deferred'; }
      else if (cancelled) { i.stage = 'bc'; i.tag = 'Cancelled'; i.tagType = 'cancelled'; }
      else if (reclass) { i.stage = 'bc'; i.tag = 'Reclassified → Unbudgeted'; i.tagType = 'reclass'; }
      else if (norm(i.mpStatus) !== 'approved') i.stage = 'mp';
      else if (po) i.stage = completed.has(i.vote) ? 'done' : 'exec';
      else i.stage = 'tender';
      const m = (i.track.map(t => t.section).find(Boolean) || '').match(/20\d\d/);
      if (i.tagType === 'deferred' && m) i.tag = 'Deferred → ' + m[0];
      i.status = i.track.length ? i.track.map(t => t.remarks).filter(Boolean).join('; ') : '(tiada dalam tracker)';
      delete i.tokens;
    });

    const stages = STAGES.map(s => {
      const list = items.filter(i => i.stage === s.key);
      return Object.assign({}, s, { count: list.length, value: list.reduce((a, b) => a + b.value, 0), items: list });
    });
    const by = k => stages.find(s => s.key === k);
    const total = { count: items.length, value: items.reduce((a, b) => a + b.value, 0), aop: items.reduce((a, b) => a + b.aop, 0) };
    const poCount = by('exec').count + by('done').count, poValue = by('exec').value + by('done').value;
    return { items, stages, total, po: { count: poCount, value: poValue }, unmatched,
      notInTracker: items.filter(i => !i.track.length) };
  }

  // ---------- layout (inches) ----------
  const COL = {
    navy: '1F3864', text: '333333', grey: '7F7F7F', line: 'BFBFBF',
    bc: { bar: 'ADB9CA', fill: 'EEF2F7', txt: '5B6B80', border: 'C5CEDB' },
    mp: { bar: 'E57373', fill: 'FDECEC', txt: 'D93B3B', border: 'F2B8B8' },
    tender: { bar: 'F5C26B', fill: 'FEF5E4', txt: 'B7791F', border: 'F3D59A' },
    exec: { bar: '6FA8DC', fill: 'E8F1FB', txt: '2F6EB5', border: 'A9C8EA' },
    done: { bar: '6CC070', fill: 'EAF6EA', txt: '2E7D32', border: 'A8D8AA' },
    tag: { deferred: ['E0B300', 'FFF4C2', '7A6000'], cancelled: ['E05050', 'FDE2E2', 'B02020'], reclass: ['8E6CC0', 'EEE7F8', '5B3A8E'] },
  };

  function layout(res, meta) {
    meta = Object.assign({ title: 'D(i). CAPEX Progress — BK Plant 2026', prepared: 'Prepared for MORPH', updated: '' }, meta || {});
    const P = [];
    const rect = (x, y, w, h, o) => P.push(Object.assign({ t: 'rect', x, y, w, h }, o));
    const text = (x, y, w, h, runs, o) => P.push(Object.assign({ t: 'text', x, y, w, h, runs: typeof runs === 'string' ? [{ text: runs }] : runs }, o));
    const line = (x1, y1, x2, y2, o) => P.push(Object.assign({ t: 'line', x1, y1, x2, y2 }, o));
    const poly = (x, y, w, h, pts, o) => P.push(Object.assign({ t: 'poly', x, y, w, h, pts }, o));
    const S = k => res.stages.find(s => s.key === k);

    // Title + subtitle
    text(0.4, 0.22, 12.5, 0.55, meta.title, { size: 26, bold: true, color: COL.navy });
    text(0.4, 0.78, 12.5, 0.3, [
      { text: `${res.total.count} budgeted CAPEX worth ` }, { text: fmtRM(res.total.value), bold: true },
      { text: ' — ' }, { text: `${res.po.count} have PO Issued`, bold: true }, { text: ` (${fmtRM(res.po.value)}) and ` },
      { text: `${S('tender').count} are in Tender`, bold: true }, { text: ` (${fmtRM(S('tender').value)}).` },
    ], { size: 11, color: COL.text });

    // Section bar
    rect(0.4, 1.2, 12.53, 0.36, { fill: COL.navy });
    rect(0.48, 1.25, 0.26, 0.26, { fill: 'FFFFFF' });
    text(0.48, 1.25, 0.26, 0.26, '1', { size: 10, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
    text(0.85, 1.2, 8, 0.36, 'CAPEX STATUS — CURRENT STAGE (No. of CAPEX)', { size: 12, bold: true, color: 'FFFFFF', valign: 'middle' });
    text(9.4, 1.2, 3.45, 0.36, meta.prepared, { size: 9, italic: true, color: 'FFFFFF', align: 'right', valign: 'middle' });

    // Funnel geometry (shared with chart columns)
    const fx = 0.95, fw = 9.6, n = 5, gap = 0.04, cw = (fw - gap * (n - 1)) / n, tip = 0.16;
    const fy = 5.62, fh = 1.33;
    const colX = i => fx + i * (cw + gap);

    // Waterfall chart
    const base = 5.42, top = 1.95, totalN = Math.max(1, res.total.count);
    const unit = (base - top) / totalN;
    line(0.95, base, 10.55, base, { color: '7F7F7F', w: 1.5 });
    let cum = 0;
    const labels = [];
    res.stages.forEach((s, i) => {
      const c = COL[s.key];
      const bw = cw * 0.58, bx = colX(i) + (cw - bw) / 2;
      const y0 = base - cum * unit, y1 = base - (cum + s.count) * unit;
      if (s.count > 0) rect(bx, Math.min(y1, y0 - 0.04), bw, Math.max(y0 - y1, 0.04), { fill: c.bar });
      else line(bx + bw * 0.15, y0, bx + bw * 0.85, y0, { color: c.bar, w: 1.5, dash: true });
      // connector to next column
      if (i < n - 1) line(bx + bw, y1, colX(i + 1) + (cw - bw) / 2, y1, { color: 'A6A6A6', w: 1, dash: true });
      labels.push({ s, y: y1, barX: bx + bw / 2, barTop: y1 });
      cum += s.count;
    });
    // Label chips on the left axis; keep apart, preserve order (top = last stage)
    const chipH = 0.27, minGap = 0.33;
    const sorted = labels.slice().sort((a, b) => b.y - a.y); // bottom first
    let prev = Infinity;
    sorted.forEach(l => { l.cy = Math.min(l.y, prev - minGap); prev = l.cy; });
    if (sorted.length && sorted[sorted.length - 1].cy < top - 0.1) {
      const shift = top - 0.1 - sorted[sorted.length - 1].cy; sorted.forEach(l => { l.cy += shift; });
    }
    sorted.forEach(l => {
      const c = COL[l.s.key];
      line(0.9, l.cy, l.barX, l.cy, { color: c.bar, w: 0.75, dash: true, faint: true });
      if (Math.abs(l.cy - l.barTop) > 0.01) line(l.barX, l.cy, l.barX, l.barTop, { color: c.bar, w: 0.75, faint: true });
      rect(0.42, l.cy - chipH / 2, 0.48, chipH, { fill: c.bar, radius: 0.06 });
      text(0.42, l.cy - chipH / 2, 0.48, chipH, String(l.s.count), { size: 12, bold: true, color: l.s.key === 'bc' ? '333333' : (l.s.key === 'tender' ? '5A3E00' : 'FFFFFF'), align: 'center', valign: 'middle' });
    });

    // Business case side panel
    const bc = S('bc');
    const px = 10.75, pw = 2.18, py = 1.75, ph = 3.67;
    rect(px, py, pw, ph, { fill: 'FFFFFF', line: 'C9D3E0', lineW: 0.75 });
    rect(px, py, pw, 0.5, { fill: COL.navy });
    text(px + 0.1, py + 0.04, pw - 0.2, 0.24, `BUSINESS CASE (${bc.count})`, { size: 9.5, bold: true, color: 'FFFFFF' });
    text(px + 0.1, py + 0.26, pw - 0.2, 0.2, 'Not proceeding in 2026', { size: 7.5, color: 'D9E1F2' });
    const itemH = Math.min(0.95, (ph - 0.6) / Math.max(1, bc.items.length));
    bc.items.forEach((it, k) => {
      const iy = py + 0.58 + k * itemH;
      const tc = COL.tag[it.tagType] || COL.tag.reclass;
      rect(px + 0.08, iy + 0.04, 0.04, itemH - 0.16, { fill: tc[0] });
      text(px + 0.18, iy + 0.02, 0.9, 0.22, it.vote, { size: 9, bold: true, color: '2F5597' });
      text(px + 1.0, iy + 0.02, pw - 1.08, 0.22, fmtRM(it.value), { size: 9, bold: true, color: COL.navy, align: 'right' });
      text(px + 0.18, iy + 0.25, pw - 0.26, 0.2, it.title, { size: 7, color: COL.text, fit: true });
      const tw = Math.min(pw - 0.3, 0.2 + it.tag.length * 0.055);
      rect(px + 0.18, iy + 0.48, tw, 0.19, { fill: tc[1], radius: 0.09 });
      text(px + 0.18, iy + 0.48, tw, 0.19, it.tag, { size: 7, color: tc[2], align: 'center', valign: 'middle' });
      if (k < bc.items.length - 1) line(px + 0.12, iy + itemH - 0.04, px + pw - 0.12, iy + itemH - 0.04, { color: 'E3E7ED', w: 0.75 });
    });

    // Funnel stage boxes
    res.stages.forEach((s, i) => {
      const c = COL[s.key], x = colX(i);
      const pts = i === 0
        ? [[0, 0], [cw - tip, 0], [cw, fh / 2], [cw - tip, fh], [0, fh]]
        : [[0, 0], [cw - tip, 0], [cw, fh / 2], [cw - tip, fh], [0, fh], [tip, fh / 2]];
      poly(x, fy, cw, fh, pts, { fill: c.fill, line: c.border, lineW: 0.75 });
      text(x, fy + 0.02, cw - tip * 0.4, 0.32, s.name, { size: 14, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
      const pillW = cw * 0.62, pillX = x + (cw - pillW) / 2 - 0.02;
      rect(pillX, fy + 0.38, pillW, 0.17, { fill: 'FFFFFF', line: c.border, lineW: 0.75, radius: 0.085 });
      text(pillX, fy + 0.38, pillW, 0.17, s.owner, { size: 7, color: COL.navy, align: 'center', valign: 'middle' });
      const mid = x + cw * 0.38;
      text(x + 0.1, fy + 0.6, mid - x - 0.1, 0.38, String(s.count), { size: 24, bold: true, color: c.txt, align: 'center', valign: 'middle' });
      text(x + 0.1, fy + 0.95, mid - x - 0.1, 0.12, 'CAPEX', { size: 5.5, color: '595959', align: 'center' });
      line(mid, fy + 0.64, mid, fy + 1.02, { color: c.border, w: 0.75 });
      text(mid + 0.02, fy + 0.62, cw - (mid - x) - tip - 0.02, 0.34, fmtRM(s.value), { size: 13, bold: true, color: c.txt, align: 'center', valign: 'middle' });
      text(mid + 0.02, fy + 0.95, cw - (mid - x) - tip - 0.02, 0.12, 'VALUE', { size: 5.5, color: '595959', align: 'center' });
      const foot = s.key === 'bc' ? s.items.map(it => it.vote).join(' · ') : s.foot;
      text(x + 0.05, fy + 1.1, cw - tip - 0.05, 0.18, foot || '', { size: 7, bold: s.key !== 'bc', color: s.key === 'bc' ? '404040' : c.txt, align: 'center', valign: 'middle' });
      // connector circle
      if (i < n - 1) P.push({ t: 'ellipse', x: x + cw - tip / 2 - 0.08 + 0.02, y: fy + fh / 2 - 0.09, w: 0.16, h: 0.18, fill: 'FFFFFF', line: COL[res.stages[i + 1].key].bar, lineW: 1.25 });
    });

    // Total box
    const tx = 10.75, tw2 = 2.18;
    rect(tx, fy, tw2, fh, { fill: 'EAF0F8', line: '9DB3D3', lineW: 0.75 });
    text(tx, fy + 0.04, tw2, 0.3, 'Total', { size: 14, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
    rect(tx + 0.12, fy + 0.38, tw2 - 0.24, 0.48, { fill: COL.navy, radius: 0.06 });
    text(tx + 0.12, fy + 0.38, tw2 - 0.24, 0.48, fmtRM(res.total.value), { size: 22, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle' });
    line(tx + 0.12, fy + 0.97, tx + tw2 - 0.12, fy + 0.97, { color: 'C9D3E0', w: 0.75 });
    text(tx + 0.12, fy + 1.0, 1.0, 0.25, `${res.total.count} CAPEX`, { size: 9, bold: true, color: COL.navy, valign: 'middle' });
    text(tx + 0.9, fy + 1.0, tw2 - 1.02, 0.25, `AOP ${fmtRM(res.total.aop)}`, { size: 8, color: '595959', align: 'right', valign: 'middle' });

    // Footer
    text(0.95, 7.0, 8, 0.2, 'Data sources: Finance CAPEX Controllist · Procurement CAPEX Tracking', { size: 7, color: COL.grey });
    text(9.4, 7.0, 3.53, 0.2, meta.updated ? `Last updated: ${meta.updated}` : '', { size: 7, color: COL.grey, align: 'right' });
    return P;
  }


  // ---------- Capex Schedule (MASTER 2026): CAPEX 2025 & before ----------
  function parseSchedule(XLSX, wb) {
    const name = wb.SheetNames.find(n => /^master 20\d\d$/.test(norm(n)));
    if (!name) throw new Error('Sheet "MASTER 2026" tidak dijumpai dalam Capex Schedule.');
    const ws = wb.Sheets[name];
    const ref = XLSX.utils.decode_range(ws['!ref']);
    ref.e.c = Math.min(ref.e.c, 45); // sheet has thousands of empty columns
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true, range: ref });
    const hi = findHeader(rows, ['status capex', 'vote no', 'year']);
    if (hi < 0) throw new Error('Header (STATUS CAPEX / VOTE NO / YEAR) tidak dijumpai dalam MASTER 2026.');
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
    // "as at" date, e.g. 31.10.2026 near the header
    let asAt = '';
    for (let i = 0; i < hi + 6 && !asAt; i++) (rows[i] || []).forEach(c => { const m = String(c == null ? '' : c).match(/^(\d{1,2})[./](\d{1,2})[./](20\d\d)$/); if (m && !asAt) asAt = `${m[1].padStart(2, '0')}/${m[2].padStart(2, '0')}/${m[3]}`; });
    const out = [];
    for (let i = hi + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const year = parseInt(r[C.year], 10), status = String(r[C.status] || '').trim(), budget = String(r[C.budget] || '').trim();
      if (!year || !status || !budget) continue; // skips subtotal rows (no budget flag)
      out.push({
        status, budget, year, vote: String(r[C.vote] == null ? '' : r[C.vote]).trim(),
        dept: String(r[C.dept] || '').trim(), title: String(r[C.desc] || '').trim(),
        appr: num(r[C.appr]), est: num(r[C.est]),
        phase: String(r[C.phase] || '').replace(/^please select$/i, '').trim(), details: String(r[C.details] || '').replace(/^please select$/i, '').trim(),
        remarks: String(r[C.remarks] || '').trim(),
      });
    }
    if (!out.length) throw new Error('Tiada baris CAPEX dijumpai dalam MASTER 2026.');
    return { rows: out, asAt };
  }

  // Open CAPEX categories (status WIP / For Closure, split by DETAILS)
  const LSTAT = [
    { key: 'wip', name: 'WIP', short: 'WIP', color: '6FA8DC', txt: '2F6EB5', desc: 'Project still in execution' },
    { key: 'nocov', name: 'For Closure — No COV', short: 'No COV', color: 'E57373', txt: 'C62828', desc: 'User says can close; no COV form to Finance yet' },
    { key: 'waitcov', name: 'For Closure — Waiting COV', short: 'Waiting COV', color: 'F5C26B', txt: 'B7791F', desc: 'Waiting COV from user (incl. GRN / invoice / installation pending)' },
    { key: 'capit', name: 'For Closure — Capitalization', short: 'Capitalizing', color: '6CC070', txt: '2E7D32', desc: 'COV received; Finance capitalizing' },
  ];
  function statKey(r) {
    const st = norm(r.status), d = norm(r.details);
    if (st === 'wip') return 'wip';
    if (!st.startsWith('for closure')) return null; // Closed / Cancelled / others are out of scope
    if (d.startsWith('capitali')) return 'capit';
    if (!d) return 'nocov';
    return 'waitcov'; // COV, Pending COV, GRN/Closing, Invoice Finalization, Pending Installation
  }

  function analyzeLegacy(rows, opt) {
    opt = Object.assign({ cutoff: 2025 }, opt || {});
    const cut = opt.cutoff, first = cut - 3;
    const excluded = [], items = [], other = { closed: 0, cancelled: 0, cVotes: [] };
    rows.forEach(r => {
      if (r.year > cut) return;
      if (/^c/i.test(r.vote)) { other.cVotes.push(r.vote); return; } // C-series = 2026 votes
      const k = statKey(r);
      if (!k) { const st = norm(r.status); if (st === 'closed') other.closed++; else if (st.startsWith('cancel')) other.cancelled++; return; }
      const it = Object.assign({}, r, { skey: k });
      if (it.appr <= 0) { excluded.push(it); return; }
      it.bucket = r.year < first ? `≤${first - 1}` : String(r.year);
      it.pct = it.est / it.appr;
      items.push(it);
    });
    const bucketNames = [`≤${first - 1}`].concat([0, 1, 2, 3].map(k => String(first + k)));
    const sum = (list, f) => list.reduce((a, b) => a + f(b), 0);
    const summarize = list => {
      const counts = {}, appr = {};
      LSTAT.forEach(s => { const l = list.filter(i => i.skey === s.key); counts[s.key] = l.length; appr[s.key] = sum(l, i => i.appr); });
      const A = sum(list, i => i.appr), E = sum(list, i => i.est);
      return { count: list.length, counts, apprBy: appr, appr: A, spent: E, pct: A ? E / A : 0 };
    };
    const buckets = bucketNames.map(b => Object.assign({ name: b, items: items.filter(i => i.bucket === b) }, summarize(items.filter(i => i.bucket === b))));
    const total = summarize(items);
    const wipL = items.filter(i => i.skey === 'wip');
    const wip = { count: wipL.length, appr: sum(wipL, i => i.appr), spent: sum(wipL, i => i.est) };
    wip.pct = wip.appr ? wip.spent / wip.appr : 0;
    const closure = { count: total.count - wip.count, appr: total.appr - wip.appr };
    return { items, buckets, total, wip, closure, excluded, other, cutoff: cut, statuses: LSTAT };
  }

  function layoutLegacy(res, meta) {
    meta = Object.assign({ title: `D(ii). CAPEX ${res.cutoff} & Before — BK Plant`, prepared: 'Prepared for MORPH', updated: '' }, meta || {});
    const P = [];
    const rect = (x, y, w, h, o) => P.push(Object.assign({ t: 'rect', x, y, w, h }, o));
    const text = (x, y, w, h, runs, o) => P.push(Object.assign({ t: 'text', x, y, w, h, runs: typeof runs === 'string' ? [{ text: runs }] : runs }, o));
    const line = (x1, y1, x2, y2, o) => P.push(Object.assign({ t: 'line', x1, y1, x2, y2 }, o));
    const pct = v => Math.round(v * 100) + '%';
    const T = res.total, c = T.counts;

    text(0.4, 0.22, 12.5, 0.55, meta.title, { size: 26, bold: true, color: COL.navy });
    text(0.4, 0.78, 12.5, 0.3, [
      { text: `${T.count} CAPEX from ${res.cutoff} & before not yet closed (${fmtRM(T.appr)}) — ` },
      { text: `${c.wip} WIP`, bold: true }, { text: ` (${pct(res.wip.pct)} spent incl. commitment) and ` },
      { text: `${res.closure.count} For Closure`, bold: true },
      { text: `: ${c.capit} capitalizing, ${c.waitcov} waiting COV, ` }, { text: `${c.nocov} with no COV submitted`, bold: true }, { text: '.' },
    ], { size: 11, color: COL.text });

    rect(0.4, 1.2, 12.53, 0.36, { fill: COL.navy });
    rect(0.48, 1.25, 0.26, 0.26, { fill: 'FFFFFF' });
    text(0.48, 1.25, 0.26, 0.26, '2', { size: 10, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
    text(0.85, 1.2, 8.5, 0.36, `CAPEX ≤${res.cutoff} NOT YET CLOSED — BY VOTE YEAR (No. of CAPEX · Approved Budget)`, { size: 12, bold: true, color: 'FFFFFF', valign: 'middle' });
    text(9.4, 1.2, 3.45, 0.36, meta.prepared, { size: 9, italic: true, color: 'FFFFFF', align: 'right', valign: 'middle' });

    // Legend
    let lx = 0.95;
    LSTAT.forEach(s => {
      rect(lx, 1.74, 0.16, 0.16, { fill: s.color, radius: 0.03 });
      text(lx + 0.22, 1.7, 2.2, 0.24, `${s.name} (${c[s.key]})`, { size: 9, color: COL.text, valign: 'middle' });
      lx += s.key === 'wip' ? 1.0 : 2.45;
    });

    // Stacked bars per vote year
    const fx = 0.95, fw = 9.6, n = res.buckets.length, gap = 0.12, cw = (fw - gap * (n - 1)) / n;
    const colX = i => fx + i * (cw + gap);
    const base = 4.95, top = 2.35, maxN = Math.max(1, ...res.buckets.map(b => b.count));
    const unit = (base - top) / maxN;
    line(0.95, base, 10.55, base, { color: '7F7F7F', w: 1.5 });
    res.buckets.forEach((b, i) => {
      const bw = cw * 0.5, bx = colX(i) + (cw - bw) / 2;
      let y = base, sideY = Infinity;
      LSTAT.forEach(s => {
        const k = b.counts[s.key]; if (!k) return;
        const h = k * unit; y -= h;
        rect(bx, y, bw, h, { fill: s.color, line: 'FFFFFF', lineW: 0.75 });
        const v = fmtRM(b.apprBy[s.key]), tc = s.key === 'waitcov' ? '5A3E00' : 'FFFFFF';
        if (h >= 0.36) {
          text(bx, y, bw, h, [{ text: String(k) }, { text: '\n' + v, bold: false }], { size: 10, bold: true, color: tc, align: 'center', valign: 'middle' });
        } else if (h >= 0.17) {
          text(bx, y, bw, h, [{ text: String(k) }, { text: ' · ' + v, bold: false }], { size: 8, bold: true, color: tc, align: 'center', valign: 'middle' });
        } else {
          // too thin: label beside the bar
          const ly = Math.min(y + h / 2 - 0.08, sideY - 0.17); sideY = ly;
          text(bx + bw + 0.05, ly, cw * 0.45, 0.16, `${k} · ${v}`, { size: 7, bold: true, color: s.txt, valign: 'middle' });
        }
      });
      text(bx - 0.3, y - 0.3, bw + 0.6, 0.26, String(b.count), { size: 13, bold: true, color: COL.navy, align: 'center', valign: 'bottom' });
    });

    // Year cards
    const cy = 5.12, ch = 1.83;
    res.buckets.forEach((b, i) => {
      const x = colX(i);
      rect(x, cy, cw, ch, { fill: 'FFFFFF', line: 'C5CEDB', lineW: 0.75 });
      rect(x, cy, cw, 0.32, { fill: 'EEF2F7', line: 'C5CEDB', lineW: 0.75 });
      text(x, cy, cw, 0.32, `Vote ${b.name}`, { size: 12, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
      const mid = x + cw * 0.36;
      text(x + 0.05, cy + 0.38, mid - x - 0.05, 0.36, String(b.count), { size: 22, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
      text(x + 0.05, cy + 0.73, mid - x - 0.05, 0.12, 'CAPEX', { size: 5.5, color: '595959', align: 'center' });
      line(mid, cy + 0.42, mid, cy + 0.84, { color: 'D5DCE6', w: 0.75 });
      text(mid + 0.02, cy + 0.4, x + cw - mid - 0.06, 0.32, fmtRM(b.appr), { size: 13, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
      text(mid + 0.02, cy + 0.73, x + cw - mid - 0.06, 0.12, 'APPROVED BUDGET', { size: 5.5, color: '595959', align: 'center' });
      text(x + 0.1, cy + 0.93, cw - 0.2, 0.18, [{ text: 'Spent + commit: ' }, { text: b.count ? `${fmtRM(b.spent)} (${pct(b.pct)})` : '—', bold: true }], { size: 7.5, color: COL.text });
      rect(x + 0.1, cy + 1.14, cw - 0.2, 0.09, { fill: 'E6EAF0', radius: 0.045 });
      if (b.pct > 0) rect(x + 0.1, cy + 1.14, Math.max(0.09, (cw - 0.2) * Math.min(1, b.pct)), 0.09, { fill: b.pct >= 0.8 ? '6CC070' : b.pct >= 0.4 ? 'F5C26B' : 'E57373', radius: 0.045 });
      const parts = LSTAT.filter(s => b.counts[s.key]).map(s => `${s.short} ${b.counts[s.key]}`);
      text(x + 0.06, cy + 1.32, cw - 0.12, 0.42, parts.join(' · '), { size: 7, color: '595959', align: 'center', valign: 'middle' });
    });

    // For Closure panel
    const px = 10.75, pw = 2.18, py = 1.75, ph = 3.2;
    rect(px, py, pw, ph, { fill: 'FFFFFF', line: 'C9D3E0', lineW: 0.75 });
    rect(px, py, pw, 0.5, { fill: COL.navy });
    text(px + 0.1, py + 0.04, pw - 0.2, 0.24, `FOR CLOSURE (${res.closure.count})`, { size: 9.5, bold: true, color: 'FFFFFF' });
    text(px + 0.1, py + 0.26, pw - 0.2, 0.2, `${fmtRM(res.closure.appr)} approved · by COV status`, { size: 7.5, color: 'D9E1F2' });
    const fc = LSTAT.filter(s => s.key !== 'wip').slice().reverse(); // capit, waitcov, nocov
    const ih = (ph - 0.6) / fc.length;
    fc.forEach((s, k) => {
      const iy = py + 0.58 + k * ih;
      rect(px + 0.08, iy + 0.04, 0.05, ih - 0.16, { fill: s.color });
      text(px + 0.2, iy + 0.02, 1.25, 0.2, s.short, { size: 9, bold: true, color: s.txt });
      text(px + 1.2, iy, pw - 1.28, 0.3, String(c[s.key]), { size: 18, bold: true, color: s.txt, align: 'right', valign: 'middle' });
      text(px + 0.2, iy + 0.24, 1.2, 0.16, fmtRM(T.apprBy[s.key]), { size: 8, bold: true, color: COL.navy });
      text(px + 0.2, iy + 0.42, pw - 0.28, 0.32, s.desc, { size: 7, color: '595959' });
      if (k < fc.length - 1) line(px + 0.12, iy + ih - 0.04, px + pw - 0.12, iy + ih - 0.04, { color: 'E3E7ED', w: 0.75 });
    });

    // Total box
    const tx = 10.75, tw = 2.18;
    rect(tx, cy, tw, ch, { fill: 'EAF0F8', line: '9DB3D3', lineW: 0.75 });
    text(tx, cy + 0.02, tw, 0.3, `Not closed ≤${res.cutoff}`, { size: 13, bold: true, color: COL.navy, align: 'center', valign: 'middle' });
    rect(tx + 0.12, cy + 0.36, tw - 0.24, 0.46, { fill: COL.navy, radius: 0.06 });
    text(tx + 0.12, cy + 0.36, tw - 0.24, 0.46, fmtRM(T.appr), { size: 20, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle' });
    text(tx + 0.12, cy + 0.84, tw - 0.24, 0.14, 'APPROVED BUDGET', { size: 6, color: '595959', align: 'center' });
    line(tx + 0.12, cy + 1.05, tx + tw - 0.12, cy + 1.05, { color: 'C9D3E0', w: 0.75 });
    text(tx + 0.12, cy + 1.1, 1.0, 0.22, `${T.count} CAPEX`, { size: 9, bold: true, color: COL.navy, valign: 'middle' });
    text(tx + 0.9, cy + 1.1, tw - 1.02, 0.22, `WIP ${c.wip} · Closure ${res.closure.count}`, { size: 7.5, color: '595959', align: 'right', valign: 'middle' });
    text(tx + 0.12, cy + 1.36, tw - 0.24, 0.2, [{ text: 'Spent + commit: ' }, { text: `${fmtRM(T.spent)} (${pct(T.pct)})`, bold: true }], { size: 8, color: COL.text, valign: 'middle' });
    rect(tx + 0.12, cy + 1.6, tw - 0.24, 0.08, { fill: 'D5DCE6', radius: 0.04 });
    if (T.pct > 0) rect(tx + 0.12, cy + 1.6, Math.max(0.08, (tw - 0.24) * Math.min(1, T.pct)), 0.08, { fill: COL.navy, radius: 0.04 });

    text(0.95, 7.0, 8.4, 0.2, `Data source: Finance NSCIPS CAPEX Schedule (MASTER 2026) · Excludes C-series votes, ${res.other.closed} Closed & ${res.other.cancelled} Cancelled · Approved = approved budget (A) · Spent + commit = GRN/invoice + PO not yet received (E), % of (A)`, { size: 7, color: COL.grey });
    text(9.4, 7.0, 3.53, 0.2, meta.updated ? `Data as at: ${meta.updated}` : '', { size: 7, color: COL.grey, align: 'right' });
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
        slide.addShape(pptx.ShapeType.custGeom, { x: p.x, y: p.y, w: p.w, h: p.h, points, fill: { color: p.fill }, line: { color: p.line, width: p.lineW } });
      } else if (p.t === 'line') {
        const x = Math.min(p.x1, p.x2), y = Math.min(p.y1, p.y2);
        slide.addShape(pptx.ShapeType.line, {
          x, y, w: Math.abs(p.x2 - p.x1) || 0.0001, h: Math.abs(p.y2 - p.y1) || 0.0001,
          line: { color: p.color, width: p.w || 1, dashType: p.dash ? 'dash' : 'solid', transparency: p.faint ? 30 : 0 },
          flipV: (p.y2 < p.y1) !== (p.x2 < p.x1),
        });
      } else if (p.t === 'text') {
        const runs = p.runs.map(r => ({ text: r.text, options: { bold: r.bold != null ? r.bold : !!p.bold, italic: !!p.italic, color: p.color, fontSize: p.size, fontFace: FONT } }));
        slide.addText(runs, { x: p.x, y: p.y, w: p.w, h: p.h, margin: 0, align: p.align || 'left', valign: p.valign || 'top', fit: p.fit ? 'shrink' : 'none', wrap: true });
      }
    });
    return slide;
  }

  return { parseWorkbook, parseControl, parseTracker, parseSchedule, analyze, analyzeLegacy, layout, layoutLegacy, toPptx, fmtRM, STAGES, LSTAT, COL };
});
