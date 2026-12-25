/*
 * prior.js — ผลตรวจปีก่อน ใช้เป็นข้อมูลอ้างอิงแบบอ่านอย่างเดียว
 *   - ไม่เติมเป็นคำตอบของปีนี้ และไม่ถูกเขียนลงไฟล์ Excel (buildUpdates ไม่อ่าน state.prior)
 *   - เทียบเฉพาะ control ที่ ID, ข้อความ และประเภทการวัดผลตรงกับแบบฟอร์มปีนี้
 *   - อยู่ใน JSON เท่านั้น: state.prior = { year, file, at, company, rla, results: {id: ผล}, skipped: [id], findings: [...] }
 *     findings[] = { uid, B..I, follow, evidence, fat }  follow = ผลติดตามของปีนี้, fat = เวลาที่แก้ผลติดตาม
 *   ถ้าเลิกใช้ฟีเจอร์นี้: ลบไฟล์นี้และจุดที่เรียก Prior ใน app.js / reports.js
 */
'use strict';

const Prior = (() => {
  const FOLLOW = { verified: 'ยืนยันแล้วว่าแก้', open: 'ยังไม่แก้ / แก้ไม่ครบ', repeat: 'พบซ้ำ' };
  const COLS = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'];
  const RANK = { No: 1, M1: 1, Partial: 2, M2: 2, Yes: 3, M3: 3, M4: 4, M5: 5 };
  const isObj = o => !!o && typeof o === 'object' && !Array.isArray(o);
  const norm = s => String(s === null || s === undefined ? '' : s).replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
  const yearOf = label => { const m = /25\d{2}/.exec(String(label || '')); return m ? +m[0] : null; };
  const allowed = c => c.type === 'Maturity' ? ['M1', 'M2', 'M3', 'M4', 'M5', 'N/A'] : ['Yes', 'Partial', 'No', 'N/A'];

  /** สร้างข้อมูลอ้างอิงจากแบบฟอร์มปีก่อนที่อ่านแล้ว — throw เมื่อใช้เทียบไม่ได้ */
  function fromWorkbook(oldTpl, oldState, tpl, fileName, now) {
    const y = yearOf(oldTpl.version), cur = yearOf(tpl.version);
    if (!y) throw new Error('ไฟล์นี้ไม่ระบุรอบปีของแบบฟอร์ม จึงใช้เทียบไม่ได้');
    if (cur && y === cur) throw new Error(`ไฟล์นี้เป็นรอบปี ${y} เหมือนงานที่เปิดอยู่ — ถ้าต้องการทำต่อ ให้ใช้ "ทำต่อจากไฟล์ xlsx" แทน`);
    if (cur && y > cur) throw new Error(`ไฟล์นี้เป็นรอบปี ${y} ซึ่งใหม่กว่างานที่เปิดอยู่ (${cur})`);
    const results = {}, skipped = [];
    let matched = 0;
    for (const c of tpl.controls) {
      if (c.fixed) continue;
      const o = oldTpl.controlsById[c.id];
      if (!o || o.fixed || o.type !== c.type || norm(o.text) !== norm(c.text)) { skipped.push(c.id); continue; }
      matched++;
      const v = norm((oldState.cells[o.sheet] || {})[o.cell]);
      if (allowed(c).includes(v)) results[c.id] = v;
    }
    if (!matched) throw new Error('ไม่มี control ที่ตรงกับแบบฟอร์มปีนี้เลย จึงใช้เทียบไม่ได้');
    const findings = oldState.findings.map((f, i) => {
      const n = { uid: `p${y}-${i + 1}`, follow: '', evidence: '', fat: '' };
      for (const k of COLS) n[k] = String(f[k] || '');
      return n;
    });
    const basic = oldState.cells['1. Basic info'] || {};
    return { year: y, file: String(fileName || ''), at: now, company: basic.C5 || '', rla: basic.C26 || '', results, skipped, findings };
  }

  /** ตรวจข้อมูลปีก่อนใน JSON (ไฟล์อาจถูกแก้ด้วยมือ) → null ถ้าไม่มีหรือใช้ไม่ได้ */
  function sanitize(p, tpl) {
    if (!isObj(p) || !Number.isInteger(p.year) || p.year < 2500 || p.year > 2599) return null;
    const str = v => (typeof v === 'string' || typeof v === 'number') ? String(v) : '';
    const src = isObj(p.results) ? p.results : {}, results = {};
    for (const c of tpl.controls) {
      if (!c.fixed && Object.prototype.hasOwnProperty.call(src, c.id) && allowed(c).includes(src[c.id])) results[c.id] = src[c.id];
    }
    const seen = new Set();
    const findings = (Array.isArray(p.findings) ? p.findings : []).filter(isObj).slice(0, 200).map((f, i) => {
      const n = { uid: /^p\d{4}-\d{1,3}$/.test(f.uid) && !seen.has(f.uid) ? f.uid : `p${p.year}-${900 + i}` };
      seen.add(n.uid);
      for (const k of COLS) n[k] = str(f[k]);
      n.follow = Object.prototype.hasOwnProperty.call(FOLLOW, f.follow) ? f.follow : '';
      n.evidence = str(f.evidence);
      n.fat = /^\d{4}-\d{2}-\d{2}T[\d:.]+Z$/.test(f.fat) && !isNaN(Date.parse(f.fat)) ? f.fat : '';
      return n;
    });
    return { year: p.year, file: str(p.file), at: str(p.at), company: str(p.company), rla: str(p.rla), results,
      skipped: (Array.isArray(p.skipped) ? p.skipped : []).filter(id => tpl.controlsById[id]), findings };
  }

  /** เทียบผลสองปี → better | worse | same | na (เปลี่ยนเข้า/ออกจาก N/A) | todo (ปีนี้ยังไม่ประเมิน) | none (ปีก่อนไม่มีผล) */
  function change(was, now) {
    if (!was) return 'none';
    if (!now) return 'todo';
    if (was === now) return 'same';
    if (was === 'N/A' || now === 'N/A') return 'na';
    return RANK[now] > RANK[was] ? 'better' : RANK[now] < RANK[was] ? 'worse' : 'same';
  }
  const notFull = v => !!v && v !== 'N/A' && RANK[v] < 3;

  /** ตัวตนของชุดข้อมูล (ไม่รวมผลติดตาม) — ใช้ดูว่าสองไฟล์อ้างอิงผลปีก่อนชุดเดียวกันหรือไม่ */
  const keyOf = p => JSON.stringify([p.year, Object.entries(p.results).sort((a, b) => a[0] < b[0] ? -1 : 1), p.findings.map(f => [f.uid, ...COLS.map(k => f[k])])]);
  const track = f => { const { follow, evidence } = f; return JSON.stringify([follow, evidence]); };

  /** รวมจากทีม: ใช้ชุดของงานหลัก (ถ้าไม่มีใช้ชุดแรกที่พบ) แล้วเอาผลติดตามที่แก้ล่าสุดของแต่ละข้อ */
  function planMerge(mine, works) {
    const src = works.filter(w => w.state.prior).map(w => ({ name: w.name, p: w.state.prior }));
    const from = mine ? null : (src[0] || null);
    const base = mine || (from && from.p);
    if (!base) return null;
    const key = keyOf(base), result = JSON.parse(JSON.stringify(base)), conflicts = [];
    for (const s of src) {
      if (keyOf(s.p) !== key) { conflicts.push(s.name); continue; }
      s.p.findings.forEach((f, i) => {
        const cur = result.findings[i];
        if (f.fat > cur.fat) { cur.follow = f.follow; cur.evidence = f.evidence; cur.fat = f.fat; }
      });
    }
    const updated = mine ? result.findings.filter((f, i) => track(f) !== track(mine.findings[i])).length : 0;
    return { from: from && from.name, result, updated, conflicts, on: true, year: base.year };
  }

  /** ผลเทียบทุกข้อที่เข้าข่ายปีนี้หรือมีผลปีก่อน */
  function compareAll(prior, tpl, valueOf) {
    return tpl.controls.filter(c => !c.fixed).map(c => {
      const was = prior.results[c.id] || '', now = valueOf(c) || '';
      return { c, was, now, k: change(was, now) };
    });
  }

  // ---------------- รายงานเทียบกับปีก่อน ----------------
  function report(ctx, U) {
    const { h, tpl, state, score } = ctx, p = state.prior;
    const root = (...kids) => h('section', { class: 'report portrait' }, U.header(ctx, p ? `เปรียบเทียบผลการตรวจสอบ ${p.year} กับ ${yearOf(tpl.version) || 'ปีนี้'}` : 'เปรียบเทียบกับปีก่อน'), kids);
    if (!p) return root(h('p', { class: 'rep-note' }, 'ยังไม่ได้เปิดผลปีก่อน'));
    const all = compareAll(p, tpl, ctx.ctlValue).filter(x => ctx.applies(x.c) || (x.was && x.now));   // ข้อนอกระดับ RLA ที่ปีนี้เว้นว่าง ไม่ถือว่าค้างประเมิน
    const by = k => all.filter(x => x.k === k);
    const old = Scoring.compute(tpl.controls, c => c.fixed || p.results[c.id] || '', p.rla);
    const topic = c => { const s = c.sheet.replace(/^4\.\s*/, ''); return s === 'D1' ? c.cat : s === 'D3' ? '3' : s.slice(1); };
    const kpi = (l, v, s, cls = '') => h('div', { class: 'kpi ' + cls }, h('div', { class: 'kpi-l' }, l), h('div', { class: 'kpi-v' }, v), h('div', { class: 'kpi-s' }, s));
    const yth = x => h('th', { class: x === String(p.year) ? 'prior' : '' }, x);   // หัวคอลัมน์ของปีก่อนใช้สีเดียวกับในแอป
    const n = (x, cls = '') => h('td', { class: 'n ' + cls }, x);
    // คะแนนที่ยังประเมินไม่ครบจะต่ำกว่าจริง (สูตรของแบบฟอร์มนับข้อว่างเป็น 0) จึงไม่แสดงเป็นตัวเลข
    const sc = r => r.blank ? null : r.K;
    const cell = r => r.blank ? n(`ยังไม่ครบ (${r.blank})`, 'muted') : n(U.num(r.K));
    const diff = (a, b) => { const x = sc(a), y = sc(b); if (x === null || y === null || x === 'N/A' || y === 'N/A') return n('–'); const d = y - x; return n(Math.abs(d) < 0.005 ? '0.00' : (d > 0 ? '+' : '') + d.toFixed(2), d > 0.005 ? 'chg-better' : d < -0.005 ? 'chg-worse' : ''); };
    const row = (r, i, name, cls) => {
      const list = i >= 0 ? all.filter(x => topic(x.c) === r.key) : all;
      const c = k => list.filter(x => x.k === k).length || '–';
      return h('tr', { class: cls || '' }, h('td', {}, name), cell(i >= 0 ? old.rows[i] : old.total), cell(r), diff(i >= 0 ? old.rows[i] : old.total, r), n(c('better')), n(c('worse')), n(c('same')), n(c('todo')));
    };
    const rows = score.rows.map((r, i) => [r, i]).filter(([r]) => r.level === 2 || r.key === '3');
    const linked = id => state.findings.map((f, i) => ctx.parseIds(f.C).includes(id) ? '#' + (i + 1) : '').filter(Boolean).join(', ');
    const table = (list, empty) => !list.length ? h('p', { class: 'rep-note' }, empty) : h('table', { class: 'rep-table' },
      h('thead', {}, h('tr', {}, ['Control', 'การควบคุม', String(p.year), 'ปีนี้', 'Finding'].map(yth))),
      h('tbody', {}, list.map(x => h('tr', {}, h('td', { class: 'id' }, x.c.id), h('td', {}, U.trunc(x.c.text, 130)), n(x.was), n(x.now), n(linked(x.c.id) || '–')))));
    const done = p.findings.filter(f => f.follow).length;
    return root(
      h('div', { class: 'rep-warn' }, 'ผลที่ต่างกันอาจมาจากผู้ตรวจคนละทีมหรือหลักฐานต่างช่วงเวลา ไม่ได้แปลว่าการควบคุมเปลี่ยนเสมอไป'),
      p.rla && p.rla !== ctx.rla ? h('div', { class: 'rep-warn' }, `ระดับ RLA ต่างกัน: ปี ${p.year} = ${p.rla} · ปีนี้ = ${ctx.rla || '–'}`) : null,
      p.skipped.length ? h('div', { class: 'rep-warn' }, `ไม่ได้เทียบ ${p.skipped.length} ข้อ เพราะข้อความหรือประเภทการวัดผลของสองปีไม่ตรงกัน: ${p.skipped.slice(0, 15).join(', ')}${p.skipped.length > 15 ? ' …' : ''}`) : null,
      h('div', { class: 'kpis' },
        kpi('ดีขึ้น', by('better').length, 'ข้อ'), kpi('แย่ลง', by('worse').length, 'ข้อ', by('worse').length ? 'rag-red' : ''), kpi('เท่าเดิม', by('same').length, 'ข้อ'),
        kpi('ปีนี้ยังไม่ประเมิน', by('todo').length, 'ข้อ'), kpi(`Finding ปี ${p.year}`, `${done}/${p.findings.length}`, 'ลงผลติดตามแล้ว')),
      h('h2', {}, 'คะแนนรายหัวข้อ (Basic controls เต็ม 3)'),
      h('table', { class: 'rep-table' },
        h('thead', {}, h('tr', {}, ['หัวข้อ', String(p.year), 'ปีนี้', 'ต่าง', 'ดีขึ้น', 'แย่ลง', 'เท่าเดิม', 'ยังไม่ประเมิน'].map(yth))),
        h('tbody', {}, rows.map(([r, i]) => { const l = U.label(ctx, r.row); return row(r, i, `D${r.key} ${l.th || l.en}`); })),
        h('tfoot', {}, row(score.total, -1, 'รวม'))),
      h('p', { class: 'rep-note' }, 'คะแนนคิดจาก Basic controls ส่วนจำนวนข้อที่ดีขึ้น/แย่ลง/เท่าเดิม นับรวม Advanced controls · "ยังไม่ครบ" = มีข้อที่ยังไม่ได้เลือกผล (รวมข้อนอกระดับ RLA ที่ยังไม่ได้ระบุ N/A) จึงยังไม่แสดงคะแนน'),
      h('h2', {}, `แย่ลงจากปีก่อน (${by('worse').length})`), table(by('worse'), 'ไม่มี'),
      h('h2', {}, `ดีขึ้นจากปีก่อน (${by('better').length})`), table(by('better'), 'ไม่มี'),
      by('na').length ? [h('h2', {}, `เปลี่ยนเข้า/ออกจาก N/A (${by('na').length})`), table(by('na'), '')] : null,
      h('h2', {}, `การติดตาม Finding ปี ${p.year} (${p.findings.length})`),
      !p.findings.length ? h('p', { class: 'rep-note' }, 'ปีก่อนไม่มี Finding') : h('table', { class: 'rep-table' },
        h('thead', {}, h('tr', {}, ['Control', 'ข้อตรวจพบปีก่อน', 'ระดับ', 'กำหนดเสร็จ', 'ผลติดตามปีนี้', 'หลักฐาน'].map((x, i) => h('th', { class: i < 4 ? 'prior' : '' }, x)))),
        h('tbody', {}, p.findings.map(f => h('tr', {}, h('td', { class: 'nowrap' }, ctx.parseIds(f.C).map(U.nb).join(',\n')), h('td', { class: 'pre' }, U.trunc(f.E, 300)), n(f.F || '–', 'rating-' + f.F), n(U.my(f.H)), h('td', {}, FOLLOW[f.follow] || 'ยังไม่ได้ติดตาม'), h('td', { class: 'pre' }, f.evidence || '–'))))),
      h('p', { class: 'rep-note' }, `ผลปี ${p.year} จากไฟล์ ${p.file} · คำนวณคะแนนสองปีด้วยสูตรเดียวกัน (6. Result ของแบบฟอร์มปีนี้) · ไม่รวม sheet 6.1 เพราะวิธีคิดคะแนนพิเศษต่างกัน`));
  }

  return { FOLLOW, fromWorkbook, sanitize, change, notFull, planMerge, compareAll, report, yearOf };
})();
if (typeof module !== 'undefined') module.exports = Prior;
