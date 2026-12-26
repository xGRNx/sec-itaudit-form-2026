/*
 * app.js — หน้าเว็บกรอกแบบรายงานผล IT Audit (ก.ล.ต.) รอบปี 2569
 *
 * ข้อมูลทั้งหมดอยู่ในหน่วยความจำของแท็บนี้เท่านั้น:
 *   - ไม่ใช้ localStorage / sessionStorage / IndexedDB / cookie
 *   - โค้ดนี้ไม่มีการเรียก network และ Content-Security-Policy ใน index.html ปิดการเชื่อมต่อเบื้องหลังไว้อีกชั้น
 *   - ผู้ใช้เก็บงานเองด้วยการ "บันทึกงาน (JSON)" และ "Export xlsx" ลงเครื่อง
 */
'use strict';

(() => {
  const T = TEMPLATE;
  const SCHEMA_VERSION = 1;
  const APP_VERSION = '2.5.0-beta.3';
  const MAX_TEXT = 32767; // จำนวนตัวอักษรสูงสุดต่อช่องของ Excel

  // ---------------- state ----------------
  let wb = null;          // workbook ต้นฉบับ (อยู่ในหน่วยความจำ)
  let tplFileName = '';
  let tplSource = '';     // 'embedded' | 'file'
  let tplMeta = null;     // { sha256, meta: {created, modified, creator, lastModifiedBy}, revision: {id, label, detail} }
  let embeddedCheck = null; // null = ยังไม่ตรวจ, { ok, hex }
  let tpl = null;         // โครงแบบฟอร์มที่อ่านจากไฟล์
  let state = freshState();
  let dirty = false;
  let tab = 'start';
  let ctlSheet = null;
  const filters = { rla: 'auto', status: 'all', q: '', prior: true };
  // การนำทาง (hash routing → ปุ่มย้อนของเบราว์เซอร์/เมาส์ใช้ได้)
  const scrollMemo = {};      // ตำแหน่งเลื่อนหน้าของแต่ละหน้า
  let pendingNav = null;      // {key, scroll: 'top'|'restore', then}
  let currentKey = null;
  let lastCtlSheet = null;    // sheet Controls ที่เปิดล่าสุด (ใช้กับปุ่มย้อนจากหน้า Finding)
  const visited = new Set();  // sheet ที่ "ผ่านแล้ว" → ไฮไลต์ข้อที่ยังไม่ตอบ
  const cardPaint = {};       // control ID → ฟังก์ชันวาดการ์ดใหม่
  let drawer = null;          // สถานะแผงด้านขวา
  let leaveViaNext = false;   // ออกจาก sheet ด้วยปุ่ม "ถัดไป →" → แจ้งข้อที่ค้าง

  function freshState() {
    return { cells: {}, findings: [], notes: {}, report: freshReportSettings(), scope: freshScopeInfo(), log: Merge.freshLog(), prior: null, bad: {} };
  }
  // bad = ผลประเมินในไฟล์ที่ไม่ตรงตัวเลือกของแบบฟอร์ม (control ID → ค่าเดิม) — ยังไม่นับว่าประเมิน จนกว่าผู้ใช้จะเลือกใหม่
  /** ข้อมูลประกอบแท็บ 3 ที่แบบฟอร์มไม่มีช่องให้กรอก (เก็บใน JSON เท่านั้น)
   *  types = ประเภทธุรกิจที่เลือก · auto = ชื่อระบบที่แอปเติมให้ · reasons = เหตุผลที่ไม่นำระบบแนะนำเข้าขอบเขต */
  function freshScopeInfo() {
    return { types: [], auto: [], reasons: {} };
  }
  function freshReportSettings() {
    return { docCode: '', reportRef: '', asOf: '', includeNotes: false };
  }
  const TH_MONTHS = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
  /** ISO (UTC) → "22 ก.ย. 2026 15:50 น." ตามเวลาเครื่อง (ปี ค.ศ.) */
  function fmtDT(iso, withTime = true) {
    if (!iso) return '–';
    const d = new Date(iso);
    if (isNaN(d)) return iso;
    const p = n => String(n).padStart(2, '0');
    return `${d.getDate()} ${TH_MONTHS[d.getMonth()]} ${d.getFullYear()}` + (withTime ? ` ${p(d.getHours())}:${p(d.getMinutes())} น.` : '');
  }
  async function sha256Hex(bufOrBytes) {
    if (!(window.crypto && crypto.subtle)) return null;
    const digest = await crypto.subtle.digest('SHA-256', bufOrBytes);
    return [...new Uint8Array(digest)].map(b => b.toString(16).padStart(2, '0')).join('');
  }
  /** แยกฉบับของแบบฟอร์มจากสูตรที่ ก.ล.ต. แก้ (K2 เขียน "รอบปี 2569" เหมือนกันทุกฉบับ) */
  async function detectRevision(workbook) {
    const [a, b] = T.revisions.signature;
    const fx = async (sig) => {
      if (!workbook.sheets[sig.sheet]) return '';
      const c = (await XL.cells(workbook, sig.sheet)).get(sig.ref);
      return c && c.f ? (c.ftext || '') : '';
    };
    const l6 = await fx(a), l19 = await fx(b);
    if (/\$272\b/.test(l6) && l19) return { id: T.revisions.latest.id, label: T.revisions.latest.label, status: 'latest' };
    if (/\$271\b/.test(l6) && !l19) return { id: 'older', label: 'ฉบับก่อน 22 ก.ย. 2026', status: 'older',
      detail: `สูตร ${a.sheet}!${a.ref} ยังอ้างถึงแถว $271 และ ${b.sheet}!${b.ref} ยังว่าง (ฉบับ 22 ก.ย. 2026 แก้สองจุดนี้แล้ว)` };
    return { id: 'unknown', label: 'ไม่ตรงกับฉบับที่รู้จัก', status: 'unknown',
      detail: `สูตร ${a.sheet}!${a.ref} / ${b.sheet}!${b.ref} ไม่ตรงกับฉบับที่ฝังไว้ — อาจเป็นฉบับใหม่กว่า ควรตรวจกับเว็บไซต์ ก.ล.ต.` };
  }
  function todayISO() {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }

  // ---------------- DOM helpers ----------------
  function h(tag, props, ...kids) {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(props || {})) {
      if (v === null || v === undefined || v === false) continue;
      if (k === 'class') el.className = v;
      else if (k === 'text') el.textContent = v;
      else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2), v);
      else if (k === 'value') el.value = v;
      else if (['checked', 'disabled', 'open', 'selected'].includes(k)) el[k] = !!v;
      else el.setAttribute(k, v === true ? '' : v);
    }
    for (const kid of kids.flat(Infinity)) {
      if (kid === null || kid === undefined || kid === false) continue;
      el.append(kid instanceof Node ? kid : document.createTextNode(String(kid)));
    }
    return el;
  }
  const $ = sel => document.querySelector(sel);
  const clean = s => (s === null || s === undefined) ? '' : String(s).replace(/\u00a0/g, ' ').trim();

  function toast(msg, kind = 'info', action = null, ms = 0) {
    const el = h('div', { class: 'toast ' + kind }, h('span', {}, msg),
      action ? h('button', { class: 'toast-act', onclick: () => { el.remove(); action.fn(); } }, action.label) : null);
    $('#toasts').append(el);
    setTimeout(() => el.remove(), ms || (action ? 9000 : kind === 'error' ? 8000 : 4000));
  }

  let shadow = null;      // ภาพค่าล่าสุดที่ลงเวลาไว้แล้ว ใช้หาว่ารายการใดเพิ่งถูกแก้
  let mergeUndo = null;   // งานก่อนการรวมครั้งล่าสุด (อยู่ในหน่วยความจำเท่านั้น)
  /** เปลี่ยนงานทั้งชุด (โหลดไฟล์ / รวมงาน / ย้อน) — ไม่ถือว่าผู้ใช้แก้รายการเหล่านั้นตอนนี้ */
  function adoptState(s) {
    state = s;
    if (!state.log) state.log = Merge.freshLog();
    shadow = tpl ? Merge.view(state, tpl) : null;
  }
  function markDirty() {
    dirty = true;
    if (tpl && shadow) {
      const next = Merge.view(state, tpl);
      Merge.stamp(shadow, next, state.log, new Date().toISOString());
      shadow = next;
    }
    updateHeader();
  }

  // ---------------- value access ----------------
  function getVal(sheet, ref) {
    return (state.cells[sheet] && state.cells[sheet][ref]) || '';
  }
  function setVal(sheet, ref, v) {
    if (!state.cells[sheet]) state.cells[sheet] = {};
    if (v === '' || v === null || v === undefined) delete state.cells[sheet][ref];
    else state.cells[sheet][ref] = v;
    markDirty();
  }

  // ---------------- template parsing ----------------
  async function parseTemplate(workbook) {
    const t = { fields: {}, lists: {}, controls: [], controlsById: {}, ctlSheets: [] };
    const val = (sheet, ref) => XL.value(workbook, sheet, ref);
    const validations = {};
    async function optionsFor(sheet, ref) {
      if (!validations[sheet]) validations[sheet] = await XL.listValidations(workbook, sheet);
      const v = XL.findValidation(validations[sheet], ref);
      return v ? XL.resolveList(workbook, v.formula) : [];
    }
    function reg(sheet, ref, def) {
      if (!t.fields[sheet]) t.fields[sheet] = {};
      t.fields[sheet][ref] = def;
    }

    for (const s of [T.basic.sheet, T.systems.sheet, T.scope.sheet, T.findings.sheet, T.controls.rawSheet]) {
      if (!workbook.sheets[s]) throw new Error(`ไม่พบ sheet "${s}" — ไฟล์นี้อาจไม่ใช่แบบรายงานผล IT Audit ของ ก.ล.ต. รอบปี 2569`);
    }

    t.version = clean(await val(T.versionCell.sheet, T.versionCell.ref));
    t.title = clean(await val(T.titleCell.sheet, T.titleCell.ref));

    // --- 1. Basic info ---
    const B = T.basic;
    t.basicGroups = [];
    for (const g of B.groups) {
      const grp = { title: g.title, note: g.noteRef ? clean(await val(B.sheet, g.noteRef)) : '', foot: g.footRef ? clean(await val(B.sheet, g.footRef)) : '', fields: [] };
      for (const f of g.fields) {
        const def = {
          ref: f.ref, type: f.type, wide: !!f.wide,
          label: f.label || clean(await val(B.sheet, f.labelRef)),
          hint: f.hint || (f.hintRef ? clean(await val(B.sheet, f.hintRef)) : ''),
        };
        if (f.type === 'list' || f.type === 'datalist') def.options = await optionsFor(B.sheet, f.ref);
        reg(B.sheet, f.ref, def);
        grp.fields.push(def);
      }
      t.basicGroups.push(grp);
    }
    const A = B.auditors;
    t.auditorCols = [];
    for (const c of A.cols) {
      const def = { col: c.col, type: c.type, label: clean(await val(B.sheet, c.col + A.headerRow)) };
      if (c.type === 'list') def.options = await optionsFor(B.sheet, c.col + A.rows[0]);
      t.auditorCols.push(def);
      for (const r of A.rows) reg(B.sheet, c.col + r, { type: c.type, options: def.options });
    }
    t.auditorExamples = [];
    for (const r of A.exampleRows) t.auditorExamples.push(await Promise.all(A.cols.map(c => val(B.sheet, c.col + r).then(clean))));

    // --- 2. Systems ---
    const SY = T.systems;
    t.sysNotes = [];
    for (const r of SY.noteRefs) { const v = clean(await val(SY.sheet, r)); if (v) t.sysNotes.push(v); }
    t.sysGroups = [];
    for (const g of SY.groups) {
      const limit = clean(await val(SY.sheet, 'D' + g.header)) || clean(await val(SY.sheet, 'C' + g.header));
      const grp = {
        title: clean(await val(SY.sheet, 'A' + g.header)),
        limit,
        desc: g.desc ? clean(await val(SY.sheet, 'A' + g.desc)) : '',
        example: clean(await val(SY.sheet, 'B' + (g.rows[0] - 1))),
        rows: g.rows, other: g.other,
        options: await optionsFor(SY.sheet, 'B' + g.rows[0]),
      };
      for (const r of g.rows) {
        reg(SY.sheet, 'B' + r, { type: grp.options.length ? 'list' : 'text', options: grp.options });
        if (g.other) reg(SY.sheet, 'C' + r, { type: 'text' });
      }
      t.sysGroups.push(grp);
    }

    // --- 3. Scope ---
    const SC = T.scope;
    t.scopeNote = clean(await val(SC.sheet, SC.noteRef));
    t.scopeCols = [];
    for (const c of SC.cols) {
      const def = { col: c.col, type: c.type, label: clean(await val(SC.sheet, c.col + SC.headerRow)) };
      if (c.type === 'list') def.options = await optionsFor(SC.sheet, c.col + SC.rows[0]);
      t.scopeCols.push(def);
      for (const r of SC.rows) reg(SC.sheet, c.col + r, { type: c.type, options: def.options });
    }
    t.scopeExamples = [];
    for (const r of SC.exampleRows) t.scopeExamples.push(await Promise.all(SC.cols.map(c => val(SC.sheet, c.col + r).then(clean))));

    // --- 3.1 Critical Systems: ระบบที่ "ควร" อยู่ในขอบเขต แยกตามประเภทธุรกิจ (อ่านจากแบบฟอร์มโดยตรง) ---
    const CS = T.criticalSystems;
    t.scopeTypes = [];
    if (workbook.sheets[CS.sheet]) {
      const options = (t.scopeCols.find(c => c.col === CS.targetCol) || {}).options || [];
      for (const r of CS.rows) {
        const name = clean(await val(CS.sheet, CS.typeCol + r)).replace(/\s+/g, ' ');
        const system = clean(await val(CS.sheet, CS.systemCol + r));
        if (!name || !system) continue;
        let type = t.scopeTypes.find(x => x.name === name);
        if (!type) t.scopeTypes.push(type = { name, systems: [], notes: [] });
        const item = { system, ref: `${CS.sheet}!${CS.systemCol}${r}`, desc: clean(await val(CS.sheet, CS.descCol + r)) };
        // ใช้ข้อความตาม dropdown ของแบบฟอร์ม (บางแถวใน 3.1 มีช่องว่างท้ายคำต่างจาก dropdown เช่น B10)
        const option = options.find(o => clean(o) === system);
        if (option !== undefined) type.systems.push(Object.assign(item, { option }));
        else type.notes.push(item);   // เช่น "ธุรกิจอื่น ๆ" ที่มีแต่คำแนะนำ ไม่ใช่ชื่อระบบ
      }
    }

    // --- RawData: CategoryID, AdvControl ---
    const raw = await XL.cells(workbook, T.controls.rawSheet);
    const rawInfo = {};
    for (const [ref, c] of raw) {
      const m = /^A(\d+)$/.exec(ref);
      if (!m || typeof c.v !== 'string') continue;
      const r = m[1];
      const cat = raw.get('E' + r), adv = raw.get('F' + r), dom = raw.get('D' + r), nist = raw.get('S' + r);
      const nistText = nist && nist.v !== null ? String(nist.v) : '';
      // ธง NIST ราย function: อ่าน token จากสูตร SEARCH("(XX)",$S) ในคอลัมน์ T–Y ของแถวนั้นจริง ๆ
      // (บางแถวในแบบฟอร์มค้นหา token ผิดคอลัมน์ เช่น RawData!T15 — ใช้ตามสูตรจริงเพื่อให้ตัวเลขตรงกับไฟล์)
      const nistFlags = {};
      for (const [col, key] of [['T', 'GV'], ['U', 'ID'], ['V', 'PR'], ['W', 'DE'], ['X', 'RS'], ['Y', 'RC']]) {
        const cell = raw.get(col + r);
        const m = cell && /SEARCH\("\(([A-Za-z]+)\)"/.exec(cell.ftext || '');
        if (m) nistFlags[key] = nistText.toUpperCase().includes('(' + m[1].toUpperCase() + ')');
        else nistFlags[key] = !!(cell && String(cell.v).toUpperCase() === 'X');
      }
      rawInfo[c.v.trim()] = { cat: cat ? String(cat.v) : '', adv: adv ? adv.v === 'Y' : false, domain: dom ? String(dom.v) : '', nist: nistText, nistFlags };
    }

    // --- 4. Controls (D1–D3) ---
    const C = T.controls;
    for (const name of workbook.sheetOrder.filter(n => C.sheetPattern.test(n))) {
      const map = await XL.cells(workbook, name);
      const get = ref => { const c = map.get(ref); return c ? c.v : null; };
      let maxRow = 0;
      for (const ref of map.keys()) { const r = XL.splitRef(ref).row; if (r > maxRow) maxRow = r; }
      const sh = { name, short: name.replace(/^4\.\s*/, ''), title: clean(get('F2')), items: [], controls: [] };
      for (let r = C.firstRow; r <= maxRow; r++) {
        const id = clean(get(C.col.id + r));
        if (id && C.idPattern.test(id)) {
          const type = clean(get(C.col.type + r));
          const ctl = {
            id, sheet: name, row: r, cell: C.col.result + r,
            appl: { H: clean(get(C.col.H + r)).toLowerCase() === 'x', M: clean(get(C.col.M + r)).toLowerCase() === 'x', L: clean(get(C.col.L + r)).toLowerCase() === 'x', S: clean(get(C.col.S + r)).toLowerCase() === 'x' },
            sor: clean(get(C.col.sor + r)), np: clean(get(C.col.np + r)), ref: clean(get(C.col.ref + r)),
            text: String(get(C.col.text + r) || '').trim(),
            type: /maturity/i.test(type) ? 'Maturity' : (type ? 'YPN' : ''),
            mat: C.col.mat.map(col => String(get(col + r) || '').trim()),
            cat: rawInfo[id] ? rawInfo[id].cat : '',
            adv: rawInfo[id] ? rawInfo[id].adv : false,
            domain: (rawInfo[id] && rawInfo[id].domain) || id.split(/[.\s]/)[0],
            nist: rawInfo[id] ? rawInfo[id].nist : '',
            nistFlags: rawInfo[id] ? rawInfo[id].nistFlags : null,
          };
          // แถวที่ไม่มี "ประเภทการวัดผล" = แบบฟอร์มล็อกค่าไว้ (เช่น อ้างอิงข้ออื่น) → แสดงอย่างเดียว
          ctl.fixed = ctl.type ? null : (clean(get(C.col.result + r)) || 'N/A');
          sh.items.push({ kind: 'c', ctl });
          sh.controls.push(ctl);
          t.controls.push(ctl);
          t.controlsById[id] = ctl;
        } else if (!id) {
          const f = clean(get(C.col.sor + r));
          if (f && r > 2 && !/^[\d.()]+$/.test(f)) sh.items.push({ kind: 'h', level: /^ส่วนที่/.test(f) ? 2 : 3, text: f });
        }
      }
      t.ctlSheets.push(sh);
    }

    // --- 6. Result: ชื่อหัวข้อ (EN/TH) ราย domain / sub-domain ---
    t.resultLabels = {};
    if (workbook.sheets[T.result.sheet]) {
      for (let r = T.result.firstRow; r <= T.result.lastRow; r++) {
        t.resultLabels[r] = { key: clean(await val(T.result.sheet, 'A' + r)), en: clean(await val(T.result.sheet, 'B' + r)), th: clean(await val(T.result.sheet, 'C' + r)) };
      }
    }

    // --- 5. Finding ---
    const F = T.findings;
    t.findNote = clean(await val(F.sheet, F.noteRef));
    t.findCols = [];
    for (const c of F.cols) {
      const def = { col: c.col, key: c.key, type: c.type, label: clean(await val(F.sheet, c.col + F.headerRow)) };
      if (c.type === 'list') def.options = await optionsFor(F.sheet, c.col + F.rows[0]);
      t.findCols.push(def);
    }
    t.findColByKey = Object.fromEntries(t.findCols.map(c => [c.key, c]));
    t.findExamples = [];
    for (const r of F.exampleRows) {
      const ex = {};
      for (const c of F.cols) ex[c.key] = await val(F.sheet, c.col + r);
      if (typeof ex.H === 'number') ex.H = XL.serialToISO(ex.H).slice(0, 7);
      t.findExamples.push(ex);
    }
    return t;
  }

  // ---------------- ตรวจค่าที่อ่านจากไฟล์ (ใช้ชุดเดียวกันทั้ง xlsx และ JSON) ----------------
  const ctlOptions = c => c.type === 'Maturity' ? ['M1', 'M2', 'M3', 'M4', 'M5', 'N/A'] : ['Yes', 'Partial', 'No', 'N/A'];
  /** เป็นวันที่ (YYYY-MM-DD) หรือเดือน (YYYY-MM) ที่มีจริง — ปี พ.ศ. ยังผ่าน เพื่อให้ validate เตือนเรื่องปีโดยตรง */
  function okDate(v, type) {
    const m = (type === 'month' ? /^(\d{4})-(\d{2})()$/ : /^(\d{4})-(\d{2})-(\d{2})$/).exec(v || '');
    if (!m || +m[1] < 2000 || +m[1] > 2700) return false;
    const day = m[3] ? +m[3] : 1, d = new Date(Date.UTC(+m[1], +m[2] - 1, day));
    return d.getUTCMonth() === +m[2] - 1 && d.getUTCDate() === day;
  }
  /** ค่าวันที่จากไฟล์ → รูปแบบของแอป ถ้าอ่านไม่ได้ให้คงข้อความเดิมไว้ (เช่น "Q1/2570" หรือเลข 2027 ที่ไม่ใช่วันที่) */
  function fitDate(v, type) {
    let s = String(v);
    if (typeof v === 'number' && v >= 36526 && v < 293000) s = XL.serialToISO(v); // 36526 = 1 ม.ค. 2000
    const iso = (/^\s*(\d{4}-\d{2}-\d{2})(?:T[\d:.]+Z?)?\s*$/.exec(s) || [])[1];
    const t = iso && okDate(iso, 'date') ? (type === 'month' ? iso.slice(0, 7) : iso) : clean(s);
    return okDate(t, type) ? t : clean(s) ? s : '';
  }
  /** ต่างกันแค่ช่องว่าง → ใช้ข้อความตามตัวเลือกของแบบฟอร์ม · ไม่ตรงจริง → คงค่าเดิมไว้ให้ validate เตือน */
  function fitOption(v, options) {
    if (!options || options.includes(v)) return v;
    const hit = options.find(o => clean(o) === clean(v));
    return hit === undefined ? v : hit;
  }
  const inOptions = (v, options) => !(options || []).length || options.includes(v);
  /** จัดค่าที่อ่านมาให้เป็นรูปแบบของแอป และแยกผลประเมินที่ไม่ตรงตัวเลือกออกมาไว้ที่ st.bad */
  function tidy(st, t) {
    for (const [sheet, defs] of Object.entries(t.fields)) {
      const o = st.cells[sheet];
      if (!o) continue;
      for (const [ref, def] of Object.entries(defs)) {
        if (o[ref] === undefined) continue;
        if (def.type === 'date') o[ref] = fitDate(o[ref], 'date');
        else if (def.type === 'list') o[ref] = fitOption(o[ref], def.options);
        if (o[ref] === '') delete o[ref];
      }
    }
    for (const f of st.findings) {
      if (f.H) f.H = fitDate(f.H, 'month');
      for (const k of ['B', 'D', 'F']) if (f[k]) f[k] = fitOption(f[k], t.findColByKey[k].options);
    }
    const ids = [];
    let fixed = 0;
    for (const c of t.controls) {
      const o = st.cells[c.sheet], v = o && o[c.cell];
      if (v === undefined) continue;
      if (c.fixed) { delete o[c.cell]; fixed++; continue; }
      const x = clean(v);
      if (ctlOptions(c).includes(x)) { o[c.cell] = x; continue; }
      delete o[c.cell];
      if (x) { st.bad[c.id] = x; ids.push(c.id); }
    }
    return { ids, fixed };
  }
  const idList = (ids, n = 8) => ids.slice(0, n).join(', ') + (ids.length > n ? ` และอีก ${ids.length - n} ข้อ` : '');

  /** อ่านค่าที่กรอกอยู่แล้วในไฟล์ (กรณีโหลดไฟล์ที่เคย export ไว้) */
  async function readExistingValues(workbook, t) {
    const st = freshState();
    for (const [sheet, defs] of Object.entries(t.fields)) {
      for (const [ref, def] of Object.entries(defs)) {
        let v = await XL.value(workbook, sheet, ref);
        if (v === null || v === undefined || v === '') continue;
        if (def.type === 'date') v = fitDate(v, 'date');
        else if (def.type === 'taxid' && typeof v === 'number') v = String(Math.round(v)).padStart(13, '0');
        else v = String(v);
        if (!st.cells[sheet]) st.cells[sheet] = {};
        st.cells[sheet][ref] = v;
      }
    }
    for (const c of t.controls) {
      if (c.fixed) continue;
      const v = clean(await XL.value(workbook, c.sheet, c.cell));
      if (v) { if (!st.cells[c.sheet]) st.cells[c.sheet] = {}; st.cells[c.sheet][c.cell] = v; }
    }
    const F = T.findings;
    for (const r of F.rows) {
      const f = newFinding();
      let any = false;
      for (const c of F.cols) {
        let v = await XL.value(workbook, F.sheet, c.col + r);
        if (v === null || v === '') continue;
        if (c.type === 'month') v = fitDate(v, 'month');
        f[c.key] = String(v);
        any = true;
      }
      if (any) st.findings.push(f);
    }
    tidy(st, t);
    return st;
  }

  // ---------------- control helpers ----------------
  function ctlValue(c) { return c.fixed || getVal(c.sheet, c.cell); }
  /** ค่าเดิมในไฟล์ที่ไม่ตรงตัวเลือก และผู้ใช้ยังไม่ได้เลือกผลใหม่ */
  function badOf(c) { return ctlValue(c) ? '' : (state.bad[c.id] || ''); }
  /** ผู้ใช้เลือกหรือล้างผลประเมินเอง */
  function setResult(c, v) { delete state.bad[c.id]; setVal(c.sheet, c.cell, v); }
  const hasNote = id => { const n = state.notes[id]; return !!(n && (clean(n.note) || clean(n.evidence))); };
  function rlaCol() {
    if (filters.rla === 'all') return null;
    if (filters.rla !== 'auto') return filters.rla;
    return T.rlaToCol[getVal(T.basic.sheet, 'C26')] || null;
  }
  function isApplicable(c, col = rlaCol()) { return !col || c.appl[col]; }
  function resultClass(v) {
    if (['Yes', 'M3', 'M4', 'M5'].includes(v)) return 'ok';
    if (['Partial', 'M2'].includes(v)) return 'part';
    if (['No', 'M1'].includes(v)) return 'gap';
    if (v === 'N/A') return 'na';
    return '';
  }
  const isGap = v => ['No', 'Partial', 'M1', 'M2'].includes(v);
  function sheetProgress(sh, col = rlaCol()) {
    let total = 0, done = 0;
    for (const c of sh.controls) {
      if (c.fixed || !isApplicable(c, col)) continue;
      total++;
      if (ctlValue(c)) done++;
    }
    return { total, done };
  }
  function companyCol() { return T.rlaToCol[getVal(T.basic.sheet, 'C26')] || null; }
  /** ข้อที่ยังไม่ตอบ (เข้าข่ายตาม RLA ของบริษัท และไม่ใช่ข้อที่แบบฟอร์มล็อกไว้) */
  function pendingOf(sh) {
    const col = companyCol();
    return sh.controls.filter(c => !c.fixed && (!col || c.appl[col]) && !ctlValue(c));
  }
  function seedVisited() {
    visited.clear();
    if (!tpl) return;
    for (const sh of tpl.ctlSheets) if (sh.controls.some(c => !c.fixed && getVal(c.sheet, c.cell))) visited.add(sh.name);
  }
  function onLeaveSheet(name, notify) {
    visited.add(name);
    if (!notify) return;
    document.querySelectorAll('.toast[data-sheet]').forEach(el => el.remove());
    const sh = tpl.ctlSheets.find(x => x.name === name);
    const pend = pendingOf(sh);
    if (pend.length) toastSheet(name, `${sh.short} ยังไม่ประเมิน ${pend.length} ข้อ: ${pend.slice(0, 6).map(c => c.id).join(', ')}${pend.length > 6 ? ' …' : ''}`, 'warn',
      { label: 'กลับไปดู', fn: () => navigate('controls', name, { then: () => { const r = $('#ctlRemarks'); if (r) r.scrollIntoView({ block: 'center' }); } }) });
  }
  function toastSheet(sheet, msg, kind, action) {
    toast(msg, kind, action);
    const all = document.querySelectorAll('#toasts .toast');
    all[all.length - 1].dataset.sheet = sheet;
  }
  /** เลื่อนไปที่การ์ด control (ล้างตัวกรองที่ซ่อนการ์ดให้ถ้าจำเป็น) แล้วไฮไลต์ */
  function scrollToControl(id) {
    const elId = 'ctl-' + id.replace(/\W+/g, '_');
    let el = document.getElementById(elId);
    if (!el) {
      filters.q = ''; filters.status = 'all';
      const c = tpl.controlsById[id];
      if (c && !isApplicable(c)) filters.rla = 'all';
      render();
      el = document.getElementById(elId);
    }
    if (el) { el.scrollIntoView({ block: 'center' }); el.classList.add('flash'); setTimeout(() => el.classList.remove('flash'), 1600); }
  }
  function gotoControl(id) {
    const c = tpl.controlsById[id];
    if (!c) { toast('ไม่พบ control ID: ' + id, 'error'); return; }
    navigate('controls', c.sheet, { then: () => scrollToControl(id) });
  }
  function domainFor(id) {
    const opts = tpl.findColByKey.B.options || [];
    const prefix = id.startsWith('D1') ? 'D1.' : id.startsWith('D2') ? 'D2.' : id.startsWith('D3') ? 'D3.' : '';
    return opts.find(o => o.startsWith(prefix)) || '';
  }
  function topicFor(id) {
    // ลำดับหัวข้อใน dropdown ของแบบฟอร์ม: 1.1, 1.2, 1.3, 2.1 … 2.12, 3 (รวม 16 หัวข้อ)
    const opts = tpl.findColByKey.D.options || [];
    if (opts.length !== 16) return '';
    const c = tpl.controlsById[id];
    if (!c) return '';
    if (c.sheet.includes('D1')) return opts[{ '1.1': 0, '1.2': 1, '1.3': 2 }[c.cat]] || '';
    const m = /D2\.(\d+)/.exec(c.sheet);
    if (m) return opts[2 + parseInt(m[1], 10)] || '';
    if (c.sheet.startsWith('D3')) return opts[15];
    return '';
  }
  function parseIds(s) { return clean(s).split(/[,;\n]+/).map(x => x.trim().replace(/\s+/g, ' ').replace(/\s*#\s*/, ' #')).filter(Boolean); }
  function findingsForControl(id) {
    return state.findings.map((f, i) => [f, i]).filter(([f]) => parseIds(f.C).includes(id));
  }

  // ---------------- findings ----------------
  let uidSeq = 1;
  function newFinding() {
    return { uid: 'f' + Date.now().toString(36) + (uidSeq++), B: '', C: '', D: '', E: '', F: '', G: '', H: '', I: '', status: 'Open', closed: '', pending: '', why: '' };
  }
  function thisMonth() {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
  }
  function isOverdue(f) { return f.status !== 'Closed' && okDate(f.H, 'month') && f.H < thisMonth(); }

  // ---------------- header ----------------
  function updateHeader() {
    const info = $('#tplInfo');
    const revLbl = tplMeta && tplMeta.revision && tplMeta.revision.status !== 'latest' ? ` · ⚠ ${tplMeta.revision.label}` : '';
    info.textContent = tpl ? `แบบฟอร์ม: ${tpl.version || '(ไม่ระบุรอบ)'} · ${tplSource === 'embedded' ? 'ฉบับที่ฝังไว้ (' + tplFileName + ')' : 'ไฟล์ ' + tplFileName}${revLbl}` : 'ยังไม่ได้เลือกแบบฟอร์ม';
    const d = $('#dirtyInfo');
    d.textContent = dirty ? '● มีการแก้ไขที่ยังไม่ได้บันทึกงาน (JSON)' : (tpl ? '✓ บันทึกงานแล้ว / ยังไม่มีการแก้ไข' : '');
    d.className = dirty ? 'dirty' : 'clean';
    for (const id of ['#btnSaveJson', '#btnExport']) $(id).disabled = !tpl;
    document.querySelectorAll('#tabs button').forEach(b => { b.disabled = !tpl && b.dataset.tab !== 'start'; b.classList.toggle('active', b.dataset.tab === tab); });
  }

  // ---------------- routing ----------------
  const TABS = ['start', 'basic', 'systems', 'scope', 'controls', 'findings', 'reports', 'check'];
  // ใน URL ใช้ชื่อสั้นของ sheet (D1, D2.8 …) แทนชื่อเต็ม ("4. D1")
  const shortOf = name => String(name).replace(/^4\.\s*/, '');
  const sheetFromShort = sh => tpl && (tpl.ctlSheets.find(x => x.short === sh || x.name === sh) || {}).name;
  function routeKey(t, s) { return t === 'controls' ? `#/controls/${encodeURIComponent(shortOf(s))}` : `#/${t}`; }
  function parseHash() {
    const m = /^#\/([a-z]+)(?:\/(.+))?$/.exec(location.hash);
    return m ? [m[1], m[2] ? decodeURIComponent(m[2]) : null] : ['start', null];
  }
  /** เปลี่ยนหน้าโดยเพิ่ม history entry — ปุ่มย้อน/ไปข้างหน้าของเบราว์เซอร์และเมาส์จึงทำงานในแอป */
  function navigate(t, s = null, opts = {}) {
    if (t === 'controls') s = s || ctlSheet || (tpl && tpl.ctlSheets[0].name);
    const key = routeKey(t, s);
    pendingNav = { key, scroll: opts.scroll || 'top', then: opts.then || null };
    if (location.hash === key || (key === '#/start' && !location.hash)) applyRoute();
    else location.hash = key;
  }
  function go(newTab) { navigate(newTab); }
  function applyRoute() {
    let [t, s] = parseHash();
    if (!TABS.includes(t) || (!tpl && t !== 'start')) { t = 'start'; s = null; if (location.hash && location.hash !== '#/start') history.replaceState(null, '', '#/start'); }
    if (t === 'controls') s = sheetFromShort(s) || tpl.ctlSheets[0].name;
    const key = routeKey(t, s);
    if (currentKey && currentKey !== key) {
      scrollMemo[currentKey] = window.scrollY;
      if (tab === 'controls' && ctlSheet) {
        lastCtlSheet = ctlSheet;
        // นับว่า "ผ่านแล้ว" เฉพาะตอนเดินหน้าไปหน้าที่อยู่ถัดไปในลำดับ (ย้อนกลับไปดูหน้าก่อนไม่นับ)
        const seq = pageSeq();
        const from = seq.findIndex(([a, b]) => a === 'controls' && b === ctlSheet);
        const to = seq.findIndex(([a, b]) => a === t && (a !== 'controls' || b === s));
        if (to > from) onLeaveSheet(ctlSheet, leaveViaNext);
      }
    }
    leaveViaNext = false;
    if (drawer) closeDrawer('navigate');
    tab = t;
    if (t === 'controls') ctlSheet = s;
    currentKey = key;
    const nav = pendingNav && pendingNav.key === key ? pendingNav : { scroll: 'restore' };
    pendingNav = null;
    updateHeader();
    render();
    if (nav.then) nav.then();
    else window.scrollTo(0, nav.scroll === 'restore' ? (scrollMemo[key] || 0) : 0);
  }

  // ---------------- render dispatcher ----------------
  function render() {
    const main = $('#main');
    main.replaceChildren();
    const fn = { start: renderStart, basic: renderBasic, systems: renderSystems, scope: renderScope, controls: renderControls, findings: renderFindings, reports: renderReports, check: renderCheck }[tab];
    main.append(fn());
    const nav = bottomNav();
    if (nav) main.append(nav);
  }

  // ---------------- ปุ่มก่อนหน้า / ถัดไป ท้ายหน้า ----------------
  const TAB_LABEL = { start: 'เริ่มต้น', basic: '1. ข้อมูลทั่วไป', systems: '2. ระบบ IT', scope: '3. ขอบเขต', findings: '5. Finding', reports: '6. รายงาน', check: 'ตรวจความครบถ้วน / Export' };
  function pageSeq() {
    const seq = [['start'], ['basic'], ['systems'], ['scope']];
    for (const sh of tpl.ctlSheets) seq.push(['controls', sh.name]);
    seq.push(['findings'], ['reports'], ['check']);
    return seq;
  }
  function pageLabel([t, s]) {
    if (t !== 'controls') return TAB_LABEL[t];
    const sh = tpl.ctlSheets.find(x => x.name === s);
    return `4. Controls ${sh.short}`;
  }
  function goPage([t, s], scroll = 'top') { navigate(t, s, { scroll }); }
  function bottomNav() {
    if (!tpl) return null;
    const seq = pageSeq();
    const cur = tab === 'controls' ? (ctlSheet || tpl.ctlSheets[0].name) : null;
    const idx = seq.findIndex(([t, s]) => t === tab && (t !== 'controls' || s === cur));
    if (idx < 0) return null;
    let prev = seq[idx - 1];
    const next = seq[idx + 1];
    // จากหน้า Finding: ย้อนกลับไป Controls sheet ที่เปิดล่าสุด ตำแหน่งเดิม
    const fromFindings = tab === 'findings' && lastCtlSheet;
    if (fromFindings) prev = ['controls', lastCtlSheet];
    const prevLabel = fromFindings ? `4. Controls (ล่าสุด: ${tpl.ctlSheets.find(x => x.name === lastCtlSheet).short})` : prev && pageLabel(prev);
    return h('nav', { class: 'pager' },
      prev ? h('button', { class: 'btn', onclick: () => goPage(prev, fromFindings ? 'restore' : 'top') }, '← ', prevLabel) : h('span'),
      h('span', { class: 'muted small' }, `${idx + 1} / ${seq.length}`),
      next ? h('button', { class: 'btn primary', onclick: () => { leaveViaNext = true; goPage(next); } }, pageLabel(next), ' →') : h('span'));
  }

  // ---------------- input builders ----------------
  function selectEl(options, value, onChange, blank = '— เลือก —') {
    const sel = h('select', { onchange: e => onChange(e.target.value) },
      blank === null ? null : h('option', { value: '' }, blank),
      (options || []).map(o => h('option', { value: o }, clean(o))));
    if (value && !(options || []).includes(value)) sel.append(h('option', { value }, value + ' (ค่าที่ไม่อยู่ในรายการ)'));
    sel.value = value || '';
    return sel;
  }
  let dlSeq = 0;
  /** ช่องวันที่/เดือน — ถ้าค่าที่มีอยู่อ่านไม่ได้ ให้แสดงค่าเดิมใต้ช่อง เพราะช่องวันที่ของเบราว์เซอร์จะขึ้นว่างเฉย ๆ */
  function dateInput(type, value, onChange) {
    const bad = !!value && !okDate(value, type);
    let note = null;
    const drop = () => { if (note) note.remove(); };
    const inp = h('input', { type, value: bad ? '' : value || '', onchange: e => { onChange(e.target.value); drop(); }, placeholder: type === 'month' ? 'YYYY-MM' : null });
    if (!bad) return inp;
    note = h('small', { class: 'warn-text' }, `ค่าเดิม "${trunc(value, 60)}" อ่านเป็น${type === 'month' ? 'เดือน/ปี' : 'วันที่'}ไม่ได้ `,
      h('button', { type: 'button', class: 'linkbtn', onclick: e => { e.preventDefault(); onChange(''); drop(); inp.focus(); } }, 'ลบค่าเดิม'));
    return h('span', { class: 'dl' }, inp, note);
  }
  function inputFor(type, value, onChange, opts = {}) {
    // ช่องบรรทัดเดียวของเบราว์เซอร์ตัดการขึ้นบรรทัดทิ้งเมื่อแก้ไข จึงใช้ช่องหลายบรรทัดเมื่อค่าเดิมมีหลายบรรทัด
    if (['text', 'email', 'datalist'].includes(type) && /[\r\n]/.test(value || '')) type = 'textarea';
    switch (type) {
      case 'list': return selectEl(opts.options, value, onChange);
      case 'datalist': {
        const id = 'dl' + (dlSeq++);
        return h('span', { class: 'dl' },
          h('input', { type: 'text', list: id, value: value || '', oninput: e => onChange(e.target.value), placeholder: opts.placeholder || 'พิมพ์เพื่อค้นหา หรือพิมพ์ชื่อเอง' }),
          h('datalist', { id }, (opts.options || []).map(o => h('option', { value: o }))));
      }
      case 'textarea': return h('textarea', { rows: opts.rows || 3, oninput: e => onChange(e.target.value), placeholder: opts.placeholder || '' }, value || '');
      case 'date': case 'month': return dateInput(type, value, onChange);
      case 'taxid': return h('input', { type: 'text', inputmode: 'numeric', maxlength: 13, value: value || '', placeholder: '13 หลัก', oninput: e => { e.target.value = e.target.value.replace(/\D/g, ''); onChange(e.target.value); } });
      case 'email': return h('input', { type: 'email', value: value || '', oninput: e => onChange(e.target.value) });
      default: return h('input', { type: 'text', value: value || '', oninput: e => onChange(e.target.value), placeholder: opts.placeholder || '' });
    }
  }
  function cellInput(sheet, ref, type, opts = {}) {
    return inputFor(type, getVal(sheet, ref), v => { setVal(sheet, ref, v); if (opts.after) opts.after(v); }, opts);
  }
  function cellTag(sheet, ref) { return h('span', { class: 'cellref', title: 'ตำแหน่งเซลล์ในไฟล์ ก.ล.ต.' }, `${sheet}!${ref}`); }

  // ---------------- tab: start ----------------
  function currentFileCard(E) {
    const m = tplMeta || { meta: {}, revision: {} };
    const rev = m.revision || {};
    const isEmbedded = tplSource === 'embedded';
    const sameAsEmbedded = E && m.sha256 === E.sha256;
    const verdict = rev.status === 'latest'
      ? h('p', { class: 'ok-text' }, `✓ ${rev.label} — ตรงกับฉบับที่ฝังไว้${!isEmbedded && sameAsEmbedded ? ' (เป็นไฟล์ต้นฉบับเดียวกันทุก byte)' : ''}`)
      : rev.status === 'older'
        ? h('div', { class: 'rev-warn' },
          h('strong', {}, `⚠ แบบฟอร์ม${rev.label}`), h('p', {}, rev.detail),
          h('p', {}, 'แนะนำให้ย้ายข้อมูลไปใช้แบบฟอร์มฉบับที่ฝังไว้ (ช่องกรอกเหมือนกันทุกช่อง ข้อมูลไม่หาย) แล้ว Export ใหม่ก่อนส่ง'),
          h('button', { class: 'btn primary small', onclick: migrateToEmbedded }, 'ย้ายข้อมูลไปแบบฟอร์มฉบับ 22 ก.ย. 2026'))
        : h('div', { class: 'rev-warn' }, h('strong', {}, `⚠ ${rev.label || 'ตรวจฉบับไม่ได้'}`), rev.detail ? h('p', {}, rev.detail) : null);
    return h('div', { class: 'card current' },
      h('div', { class: 'cur-head' },
        h('strong', {}, 'กำลังใช้: '), isEmbedded ? `แบบฟอร์มที่ฝังไว้ (${tplFileName})` : `ไฟล์ ${tplFileName}`,
        ` — ${tpl.controls.length} controls ใน ${tpl.ctlSheets.length} sheets`,
        h('button', { class: 'btn small primary', onclick: () => go('basic') }, 'ไปกรอกแท็บ 1 →')),
      isEmbedded ? null : h('dl', { class: 'srcinfo' },
        h('dt', {}, 'SHA-256'), h('dd', { class: 'mono' }, m.sha256 || '(เบราว์เซอร์คำนวณไม่ได้)'),
        h('dt', {}, 'สร้างเมื่อ'), h('dd', {}, fmtDT(m.meta.created)),
        h('dt', {}, 'แก้ไขล่าสุด'), h('dd', {}, fmtDT(m.meta.modified), m.meta.lastModifiedBy ? ` โดย ${m.meta.lastModifiedBy}` : '',
          h('div', { class: 'muted small' }, 'metadata นี้เปลี่ยนทุกครั้งที่มีคนกด Save ใน Excel — ไฟล์ที่ Export จากแอปนี้คง metadata เดิมของแบบฟอร์มไว้ · การบอกฉบับด้านล่างดูจากสูตรในไฟล์ ไม่ได้ดูจากวันที่'))),
      verdict);
  }
  function renderStart() {
    const E = typeof EMBEDDED_TEMPLATE !== 'undefined' ? EMBEDDED_TEMPLATE : null;
    const fileInput = h('input', { type: 'file', accept: '.xlsx', id: 'tplFile', hidden: true, onchange: e => { if (e.target.files[0]) loadTemplateFile(e.target.files[0]); e.target.value = ''; } });
    const status = tpl ? currentFileCard(E) : null;
    const embedCheckEl = h('span', { class: 'hashcheck' });
    const paintCheck = () => {
      if (!embeddedCheck) embedCheckEl.replaceChildren('กำลังตรวจ hash…');
      else embedCheckEl.replaceChildren(h('span', { class: embeddedCheck.ok ? 'ok-text' : 'warn-text' }, embeddedCheck.ok ? '✓ ตรวจแล้ว: SHA-256 ของไฟล์ที่ฝังไว้ตรงกับค่าที่ระบุ' : '✗ SHA-256 ไม่ตรง — ไฟล์ที่ฝังไว้อาจถูกแก้ไข'));
    };
    if (E && !embeddedCheck) embeddedBuffer().catch(() => {}).finally(paintCheck);
    paintCheck();
    const embedInfo = E ? h('dl', { class: 'srcinfo' },
      h('dt', {}, 'ไฟล์'), h('dd', {}, `${E.fileName} (${E.size.toLocaleString()} bytes)`),
      h('dt', {}, 'ที่มา'), h('dd', { class: 'mono' }, E.source),
      h('dt', {}, 'สร้างเมื่อ'), h('dd', {}, fmtDT(E.created), h('span', { class: 'muted small' }, ' (metadata ในไฟล์)')),
      h('dt', {}, 'แก้ไขล่าสุด'), h('dd', {}, h('strong', {}, fmtDT(E.modified)), h('span', { class: 'muted small' }, ' (metadata ในไฟล์ — ใช้บอกฉบับ เพราะประกาศไม่ได้ระบุวันที่)')),
      h('dt', {}, 'SHA-256'), h('dd', { class: 'mono' }, E.sha256),
      h('dt', {}, ''), h('dd', {}, embedCheckEl)) : null;
    const option = (num, title, desc, btn) => h('div', { class: 'card option' },
      h('div', { class: 'opt-num' }, num),
      h('div', { class: 'opt-body' }, h('h3', {}, title), h('p', { class: 'muted' }, desc), btn));
    return h('section', { class: 'page' },
      h('h2', {}, 'เริ่มต้นใช้งาน'),
      status,
      option('①', 'เริ่มใหม่จากแบบฟอร์มเปล่าของ ก.ล.ต.',
        E ? 'ใช้แบบฟอร์มต้นฉบับที่ฝังไว้ในแอป ไม่ต้องหาไฟล์เอง — ไฟล์ไม่ถูกแก้ไขใด ๆ ตรวจเทียบกับไฟล์จากเว็บไซต์ ก.ล.ต. ได้ด้วย SHA-256 ด้านล่าง'
          : 'ไม่พบแบบฟอร์มที่ฝังไว้',
        h('div', {}, embedInfo, h('button', { class: 'btn primary', disabled: !E, onclick: startBlank }, 'เริ่มจากแบบฟอร์มเปล่า'))),
      option('②', 'ทำต่อจากไฟล์ xlsx ที่กรอกไว้แล้ว',
        'เลือกไฟล์แบบรายงานที่เคย Export จากหน้านี้ (หรือกรอกใน Excel) — ค่าที่กรอกไว้จะถูกดึงขึ้นมา และไฟล์นี้จะเป็นฐานตอน Export · ใช้ทางนี้ด้วยถ้า ก.ล.ต. ออกแบบฟอร์มฉบับแก้ไขใหม่',
        h('span', {}, fileInput, h('button', { class: 'btn', onclick: () => $('#tplFile').click() }, 'เลือกไฟล์ .xlsx…'))),
      option('③', 'ทำต่อจากงานที่บันทึกไว้ (JSON)',
        'ไฟล์ JSON เก็บทั้งค่าที่กรอกและบันทึกส่วนตัว (working note, evidence ref, สถานะ finding) — ถ้ายังไม่ได้เลือกแบบฟอร์ม แอปจะใช้แบบฟอร์มที่ฝังไว้เป็นฐานให้อัตโนมัติ · ถ้าเลือกไฟล์ทาง ② ไว้แล้ว JSON จะถูกโหลดทับบนไฟล์นั้น',
        h('button', { class: 'btn', onclick: () => $('#jsonFile').click() }, 'เลือกไฟล์ JSON…')),
      option('④', 'รวมงานจากทีม (JSON)',
        'แบ่งกันตรวจหลายคน: แต่ละคนเริ่มจากแบบฟอร์มเปล่า ทำเฉพาะ Controls และ Finding ส่วนของตัวเอง แล้วส่ง JSON ให้ audit lead — lead เลือกไฟล์ของทุกคนที่นี่ (เปิดงานหลักไว้ก่อน หรือเลือกไฟล์งานหลักรวมมาด้วยก็ได้) ทำซ้ำได้ทุกวัน แอปใช้ของที่แก้ล่าสุดและแสดงสรุปก่อนยืนยัน · ควรรวมให้ครบก่อนดำเนินการต่อ',
        h('div', {}, h('button', { class: 'btn', onclick: () => $('#mergeFiles').click() }, 'เลือกไฟล์ JSON ของทีม…'),
          mergeUndo ? [' ', h('button', { class: 'btn danger', onclick: undoMerge }, 'ย้อนการรวมครั้งล่าสุด')] : null)),
      option('⑤', 'เปิดผลตรวจปีก่อนเป็นข้อมูลอ้างอิง (xlsx)',
        'ใช้ดูเทียบรายข้อและติดตาม Finding ปีก่อน — อ่านอย่างเดียว ไม่เติมเป็นคำตอบของปีนี้ และไม่ถูกเขียนลงไฟล์ Excel ที่ Export · ผลปีก่อนจะถูกเก็บในไฟล์ JSON ของงานนี้ด้วย', priorBox()),
      h('div', { class: 'card privacy' },
        h('h3', {}, '🔒 ข้อมูลไม่ออกจากเครื่องของคุณ'),
        h('ul', {},
          h('li', {}, 'หน้าเว็บนี้ทำงานในเบราว์เซอร์ทั้งหมด ไม่มี server — โค้ดของแอปไม่มีคำสั่งส่งข้อมูลออก และ Content-Security-Policy ปิดการเชื่อมต่อเบื้องหลังทุกชนิด (connect-src \'none\': fetch / XHR / WebSocket รวมถึงรูปภาพและ form ภายนอก)'),
          h('li', {}, 'สำหรับงานจริง แนะนำใช้ไฟล์ zip ของ release ที่ตรวจแล้วแบบ offline (ดับเบิลคลิก index.html) — หน้า GitHub Pages เปลี่ยนตามโค้ดล่าสุดใน repo เสมอ'),
          h('li', {}, 'ไม่มีการบันทึกข้อมูลในเบราว์เซอร์ (ไม่ใช้ localStorage / IndexedDB / cookie) — ปิดแท็บแล้วข้อมูลหายทันที'),
          h('li', {}, 'เก็บงานด้วยปุ่ม "บันทึกงาน (JSON)" และ "Export xlsx" — ไฟล์ทั้งสองมีข้อมูลการตรวจสอบ ควรเก็บตามนโยบายข้อมูลลับของบริษัท'))));
  }

  // ---------------- ผลตรวจปีก่อน (ข้อมูลอ้างอิง) ----------------
  function priorBox() {
    const inp = h('input', { type: 'file', accept: '.xlsx', id: 'priorFile', hidden: true, onchange: e => { const f = e.target.files[0]; e.target.value = ''; if (f) loadPrior(f); } });
    const pick = h('button', { class: 'btn', onclick: () => inp.click() }, state.prior ? 'เปลี่ยนไฟล์ปีก่อน…' : 'เลือกไฟล์ปีก่อน (.xlsx)…');
    const p = state.prior;
    if (!p) return h('div', {}, inp, pick);
    return h('div', {}, inp,
      h('div', { class: 'prior-sum' },
        priorTag(), h('strong', {}, 'เปิดอยู่'), ` — ${p.file}`,
        h('div', { class: 'muted small' }, `ผลประเมิน ${Object.keys(p.results).length} ข้อ · Finding ${p.findings.length} ข้อ${p.company ? ' · ' + p.company : ''}`),
        p.skipped.length ? h('div', { class: 'warn-text small' }, `⚠ ไม่ได้เทียบ ${p.skipped.length} ข้อที่ข้อความหรือประเภทการวัดผลไม่ตรงกับแบบฟอร์มปีนี้`) : null),
      pick, ' ', h('button', { class: 'btn danger', onclick: removePrior }, 'เอาข้อมูลปีก่อนออก'));
  }
  async function loadPrior(file) {
    try {
      if (!tpl) await loadTemplateBuffer(await embeddedBuffer(), EMBEDDED_TEMPLATE.fileName, 'embedded', true);
      const oldWb = await XL.open(await file.arrayBuffer());
      const oldTpl = await parseTemplate(oldWb);
      const oldState = await readExistingValues(oldWb, oldTpl);
      const next = Prior.fromWorkbook(oldTpl, oldState, tpl, file.name, new Date().toISOString());
      const old = state.prior;
      if (old && old.findings.some(f => f.follow || f.evidence)) {
        if (!confirm('มีผลติดตาม Finding ปีก่อนที่ลงไว้แล้ว — เปลี่ยนไฟล์แล้วจะคงไว้เฉพาะข้อที่ข้อความตรงกัน ดำเนินการต่อ?')) return;
        for (const f of next.findings) {
          const o = old.year === next.year && old.findings.find(x => x.C === f.C && x.E === f.E);
          if (o) Object.assign(f, { follow: o.follow, evidence: o.evidence, fat: o.fat });
        }
      }
      state.prior = next;
      markDirty();
      const mine = clean(getVal(T.basic.sheet, 'C5'));
      if (mine && next.company && mine !== clean(next.company)) toast(`⚠ ชื่อบริษัทในไฟล์ปีก่อน ("${next.company}") ไม่ตรงกับงานนี้ — ตรวจว่าเลือกไฟล์ถูก`, 'error');
      toast(`เปิดผลปี ${next.year} แล้ว — เทียบได้ ${Object.keys(next.results).length} ข้อ · Finding ${next.findings.length} ข้อ`);
      const odd = Object.keys(oldState.bad);
      if (odd.length) toast(`⚠ ผลประเมินในไฟล์ปีก่อน ${odd.length} ข้อไม่ตรงตัวเลือกของแบบฟอร์ม จึงไม่ได้นำมาเทียบ: ${idList(odd)}`, 'error');
      render();
    } catch (err) {
      console.error(err);
      toast('เปิดผลปีก่อนไม่สำเร็จ: ' + err.message, 'error');
    }
  }
  function removePrior() {
    const n = state.prior.findings.filter(f => f.follow || f.evidence).length;
    if (!confirm(`เอาผลตรวจปี ${state.prior.year} ออกจากงานนี้?${n ? `\nผลติดตาม Finding ปีก่อน ${n} ข้อที่ลงไว้จะหายไปด้วย` : ''}\nคำตอบและ Finding ของปีนี้ไม่ถูกแตะ`)) return;
    state.prior = null;
    if (/^prior/.test(filters.status)) filters.status = 'all';
    if (reportKind === 'compare') reportKind = 'summary';
    markDirty(); render();
    toast('เอาข้อมูลปีก่อนออกแล้ว — ไฟล์ JSON ที่เคยบันทึกไว้ยังมีข้อมูลเดิมอยู่');
  }
  const CHANGE = { better: ['▲ ดีขึ้น', 'chg-better'], worse: ['▼ แย่ลง', 'chg-worse'], same: ['เท่าเดิม', ''], na: ['เปลี่ยนเข้า/ออกจาก N/A', ''] };
  /** ป้ายกำกับข้อมูลปีก่อน — มีข้อความเสมอ ไม่ใช้สีอย่างเดียว */
  const priorTag = () => h('span', { class: 'prior-tag' }, `ปีก่อน ${state.prior.year}`);
  const priorOf = c => (state.prior && !c.fixed && state.prior.results[c.id]) || '';
  function priorLine(c, v) {
    const p = state.prior;
    if (!p || !filters.prior || c.fixed) return null;
    const was = priorOf(c), ch = CHANGE[Prior.change(was, v)];
    const fd = p.findings.filter(f => parseIds(f.C).includes(c.id));
    if (!was && !fd.length) return null;
    return h('p', { class: 'prior-line' }, priorTag(), was ? h('span', { class: 'pv ' + resultClass(was) }, was) : 'ไม่มีผล',
      was && ch ? h('span', { class: 'chg ' + ch[1] }, ch[0]) : null,
      fd.map(f => h('button', { class: 'linkbtn', title: trunc(f.E, 200), onclick: () => gotoPrior(f.uid) }, `Finding ปีก่อน${f.F ? ' (' + f.F + ')' : ''}`)));
  }
  function gotoPrior(uid) {
    navigate('findings', null, { then: () => { const el = document.getElementById('pf-' + uid); if (el) { el.closest('details').open = true; el.scrollIntoView({ block: 'center' }); } } });
  }
  /** Finding ปีก่อน: ลงผลติดตามได้ แต่ไม่ปนกับ Finding ของปีนี้และไม่ถูก Export */
  function priorFindings(redraw, wasOpen) {
    const p = state.prior;
    if (!p) return null;
    const box = h('details', { class: 'card prior-find', open: wasOpen === null ? p.findings.some(f => !f.follow) : wasOpen });
    const title = h('summary');
    const paintTitle = () => {
      const left = p.findings.filter(f => !f.follow).length, still = p.findings.filter(f => f.follow && f.follow !== 'verified').length;
      title.replaceChildren(priorTag(), h('strong', {}, p.findings.length ? 'Finding ที่ต้องติดตาม' : 'ไม่มี Finding'),
        ...(!p.findings.length ? [] : [
          left ? h('span', { class: 'badge-pending' }, `เหลือ ${left} ข้อ`) : h('span', { class: 'badge-done' }, '✓ ติดตามครบแล้ว'),
          still ? h('span', { class: 'badge-pending' }, `ยังไม่แก้ / พบซ้ำ ${still} ข้อ`) : null]).filter(Boolean));
    };
    const touch = f => { f.fat = new Date(Math.max(Date.now(), f.fat ? Date.parse(f.fat) + 1 : 0)).toISOString(); markDirty(); paintTitle(); };
    paintTitle();
    box.append(title, h('p', { class: 'hint' }, 'อยู่ใน JSON เท่านั้น ไม่ถูก Export เพราะแบบฟอร์มให้ระบุเฉพาะข้อของรอบปีปัจจุบัน — ถ้าปีนี้ยังพบซ้ำ ให้เปิดเป็น Finding ใหม่ของปีนี้'),
      ...(p.findings.length ? p.findings.map(f => {
        const ids = parseIds(f.C), hits = state.findings.map((x, i) => [x, i]).filter(([x]) => parseIds(x.C).some(id => ids.includes(id)));
        const sel = selectEl(Object.keys(Prior.FOLLOW), f.follow, v => { f.follow = v; touch(f); }, '— ยังไม่ได้ติดตาม —');
        sel.querySelectorAll('option').forEach(o => { if (Prior.FOLLOW[o.value]) o.textContent = Prior.FOLLOW[o.value]; });
        return h('article', { class: 'prior-item', id: 'pf-' + f.uid },
          h('header', {}, h('span', { class: 'chips' }, ids.map(id => tpl.controlsById[id] ? h('button', { class: 'chip', onclick: () => gotoControl(id) }, '→ ' + id) : h('span', { class: 'muted' }, id))),
            f.F ? h('span', { class: 'rating-' + f.F }, `ระดับ ${f.F}`) : null, f.H ? h('span', { class: 'muted small' }, `กำหนดเสร็จ ${f.H}`) : null,
            hits.length ? h('span', { class: 'badge-pending' }, `ปีนี้มี Finding ที่ control เดียวกัน: ${hits.map(([, i]) => '#' + (i + 1)).join(', ')}`) : null),
          h('p', { class: 'pre' }, f.E || '(ไม่มีข้อความ)'),
          f.G ? h('p', { class: 'pre muted small' }, 'แผนแก้ไข: ' + f.G) : null,
          h('div', { class: 'grid' },
            h('label', { class: 'field' }, h('span', { class: 'lbl' }, 'ผลติดตามปีนี้'), sel),
            h('label', { class: 'field wide' }, h('span', { class: 'lbl' }, 'หลักฐานที่ใช้ยืนยัน'), h('input', { type: 'text', value: f.evidence, placeholder: 'เช่น ชื่อไฟล์ วันที่ และตำแหน่งที่ค้นด้วย Ctrl+F ได้', oninput: e => { f.evidence = e.target.value; touch(f); } }))),
          h('button', { class: 'btn small', onclick: () => {
            if (state.findings.length >= T.findings.rows.length) { toast(`แบบฟอร์มรองรับสูงสุด ${T.findings.rows.length} ข้อ`, 'error'); return; }
            const n = newFinding();
            n.C = ids.filter(id => tpl.controlsById[id]).join(', ');
            const first = parseIds(n.C)[0];
            if (first) { n.B = domainFor(first); n.D = topicFor(first); }
            state.findings.push(n); f.follow = 'repeat'; touch(f); redraw();
            toast('เปิด Finding ใหม่ของปีนี้แล้ว — กรอกข้อตรวจพบจากหลักฐานปีนี้ (ไม่ได้คัดลอกข้อความปีก่อน)');
            const el = document.getElementById('fd-' + n.uid); if (el) el.scrollIntoView({ behavior: 'smooth' });
          } }, 'พบซ้ำ → เปิดเป็น Finding ปีนี้'));
      }) : [h('p', { class: 'muted' }, 'ปีก่อนไม่มี Finding')]));
    return box;
  }

  // ---------------- tab: basic ----------------
  function renderBasic() {
    const S = T.basic.sheet;
    const issuesBox = h('div', { class: 'issues', id: 'basicIssues' });
    const page = h('section', { class: 'page' }, h('h2', {}, '1. ข้อมูลพื้นฐานเกี่ยวกับการตรวจสอบ'), issuesBox);
    let rlaWas = companyCol();
    const afterRla = () => { const now = companyCol(); if (now) { offerClearNa(rlaWas, now); rlaWas = now; } refreshBasicIssues(); };
    for (const g of tpl.basicGroups) {
      page.append(h('div', { class: 'card' },
        h('h3', {}, g.title),
        g.note ? h('p', { class: 'muted' }, g.note) : null,
        h('div', { class: 'grid' }, g.fields.map(f =>
          h('label', { class: 'field' + (f.wide ? ' wide' : '') },
            h('span', { class: 'lbl' }, f.label, ' ', cellTag(S, f.ref)),
            cellInput(S, f.ref, f.type, { options: f.options, after: f.ref === 'C26' ? afterRla : refreshBasicIssues }),
            f.hint ? h('small', { class: 'hint' }, f.hint) : null))),
        g.foot ? h('p', { class: 'hint pre' }, g.foot) : null));
    }
    page.append(renderAuditors());
    setTimeout(refreshBasicIssues);
    return page;
  }
  function refreshBasicIssues() {
    const box = $('#basicIssues');
    if (!box) return;
    const list = validate().filter(i => i.tab === 'basic' && i.level !== 'info');
    box.replaceChildren(...(list.length ? [h('strong', {}, 'สิ่งที่ต้องตรวจในแท็บนี้'), h('ul', {}, list.map(i => h('li', { class: i.level }, i.msg)))] : [h('span', { class: 'ok-text' }, '✓ ข้อมูลในแท็บนี้ผ่านเกณฑ์ตรวจเบื้องต้น')]));
  }
  function visibleRowCount(sheet, rows, cols, min = 3) {
    let last = -1;
    rows.forEach((r, i) => { if (cols.some(c => getVal(sheet, c + r))) last = i; });
    return Math.min(rows.length, Math.max(min, last + 2));
  }
  function renderAuditors() {
    const S = T.basic.sheet, A = T.basic.auditors;
    const colsLetters = tpl.auditorCols.map(c => c.col);
    let shown = visibleRowCount(S, A.rows, colsLetters);
    const tbody = h('tbody');
    const addBtn = h('button', { class: 'btn small', onclick: () => { if (shown < A.rows.length) { shown++; draw(); } } }, '+ เพิ่มแถว');
    function draw() {
      tbody.replaceChildren(...A.rows.slice(0, shown).map((r, i) =>
        h('tr', {}, h('td', { class: 'num' }, i + 1),
          tpl.auditorCols.map(c => h('td', {}, cellInput(S, c.col + r, c.type, { options: c.options, after: refreshBasicIssues }))))));
      addBtn.disabled = shown >= A.rows.length;
    }
    draw();
    return h('div', { class: 'card' },
      h('h3', {}, `รายชื่อผู้ตรวจสอบ (สูงสุด ${A.rows.length} คน)`),
      h('div', { class: 'tablewrap' },
        h('table', { class: 'grid-table' },
          h('thead', {}, h('tr', {}, h('th', {}, '#'), tpl.auditorCols.map(c => h('th', {}, c.label)))),
          h('tbody', { class: 'examples' }, tpl.auditorExamples.map(ex => h('tr', {}, h('td', { class: 'num' }, 'ตัวอย่าง'), ex.map(v => h('td', {}, v))))),
          tbody)),
      addBtn);
  }

  // ---------------- tab: systems ----------------
  function renderSystems() {
    const S = T.systems.sheet;
    return h('section', { class: 'page' },
      h('h2', {}, '2. ระบบ IT ที่ใช้ในการประกอบธุรกิจ'),
      tpl.sysNotes.length ? h('div', { class: 'card muted pre' }, tpl.sysNotes.join('\n')) : null,
      tpl.sysGroups.map(g => h('div', { class: 'card' },
        h('h3', {}, g.title, g.limit ? h('span', { class: 'muted small' }, ' ' + g.limit) : null),
        g.desc ? h('p', { class: 'muted' }, g.desc) : null,
        g.example ? h('p', { class: 'hint' }, 'ตัวอย่าง: ' + g.example) : null,
        h('table', { class: 'grid-table sys' },
          h('thead', {}, h('tr', {}, h('th', {}, '#'), h('th', {}, 'Vendor / Product'), g.other ? h('th', {}, 'อื่น ๆ (หากไม่มีใน dropdown)') : null)),
          h('tbody', {}, g.rows.map((r, i) => h('tr', {},
            h('td', { class: 'num' }, i + 1),
            h('td', {}, g.options.length ? cellInput(S, 'B' + r, 'list', { options: g.options }) : cellInput(S, 'B' + r, 'text', { placeholder: 'พิมพ์ชื่อผู้ให้บริการ' })),
            g.other ? h('td', {}, cellInput(S, 'C' + r, 'text')) : null)))))));
  }

  // ---------------- tab: scope ----------------
  function scopeInfo() { return state.scope || (state.scope = freshScopeInfo()); }
  /** ระบบที่ "ควร" อยู่ในขอบเขตตามประเภทธุรกิจที่เลือก — รวมตัวซ้ำระหว่างประเภทเป็นรายการเดียว */
  function recommendedSystems(types = scopeInfo().types) {
    const map = new Map();
    for (const t of tpl.scopeTypes) {
      if (!types.includes(t.name)) continue;
      for (const x of t.systems) {
        if (!map.has(x.system)) map.set(x.system, { system: x.system, option: x.option, sources: [] });
        map.get(x.system).sources.push({ type: t.name, ref: x.ref, desc: x.desc });
      }
    }
    return map;
  }
  const scopeCell = (col, r) => getVal(T.scope.sheet, col + r);
  const scopeRowEmpty = r => !T.scope.cols.some(c => scopeCell(c.col, r));
  const scopeRowOf = system => T.scope.rows.find(r => clean(scopeCell('C', r)) === system);
  function missingSystems() { return [...recommendedSystems().values()].filter(x => !scopeRowOf(x.system)); }
  /** เติมระบบลงแถวว่างแรก (เฉพาะช่อง C) — ไม่ทับแถวที่มีข้อมูล · คืน false ถ้าตารางเต็ม */
  function addScopeSystem(x) {
    if (scopeRowOf(x.system)) return true;
    const r = T.scope.rows.find(scopeRowEmpty);
    if (!r) return false;
    setVal(T.scope.sheet, 'C' + r, x.option);
    const info = scopeInfo();
    if (!info.auto.includes(x.system)) info.auto.push(x.system);
    return true;
  }
  /** ลบแถวแล้วเลื่อนแถวล่างขึ้นมา (เฉพาะคอลัมน์ที่กรอก B–G ไม่แตะเลขลำดับในคอลัมน์ A) */
  function removeScopeRow(r) {
    const rows = T.scope.rows, S = T.scope.sheet;
    const system = clean(scopeCell('C', r));
    for (let i = rows.indexOf(r); i < rows.length; i++) {
      for (const c of T.scope.cols) setVal(S, c.col + rows[i], i + 1 < rows.length ? getVal(S, c.col + rows[i + 1]) : '');
    }
    const info = scopeInfo();
    if (!scopeRowOf(system)) info.auto = info.auto.filter(x => x !== system);
  }
  function toggleScopeType(name, on) {
    const info = scopeInfo();
    const before = recommendedSystems();
    info.types = tpl.scopeTypes.map(t => t.name).filter(n => n === name ? on : info.types.includes(n));
    markDirty();
    const after = recommendedSystems();
    if (on) {
      const added = [], full = [];
      for (const x of after.values()) {
        if (before.has(x.system) || scopeRowOf(x.system)) continue; // มีในตารางแล้ว หรือผู้ใช้เคยลบออกเอง
        (addScopeSystem(x) ? added : full).push(x.system);
      }
      if (added.length) toast(`เติมระบบที่ควรอยู่ในขอบเขต ${added.length} รายการ — กรอกรายละเอียดของแต่ละระบบต่อได้เลย`);
      if (full.length) toast(`ตารางเต็ม ${T.scope.rows.length} แถว — ยังไม่ได้เติม: ${full.join(', ')}`, 'error');
      return;
    }
    let kept = 0;
    for (const x of before.values()) {
      if (after.has(x.system)) continue;
      const rows = T.scope.rows.filter(r => clean(scopeCell('C', r)) === x.system);
      const untouched = rows.find(r => T.scope.cols.every(c => c.col === 'C' || !scopeCell(c.col, r)));
      if (untouched && info.auto.includes(x.system)) { removeScopeRow(untouched); if (rows.length > 1) kept++; }
      else if (rows.length) kept++;
      info.auto = info.auto.filter(n => n !== x.system);
    }
    if (kept) toast(`คงระบบไว้ในตาราง ${kept} รายการ เพราะกรอกรายละเอียดหรือเพิ่มเองไว้แล้ว — ลบเองได้ที่ปุ่ม "ลบ"`, 'warn');
  }
  const shortType = n => { const m = /^\[([^\]]+)\]/.exec(n); return m ? m[1] : n; };

  function renderScope() {
    const S = T.scope.sheet, SC = T.scope;
    const letters = tpl.scopeCols.map(c => c.col);
    let shown = visibleRowCount(S, SC.rows, letters);
    const tbody = h('tbody'), missingBox = h('div'), noteBox = h('div');
    let painters = [];
    const addBtn = h('button', { class: 'btn small', onclick: () => { if (shown < SC.rows.length) { shown++; draw(); } } }, '+ เพิ่มระบบ');

    function useDesc(r, desc) {
      const cur = scopeCell('G', r);
      if (cur && cur !== desc && !confirm('ช่องฟังก์ชันงานมีข้อความอยู่แล้ว — แทนที่ด้วยคำอธิบายของ ก.ล.ต.?')) return;
      setVal(S, 'G' + r, desc);
      draw();
    }
    /** remark ใต้ประเภทระบบ (C) และปุ่มใต้ฟังก์ชันงาน (G) — แสดงบนหน้าจอเท่านั้น ไม่เขียนลงไฟล์ */
    function paintRow(r, cBox, gBox) {
      const rec = recommendedSystems().get(clean(scopeCell('C', r)));
      cBox.replaceChildren(); gBox.replaceChildren();
      if (!rec) return;
      const descs = [...new Set(rec.sources.map(x => x.desc).filter(Boolean))];
      cBox.append(h('div', { class: 'rec-note' },
        h('strong', {}, rec.system),
        h('div', {}, 'ระบบที่', h('u', {}, 'ควร'), 'อยู่ในขอบเขตตาม ก.ล.ต.'),
        rec.sources.map(x => h('div', {}, `${shortType(x.type)} · `, h('span', { class: 'cellref' }, x.ref)))));
      gBox.append(h('div', { class: 'rec-note' }, descs.map(d => h('div', { class: 'rec-desc' },
        h('span', {}, descs.length > 1 ? h('strong', {}, rec.sources.filter(x => x.desc === d).map(x => shortType(x.type)).join(', ') + ': ') : 'คำอธิบายของ ก.ล.ต.: ', d), ' ',
        h('button', { class: 'linkbtn', onclick: () => useDesc(r, d) }, 'ใช้คำอธิบายนี้')))));
    }
    function paintMissing() {
      const info = scopeInfo(), list = missingSystems();
      missingBox.replaceChildren(...(list.length ? [h('div', { class: 'card scope-missing' },
        h('h3', {}, `ระบบแนะนำที่ไม่ได้นำเข้าขอบเขต (${list.length})`),
        h('p', { class: 'hint' }, 'ก.ล.ต. ใช้คำว่า "ที่ควร" จึงไม่บังคับ — ใส่เหตุผลไว้อ้างอิงได้ (เก็บใน JSON เท่านั้น ไม่ถูก export ลงไฟล์ ก.ล.ต.)'),
        list.map(x => h('div', { class: 'miss-row' },
          h('div', {}, h('strong', {}, x.system), h('div', { class: 'muted small' }, x.sources.map(y => `${shortType(y.type)} · ${y.ref}`).join(' / '))),
          h('input', { type: 'text', value: info.reasons[x.system] || '', placeholder: 'เหตุผล เช่น บริษัทไม่มีระบบนี้', 'aria-label': 'เหตุผลที่ไม่นำเข้าขอบเขต: ' + x.system,
            oninput: e => { if (e.target.value) info.reasons[x.system] = e.target.value; else delete info.reasons[x.system]; markDirty(); } }),
          h('button', { class: 'btn small', onclick: () => {
            if (!addScopeSystem(x)) { toast(`ตารางเต็ม ${SC.rows.length} แถว`, 'error'); return; }
            refit(); draw();
          } }, '+ เพิ่มเข้าขอบเขต'))))] : []));
    }
    function paintNotes() {
      const notes = tpl.scopeTypes.filter(t => scopeInfo().types.includes(t.name)).flatMap(t => t.notes.map(n => ({ t, n })));
      noteBox.replaceChildren(...notes.map(({ t, n }) => h('p', { class: 'rec-note' }, h('strong', {}, t.name + ': '), n.system, n.desc ? ` (${n.desc})` : '', ' ', h('span', { class: 'cellref' }, n.ref))));
    }
    function repaint() { painters.forEach(f => f()); paintMissing(); }
    function refit() { shown = visibleRowCount(S, SC.rows, letters); }
    function removeRow(r) {
      const hasDetail = SC.cols.some(c => c.col !== 'C' && scopeCell(c.col, r));
      if (hasDetail && !confirm(`ลบระบบแถวที่ ${SC.rows.indexOf(r) + 1} พร้อมรายละเอียดที่กรอกไว้?`)) return;
      if (scopeRowEmpty(r) && SC.rows.indexOf(r) >= shown - 1) shown = Math.max(1, shown - 1);
      else { removeScopeRow(r); shown = Math.max(1, shown - 1); }
      draw();
    }
    function draw() {
      painters = [];
      tbody.replaceChildren(...SC.rows.slice(0, shown).map((r, i) => {
        const cBox = h('div'), gBox = h('div');
        painters.push(() => paintRow(r, cBox, gBox));
        return h('tr', {},
          h('td', { class: 'num' }, i + 1, h('div', {}, h('button', { class: 'linkbtn danger small', title: 'ลบแถวนี้', 'aria-label': `ลบระบบแถวที่ ${i + 1}`, onclick: () => removeRow(r) }, 'ลบ'))),
          tpl.scopeCols.map(c => h('td', {},
            cellInput(S, c.col + r, c.type, { options: c.options, rows: 2, after: c.col === 'C' ? repaint : null }),
            c.col === 'C' ? cBox : c.col === 'G' ? gBox : null)));
      }));
      addBtn.disabled = shown >= SC.rows.length;
      repaint();
    }
    draw(); paintNotes();
    const picker = tpl.scopeTypes.length ? h('div', { class: 'card' },
      h('h3', {}, 'ประเภทธุรกิจที่ตรวจ'),
      h('p', { class: 'hint' }, 'เลือกได้มากกว่า 1 ประเภท — แอปจะเติมระบบที่', h('u', {}, 'ควร'), `อยู่ในขอบเขตตาม sheet "${T.criticalSystems.sheet}" ลงตารางให้ โดยไม่ทับแถวที่กรอกไว้ · ลบระบบที่บริษัทไม่มีออกได้ · ประเภทที่เลือกเก็บใน JSON เท่านั้น (แบบฟอร์มไม่มีช่องนี้)`),
      h('div', { class: 'type-list' }, tpl.scopeTypes.map(t => h('label', {},
        h('input', { type: 'checkbox', checked: scopeInfo().types.includes(t.name), onchange: e => { toggleScopeType(t.name, e.target.checked); refit(); draw(); paintNotes(); } }),
        h('span', {}, t.name, t.systems.length ? h('span', { class: 'muted small' }, ` ${t.systems.length} ระบบ`) : null)))),
      noteBox) : null;
    return h('section', { class: 'page' },
      h('h2', {}, '3. ระบบ IT ที่อยู่ในขอบเขตของการตรวจสอบ'),
      tpl.scopeNote ? h('div', { class: 'card muted pre' }, tpl.scopeNote) : null,
      picker,
      h('div', { class: 'card' },
        h('div', { class: 'tablewrap' },
          h('table', { class: 'grid-table scope' },
            h('thead', {}, h('tr', {}, h('th', {}, '#'), tpl.scopeCols.map(c => h('th', {}, c.label)))),
            h('tbody', { class: 'examples' }, tpl.scopeExamples.map(ex => h('tr', {}, h('td', { class: 'num' }, 'ตัวอย่าง'), ex.map(v => h('td', {}, v))))),
            tbody)),
        addBtn),
      missingBox);
  }

  // ---------------- tab: controls ----------------
  function renderControls() {
    if (!ctlSheet) ctlSheet = tpl.ctlSheets[0].name;
    const sh = tpl.ctlSheets.find(s => s.name === ctlSheet);
    const page = h('section', { class: 'page controls-page' });
    const nav = h('nav', { class: 'subnav', id: 'ctlNav' });
    drawCtlNav(nav);
    const col = rlaCol();
    const rlaLabel = getVal(T.basic.sheet, 'C26');
    const filterBar = h('div', { class: 'filterbar' },
      h('label', {}, 'ระดับ RLA ',
        selectEl(['auto', 'H', 'M', 'L', 'S', 'all'], filters.rla, v => { filters.rla = v || 'auto'; render(); }, null)),
      h('span', { class: 'muted small' }, filters.rla === 'auto' ? (rlaLabel ? `(ตามแท็บ 1: ${rlaLabel})` : '(ยังไม่เลือก RLA ในแท็บ 1 → แสดงทั้งหมด)') : ''),
      h('label', {}, 'สถานะ ',
        selectEl(['all', 'todo', 'gap', 'done', ...(state.prior ? ['priorGap', 'priorChg'] : [])], filters.status, v => { filters.status = v || 'all'; render(); }, null)),
      h('input', { type: 'search', placeholder: 'ค้นหา ID / ข้อความ', value: filters.q, oninput: e => { filters.q = e.target.value; drawList(); } }),
      h('button', { class: 'btn small', title: 'ใส่ N/A ให้ข้อที่ไม่อยู่ในระดับ RLA ของบริษัท (เฉพาะข้อที่ยังว่าง ทุก sheet)', onclick: fillNaForNonApplicable }, 'ใส่ N/A ข้อนอกระดับ RLA'));
    if (state.prior) filterBar.append(h('label', { title: 'ปิดไว้ก่อนได้ ถ้าอยากประเมินโดยไม่เห็นผลปีก่อน' }, h('input', { type: 'checkbox', checked: filters.prior, onchange: e => { filters.prior = e.target.checked; drawList(); } }), ` แสดงผลปี ${state.prior.year}`));
    const remarks = h('div', { id: 'ctlRemarks' });
    // ป้ายตัวเลือกที่อ่านง่าย
    const lbl = { priorGap: 'ปีก่อนยังไม่ถึง Yes / M3', priorChg: 'ผลเปลี่ยนจากปีก่อน', auto: 'ตามแท็บ 1', H: 'สูง (H)', M: 'ปานกลาง (M)', L: 'ต่ำ (L)', S: 'ขนาดเล็ก (S)', all: 'แสดงทั้งหมด', todo: 'ยังไม่ประเมิน', gap: 'No / Partial / M1–M2', done: 'ประเมินแล้ว' };
    filterBar.querySelectorAll('option').forEach(o => { if (lbl[o.value]) o.textContent = lbl[o.value]; });

    const list = h('div', { class: 'ctl-list', id: 'ctlList' });
    function drawList() {
      const q = filters.q.trim().toLowerCase();
      const out = [h('h2', {}, sh.short + ' — ' + sh.title)];
      let lastHeader = null, shownCount = 0;
      for (const it of sh.items) {
        if (it.kind === 'h') { lastHeader = it; continue; }
        const c = it.ctl, v = ctlValue(c);
        if (!isApplicable(c, col)) continue;
        if (filters.status === 'todo' && (v || c.fixed)) continue;
        if (filters.status === 'gap' && !isGap(v)) continue;
        if (filters.status === 'done' && !v) continue;
        if (filters.status === 'priorGap' && !Prior.notFull(priorOf(c))) continue;
        if (filters.status === 'priorChg' && !['better', 'worse', 'na'].includes(Prior.change(priorOf(c), v))) continue;
        if (q && !(c.id.toLowerCase().includes(q) || c.text.toLowerCase().includes(q) || (state.notes[c.id] && JSON.stringify(state.notes[c.id]).toLowerCase().includes(q)))) continue;
        if (lastHeader) { out.push(h('h' + (lastHeader.level + 1), { class: 'sec-h' }, lastHeader.text)); lastHeader = null; }
        out.push(controlCard(c));
        shownCount++;
      }
      if (!shownCount) out.push(h('p', { class: 'muted' }, 'ไม่มี control ที่ตรงกับตัวกรอง'));
      list.replaceChildren(...out);
    }
    drawList();
    page.append(nav, h('div', { class: 'ctl-main' }, filterBar, remarks, list));
    drawRemarks(remarks);
    return page;
  }
  /** กล่อง Remarks แบบเดียวกับ Excel (เช่น 4. D1!K42:K43) — แสดงเมื่อ sheet ผ่านแล้วแต่ยังมีข้อค้าง */
  function drawRemarks(box = $('#ctlRemarks')) {
    if (!box || !ctlSheet) return;
    const sh = tpl.ctlSheets.find(x => x.name === ctlSheet);
    const pend = visited.has(sh.name) ? pendingOf(sh) : [];
    if (!pend.length) { box.replaceChildren(); box.className = ''; return; }
    box.className = 'remarks';
    box.replaceChildren(
      h('strong', {}, `โปรดระวัง ท่านยังไม่ได้บันทึกผลการประเมินในข้อดังนี้ (${pend.length} ข้อ)`),
      h('div', { class: 'chips' }, pend.map(c => h('button', { class: 'chip warn', onclick: () => scrollToControl(c.id) }, c.id))));
  }
  function drawCtlNav(nav = $('#ctlNav')) {
    if (!nav) return;
    nav.replaceChildren(...tpl.ctlSheets.map(sh => {
      const p = sheetProgress(sh);
      const gaps = sh.controls.filter(c => isGap(ctlValue(c))).length;
      const pend = visited.has(sh.name) ? pendingOf(sh).length : 0;
      return h('button', { class: (sh.name === ctlSheet ? 'active ' : '') + (p.total && p.done === p.total ? 'complete' : ''), onclick: () => navigate('controls', sh.name) },
        h('span', { class: 'nm' }, sh.short),
        h('span', { class: 'pg' }, `${p.done}/${p.total}`),
        pend ? h('span', { class: 'pendcount', title: 'ยังไม่ประเมิน' }, `ค้าง ${pend}`) : null,
        gaps ? h('span', { class: 'gapcount', title: 'จำนวนข้อ No/Partial/M1/M2' }, gaps) : null);
    }));
  }
  function controlCard(c) {
    const card = h('article', { class: 'ctl', id: 'ctl-' + c.id.replace(/\W+/g, '_') });
    const answer = v => { setResult(c, v); paint(); drawCtlNav(); drawRemarks(); };
    function paint() {
      // การ์ดวาดใหม่ทั้งใบ → จำโฟกัสและกล่องที่เปิดอยู่ไว้คืนหลังวาด
      const act = card.contains(document.activeElement) ? document.activeElement.dataset.k : '';
      const wasOpen = {};
      card.querySelectorAll('details').forEach(d => { wasOpen[d.dataset.k] = d.open; });
      const v = ctlValue(c);
      const col = companyCol();
      const unanswered = visited.has(c.sheet) && !c.fixed && !v && (!col || c.appl[col]);
      card.className = 'ctl ' + resultClass(v) + (isApplicable(c) ? '' : ' notappl') + (unanswered ? ' unanswered' : '') + (drawer && drawer.control === c ? ' drawer-src' : '');
      const opts = ctlOptions(c), bad = c.fixed ? '' : badOf(c);
      const note = state.notes[c.id] || {};
      const linked = findingsForControl(c.id);
      const badges = ['H', 'M', 'L', 'S'].map(k => h('span', { class: 'badge' + (c.appl[k] ? ' on' : ''), title: { H: 'RLA สูง', M: 'RLA ปานกลาง', L: 'RLA ต่ำ', S: 'ผู้ประกอบธุรกิจขนาดเล็ก (Cyber Hygiene)' }[k] }, k));
      card.replaceChildren(...[
        h('header', {},
          h('span', { class: 'cid' }, c.id),
          h('span', { class: 'badges' }, badges, c.adv ? h('span', { class: 'badge adv on', title: 'Advanced control (สำหรับผู้ประกอบธุรกิจที่มีความเสี่ยงสูง)' }, 'ADV') : null),
          unanswered ? h('span', { class: 'badge-pending' }, 'ยังไม่ประเมิน') : null,
          h('span', { class: 'refs' }, `สธ. ${c.sor || '-'}${c.np ? ' · นป. #' + c.np : ''}`, ' ', cellTag(c.sheet, c.cell))),
        h('p', { class: 'ctext pre' }, c.text),
        c.fixed
          ? h('p', { class: 'fixed' }, `ผลการประเมิน: ${c.fixed} — แบบฟอร์มกำหนดไว้ (ไม่ต้องกรอก)`)
          : h('div', { class: 'results' },
            h('span', { class: 'lbl' }, c.type === 'Maturity' ? 'Maturity:' : 'ผลการประเมิน:'),
            opts.map(o => h('button', { class: 'res ' + resultClass(o) + (v === o ? ' sel' : ''), 'data-k': 'res-' + o, onclick: () => answer(v === o ? '' : o) }, o)),
            v ? h('button', { class: 'linkbtn', 'data-k': 'clear', onclick: () => answer('') }, 'ล้าง') : null),
        bad ? h('p', { class: 'warn-text' }, `ค่าเดิม "${trunc(bad, 60)}" ไม่ตรงตัวเลือกของแบบฟอร์ม จึงยังไม่นับว่าประเมิน — เลือกผลใหม่ `,
          h('button', { class: 'linkbtn', 'data-k': 'clear', onclick: () => answer('') }, 'ลบค่าเดิม')) : null,
        priorLine(c, v),
        (c.type === 'Maturity' && /^M[1-5]$/.test(v)) ? h('p', { class: 'matdesc' }, h('strong', {}, v + ': '), c.mat[+v[1] - 1]) : null,
        c.type === 'Maturity' ? h('details', { 'data-k': 'mat', open: wasOpen.mat }, h('summary', { 'data-k': 'mat-s' }, 'ดูคำอธิบาย Maturity ทั้ง 5 ระดับ'),
          h('ol', { class: 'matlist' }, c.mat.map((m, i) => h('li', { class: v === 'M' + (i + 1) ? 'cur' : '' }, h('strong', {}, `M${i + 1}: `), m)))) : null,
        h('details', { class: 'notes', 'data-k': 'notes', open: wasOpen.notes || !!(note.note || note.evidence) },
          h('summary', { 'data-k': 'notes-s' }, 'บันทึกของผู้ตรวจ ', h('span', { class: 'muted small' }, '(อยู่ใน JSON เท่านั้น ไม่ถูก Export ลงไฟล์ ก.ล.ต.)')),
          h('label', { class: 'field wide' }, h('span', { class: 'lbl' }, 'Working note'),
            h('textarea', { rows: 2, oninput: e => setNote(c.id, 'note', e.target.value) }, note.note || '')),
          h('label', { class: 'field wide' }, h('span', { class: 'lbl' }, 'Evidence ref (ค้นด้วย Ctrl+F ได้)'),
            h('input', { type: 'text', value: note.evidence || '', placeholder: 'เช่น WP-07 IT · ไฟล์ Access Review Q3.xlsx · sheet "Leaver"', oninput: e => setNote(c.id, 'evidence', e.target.value) }))),
        h('footer', {},
          linked.length ? h('span', { class: 'linked' }, 'Finding: ', linked.map(([f, i]) => h('button', { class: 'linkbtn', title: 'เปิดแก้ไขในแผงด้านขวา', onclick: () => openFindingDrawer({ uid: f.uid, control: c }) }, `#${i + 1}${f.F ? ' (' + f.F + ')' : ''}`))) : null,
          !c.fixed ? h('button', { class: 'btn small', 'data-k': 'finding', onclick: () => openFindingDrawer({ control: c }) }, '+ สร้าง / ผูก Finding') : null),
      ].filter(Boolean));
      if (act) {
        const el = [...card.querySelectorAll('[data-k]')].find(x => x.dataset.k === act) || card.querySelector('.res'); // กด "ล้าง" แล้วปุ่มหายไป → ไปที่ปุ่มแรก
        if (el) el.focus({ preventScroll: true });
      }
    }
    paint();
    cardPaint[c.id] = paint;
    return card;
  }
  function setNote(id, key, v) {
    if (!state.notes[id]) state.notes[id] = {};
    if (v) state.notes[id][key] = v; else delete state.notes[id][key];
    if (!Object.keys(state.notes[id]).length) delete state.notes[id];
    markDirty();
  }
  /** เปลี่ยนระดับ RLA แล้วมีข้อที่เพิ่งเข้าข่ายแต่ยังเป็น N/A จากระดับเดิม → เสนอล้างเพื่อให้ประเมินใหม่ */
  function offerClearNa(was, now) {
    if (!was || was === now) return;
    const hit = tpl.controls.filter(c => !c.fixed && !c.appl[was] && c.appl[now] && ctlValue(c) === 'N/A' && !hasNote(c.id));
    if (!hit.length) return;
    if (!confirm(`มี ${hit.length} ข้อที่เพิ่งเข้าข่ายตามระดับ RLA "${getVal(T.basic.sheet, 'C26')}" แต่ยังเป็น N/A จากระดับเดิม\n(${idList(hit.map(c => c.id))})\n\nล้าง N/A ของข้อเหล่านี้เพื่อประเมินใหม่ไหม?`)) {
      toast(`ยังคง N/A ไว้ ${hit.length} ข้อ — ดูรายการได้ที่แท็บตรวจความครบถ้วน`, 'warn');
      return;
    }
    hit.forEach(c => setVal(c.sheet, c.cell, ''));
    toast(`ล้าง N/A แล้ว ${hit.length} ข้อ`);
  }
  function fillNaForNonApplicable() {
    const col = T.rlaToCol[getVal(T.basic.sheet, 'C26')];
    if (!col) { toast('กรุณาเลือกระดับ RLA ในแท็บ 1 ก่อน', 'error'); return; }
    const targets = tpl.controls.filter(c => !c.fixed && !c.appl[col] && !getVal(c.sheet, c.cell) && !badOf(c));
    if (!targets.length) { toast('ไม่มีข้อที่ต้องใส่ N/A'); return; }
    if (!confirm(`ใส่ "N/A" ให้ ${targets.length} ข้อที่ไม่อยู่ในระดับ RLA "${getVal(T.basic.sheet, 'C26')}" และยังไม่ได้ประเมิน?\n(ข้อที่ประเมินไว้แล้วจะไม่ถูกเปลี่ยน)`)) return;
    targets.forEach(c => setVal(c.sheet, c.cell, 'N/A'));
    toast(`ใส่ N/A แล้ว ${targets.length} ข้อ`);
    render();
  }

  // ---------------- tab: findings ----------------
  function gotoFinding(uid) {
    navigate('findings', null, { then: () => {
      const el = document.getElementById('fd-' + uid);
      if (el) { el.scrollIntoView({ block: 'start' }); el.classList.add('flash'); setTimeout(() => el.classList.remove('flash'), 1500); }
    } });
  }

  // ---------------- แผงด้านขวา: สร้าง / ผูก / แก้ Finding ----------------
  const hasText = f => !!(f.E || f.G || f.F || f.H || f.I || f.pending);
  function openFindingDrawer({ control = null, uid = null }) {
    if (drawer) closeDrawer('switch');
    if (uid) {
      const f = state.findings.find(x => x.uid === uid);
      if (!f) return;
      drawer = { mode: 'edit', f, control };
    } else {
      if (state.findings.length >= T.findings.rows.length) { toast(`แบบฟอร์มรองรับสูงสุด ${T.findings.rows.length} ข้อ`, 'error'); return; }
      const f = newFinding();
      f.C = control.id; f.B = domainFor(control.id); f.D = topicFor(control.id);
      drawer = { mode: 'new', view: 'new', f, control, pick: null };
    }
    document.body.classList.add('drawer-open');
    if (control && cardPaint[control.id]) cardPaint[control.id]();
    drawDrawer();
    const el = control && document.getElementById('ctl-' + control.id.replace(/\W+/g, '_'));
    if (el) el.scrollIntoView({ block: 'nearest' });
  }
  function closeDrawer(reason = 'close') {
    if (!drawer) return;
    const d = drawer;
    // ปิดเพราะเปลี่ยนหน้า/กดย้อน ระหว่างร่าง Finding ใหม่ที่พิมพ์ไว้แล้ว → บันทึกให้ ไม่ให้ข้อมูลหาย
    if (d.mode === 'new' && hasText(d.f) && (reason === 'navigate' || reason === 'switch')) {
      state.findings.push(d.f); markDirty();
      toast(`บันทึกร่างเป็น Finding #${state.findings.length} ไว้ให้แล้ว`);
    }
    drawer = null;
    document.body.classList.remove('drawer-open');
    $('#drawer').replaceChildren();
    if (d.control && cardPaint[d.control.id]) cardPaint[d.control.id]();
    if (tab === 'controls') drawCtlNav();
  }
  /** ก่อนบันทึก JSON / Export: ร่างที่พิมพ์ค้างในแผงด้านขวายังไม่อยู่ในงาน → บันทึกเป็น Finding ให้ แล้วเปิดแก้ต่อได้ */
  function keepDraft() {
    if (!drawer || drawer.mode !== 'new' || !hasText(drawer.f)) return;
    state.findings.push(drawer.f);
    drawer.mode = 'edit';
    markDirty();
    if (drawer.control && cardPaint[drawer.control.id]) cardPaint[drawer.control.id]();
    drawDrawer();
    toast(`บันทึกร่างเป็น Finding #${state.findings.length} ไว้ให้แล้ว`);
  }
  /** เปิดงานอื่นแทนงานเดิม → ร่างของงานเดิมต้องไม่ติดไปอยู่ในงานใหม่ */
  function dropDraft() { if (drawer) { drawer.mode = 'cancel'; closeDrawer(); } }
  function relatedOrder(control) {
    // Finding ที่อยู่หัวข้อเดียวกันขึ้นก่อน → หมวดเดียวกัน → อื่น ๆ
    const topic = topicFor(control.id), dom = domainFor(control.id);
    return state.findings.map((f, i) => ({ f, i, rank: f.D === topic ? 0 : f.B === dom ? 1 : 2 }))
      .sort((a, b) => a.rank - b.rank || a.i - b.i);
  }
  function drawDrawer() {
    const d = drawer, box = $('#drawer');
    if (!d) return;
    const c = d.control;
    const idx = state.findings.indexOf(d.f);
    const title = d.mode === 'edit' ? `Finding #${idx + 1}` : `Finding จาก ${c.id}`;
    const head = h('header', { class: 'dr-head' },
      h('div', {}, h('div', { class: 'dr-title' }, title), c ? h('div', { class: 'muted small' }, `${c.id} · ${trunc(c.text, 90)}`) : null),
      h('button', { class: 'linkbtn dr-x', title: 'ปิด (Esc)', onclick: () => tryCloseDrawer() }, '✕'));
    let body, foot;
    if (d.mode === 'new' && d.view === 'link') {
      const list = relatedOrder(c);
      const topic = topicFor(c.id);
      body = h('div', { class: 'dr-body' },
        h('p', { class: 'muted' }, `เลือก Finding ที่จะผูก ${c.id} เพิ่มเข้าไป — ใน Excel จะต่อ ID ในคอลัมน์ C ของ Finding นั้น (เช่น "D1 #6, ${c.id}")`),
        h('div', { class: 'pick-list' }, list.map(({ f, i, rank }) => {
          const ids = parseIds(f.C);
          const already = ids.includes(c.id);
          return h('button', { class: 'pick' + (d.pick === f.uid ? ' sel' : ''), disabled: already, onclick: () => { d.pick = f.uid; drawDrawer(); } },
            h('div', { class: 'pick-h' }, h('strong', {}, `#${i + 1}`), f.F ? h('span', { class: 'rating-' + f.F }, f.F) : null,
              h('span', { class: 'muted small' }, ids.join(', ') || '(ยังไม่มี ID)'),
              already ? h('span', { class: 'badge on' }, 'ผูกแล้ว') : rank > 0 ? h('span', { class: 'badge-pending' }, rank === 1 ? 'ต่างหัวข้อ' : 'ต่างหมวด') : null),
            h('div', { class: 'small' }, f.D || '–'),
            h('div', { class: 'muted small' }, trunc(f.E, 140) || '(ยังไม่มีข้อตรวจพบ)'));
        })),
        (() => {
          const pf = d.pick && state.findings.find(x => x.uid === d.pick);
          return pf && pf.D && pf.D !== topic ? h('p', { class: 'warn-text' }, `Finding นี้อยู่หัวข้อ "${pf.D}" ซึ่งต่างจากหัวข้อของ ${c.id} ("${topic}") — คอลัมน์ B/D ใน Excel ใส่ได้ค่าเดียว จะยังเป็นของเดิม`) : null;
        })());
      foot = h('footer', { class: 'dr-foot' },
        h('button', { class: 'btn primary', disabled: !d.pick, onclick: () => linkToExisting() }, `ผูก ${c.id} เข้ากับ Finding ที่เลือก`),
        h('button', { class: 'btn', onclick: () => tryCloseDrawer() }, 'ยกเลิก'));
    } else {
      body = h('div', { class: 'dr-body' }, findingForm(d.f, { rerender: drawDrawer, onChange: () => { if (d.mode === 'edit' && c && cardPaint[c.id]) cardPaint[c.id](); } }));
      if (d.mode === 'new') {
        foot = h('footer', { class: 'dr-foot' },
          h('button', { class: 'btn primary', onclick: () => { state.findings.push(d.f); markDirty(); const n = state.findings.length; drawer.mode = 'saved'; closeDrawer(); toast(`บันทึก Finding #${n} แล้ว`); } }, 'บันทึก Finding'),
          h('button', { class: 'btn', onclick: () => tryCloseDrawer() }, 'ยกเลิก'));
      } else {
        const ids = parseIds(d.f.C);
        foot = h('footer', { class: 'dr-foot' },
          h('button', { class: 'btn primary', onclick: () => closeDrawer() }, 'เสร็จ'),
          h('button', { class: 'btn', onclick: () => { const uid = d.f.uid; closeDrawer(); gotoFinding(uid); } }, 'เปิดในแท็บ Finding'),
          c && ids.includes(c.id) && ids.length > 1 ? h('button', { class: 'btn', onclick: () => { d.f.C = ids.filter(x => x !== c.id).join(', '); markDirty(); toast(`ถอด ${c.id} ออกจาก Finding #${idx + 1} แล้ว`); closeDrawer(); } }, `ถอด ${c.id} ออก`) : null,
          h('button', { class: 'btn danger', onclick: () => { if (confirm(`ลบ Finding #${idx + 1}?`)) { state.findings.splice(state.findings.indexOf(d.f), 1); markDirty(); closeDrawer(); toast('ลบ Finding แล้ว'); } } }, 'ลบ Finding'));
      }
    }
    const seg = d.mode === 'new' && state.findings.length
      ? h('div', { class: 'seg dr-seg' },
        h('button', { class: d.view === 'new' ? 'active' : '', onclick: () => { d.view = 'new'; drawDrawer(); } }, 'สร้าง Finding ใหม่'),
        h('button', { class: d.view === 'link' ? 'active' : '', onclick: () => { d.view = 'link'; drawDrawer(); } }, `ผูกกับ Finding ที่มีอยู่ (${state.findings.length})`))
      : null;
    box.replaceChildren(...[head, seg, body, foot].filter(Boolean));
  }
  function linkToExisting() {
    const d = drawer, c = d.control;
    const f = state.findings.find(x => x.uid === d.pick);
    if (!f) return;
    if (hasText(d.f) && !confirm('ข้อความที่พิมพ์ไว้ในแท็บ "สร้าง Finding ใหม่" จะไม่ถูกบันทึก — ผูกกับ Finding ที่เลือกต่อไหม?')) return;
    const ids = parseIds(f.C);
    if (!ids.includes(c.id)) ids.push(c.id);
    f.C = ids.join(', ');
    markDirty();
    const n = state.findings.indexOf(f) + 1;
    drawer.mode = 'saved';
    closeDrawer();
    toast(`ผูก ${c.id} เข้ากับ Finding #${n} แล้ว`);
  }
  function tryCloseDrawer() {
    if (!drawer) return;
    if (drawer.mode === 'new' && hasText(drawer.f) && !confirm('ยกเลิกร่าง Finding นี้? (ข้อความที่พิมพ์จะหาย)')) return;
    drawer.mode = 'cancel';
    closeDrawer();
  }
  function trunc(s, n) { s = String(s || '').replace(/\s+/g, ' ').trim(); return s.length > n ? s.slice(0, n - 1) + '…' : s; }

  /** ฟอร์มช่องของ Finding — ใช้ร่วมกันทั้งแท็บ Finding และแผงด้านขวา */
  function findingForm(f, hooks = {}) {
    const C = tpl.findColByKey;
    const changed = k => { markDirty(); if (hooks.onChange) hooks.onChange(k); };
    const set = (k, v) => { f[k] = v; changed(k); };
    const idWarn = h('small', { class: 'warn-text' });
    function checkIds() {
      const ids = parseIds(f.C);
      const bad = ids.filter(id => !tpl.controlsById[id]);
      const topics = new Set(ids.filter(id => tpl.controlsById[id]).map(topicFor));
      idWarn.textContent = bad.length ? `ไม่พบ control ID: ${bad.join(', ')}` : topics.size > 1 ? 'ข้อในรายการอยู่ต่างหัวข้อกัน — คอลัมน์ B/D ใน Excel ใส่ได้ค่าเดียว' : '';
    }
    const overdueBadge = h('span');
    const paintOverdue = () => overdueBadge.replaceChildren(...(isOverdue(f) ? [h('span', { class: 'badge gap on' }, 'เลยกำหนด')] : []));
    // ยังไม่สรุประดับ: แสดงเฉพาะตอนที่ช่องระดับยังว่าง — เลือกระดับแล้วติ๊กจะหายไปเอง
    const pendBox = h('div', { class: 'pending-lv' });
    function paintPending() {
      pendBox.replaceChildren(...(f.F ? [] : [
        h('label', {}, h('input', { type: 'checkbox', checked: Merge.isPending(f), onchange: e => { f.pending = e.target.checked ? '1' : ''; if (!e.target.checked) f.why = ''; changed('pending'); paintPending(); } }), ' ยังไม่สรุประดับ'),
        Merge.isPending(f) ? h('input', { type: 'text', value: f.why || '', placeholder: 'เหตุผล (ไม่บังคับ) เช่น รอหลักฐานเพิ่ม', 'aria-label': 'เหตุผลที่ยังไม่สรุประดับ', oninput: e => set('why', e.target.value) }) : null,
        h('span', { class: 'muted small' }, Merge.isPending(f) ? 'นับในสรุปประจำวันเป็น "รอสรุประดับ" · เหตุผลเห็นเฉพาะที่นี่ (JSON เท่านั้น)' : 'ถ้าไม่ติ๊กและไม่เลือกระดับ จะถือเป็นร่าง ไม่นับในสรุปประจำวัน'),
      ].filter(Boolean)));
    }
    const setLevel = v => { f.F = v; if (v) { f.pending = ''; f.why = ''; } changed('F'); paintPending(); };
    const grid = h('div', { class: 'grid' },
      h('label', { class: 'field' }, h('span', { class: 'lbl' }, label(C.C)),
        inputFor('text', f.C, v => { set('C', v); checkIds(); }, { placeholder: 'เช่น D2.11 #13, D2.11 #14' }),
        idWarn,
        h('button', { class: 'linkbtn small', onclick: e => {
          e.preventDefault();
          const first = parseIds(f.C)[0];
          if (!first || !tpl.controlsById[first]) { toast('กรอก control ID ก่อน', 'error'); return; }
          f.B = domainFor(first); f.D = topicFor(first) || f.D; changed('B');
          if (hooks.rerender) hooks.rerender();
        } }, 'เติมหมวด/หัวข้อจาก control ID')),
      h('label', { class: 'field' }, h('span', { class: 'lbl' }, label(C.B)), selectEl(C.B.options, f.B, v => set('B', v))),
      h('label', { class: 'field wide' }, h('span', { class: 'lbl' }, label(C.D)), selectEl(C.D.options, f.D, v => set('D', v))),
      h('label', { class: 'field wide' }, h('span', { class: 'lbl' }, label(C.E)), inputFor('textarea', f.E, v => set('E', v), { rows: 3 })),
      h('div', { class: 'field' }, h('label', { class: 'field' }, h('span', { class: 'lbl' }, label(C.F)), selectEl(C.F.options, f.F, setLevel)), pendBox),
      h('label', { class: 'field' }, h('span', { class: 'lbl' }, label(C.H)), inputFor('month', f.H, v => { set('H', v); paintOverdue(); })),
      h('label', { class: 'field wide' }, h('span', { class: 'lbl' }, label(C.G)), inputFor('textarea', f.G, v => set('G', v), { rows: 3 })),
      h('label', { class: 'field wide' }, h('span', { class: 'lbl' }, label(C.I)), inputFor('textarea', f.I, v => set('I', v), { rows: 2 })));
    paintPending();
    const priv = h('div', { class: 'private' },
      h('span', { class: 'muted small' }, 'ติดตามผล (อยู่ใน JSON เท่านั้น):'),
      h('label', {}, 'สถานะ ', selectEl(['Open', 'Closed'], f.status, v => { set('status', v || 'Open'); paintOverdue(); }, null)),
      h('label', {}, 'วันที่ปิดจริง ', inputFor('date', f.closed, v => set('closed', v))),
      overdueBadge);
    checkIds(); paintOverdue();
    return [grid, priv];
  }
  function findingCounts() {
    const c = { H: 0, M: 0, L: 0, pending: 0, open: 0, closed: 0, overdue: 0 };
    for (const f of state.findings) {
      if (Merge.isPending(f)) c.pending++;
      if (['H', 'M', 'L'].includes(f.F)) c[f.F]++;
      if (f.status === 'Closed') c.closed++; else c.open++;
      if (isOverdue(f)) c.overdue++;
    }
    return c;
  }
  function renderFindings() {
    const listEl = h('div', { class: 'find-list' });
    const summary = h('div', { class: 'card summary' });
    function drawSummary() {
      const c = findingCounts();
      summary.replaceChildren(
        h('div', { class: 'stats' },
          stat('ทั้งหมด', state.findings.length), stat('High', c.H, 'gap'), stat('Medium', c.M, 'part'), stat('Low', c.L, 'ok'), stat('รอสรุประดับ', c.pending, c.pending ? 'part' : ''),
          stat('Open', c.open), stat('Closed', c.closed, 'na'), stat('เลยกำหนด', c.overdue, c.overdue ? 'gap' : '')),
        h('p', { class: 'hint' },
          `ตอน Export แอปจะกรอก ${T.findings.sheet}!E5 = ${c.M} (ปานกลาง) และ E6 = ${c.L} (ต่ำ) ให้ — ส่วน E4 (สูง) คำนวณด้วยสูตรของแบบฟอร์มเอง`));
    }
    const priorEl = h('div');
    function draw() {
      drawSummary();
      const shown = priorEl.firstElementChild;   // วาดใหม่แล้วคงสถานะเปิด/พับเดิมไว้
      priorEl.replaceChildren(...[priorFindings(draw, shown ? shown.open : null)].filter(Boolean));
      if (!state.findings.length) { listEl.replaceChildren(h('p', { class: 'muted' }, 'ยังไม่มี Finding — กด "+ เพิ่ม Finding" หรือสร้างจากหน้า Controls')); return; }
      listEl.replaceChildren(...state.findings.map((f, i) => findingCard(f, i, draw, drawSummary)));
    }
    draw();
    return h('section', { class: 'page' },
      h('h2', {}, '5. สรุปประเด็นข้อตรวจพบ/ข้อบกพร่อง'),
      tpl.findNote ? h('p', { class: 'muted' }, tpl.findNote) : null,
      summary,
      priorEl,
      h('details', { class: 'card' }, h('summary', {}, 'ดูตัวอย่างจากแบบฟอร์ม'),
        tpl.findExamples.map(ex => h('div', { class: 'example' }, tpl.findCols.map(c => ex[c.key] ? h('p', {}, h('strong', {}, clean(c.label).split('\n')[0] + ': '), String(ex[c.key])) : null)))),
      listEl,
      h('button', { class: 'btn', onclick: () => {
        if (state.findings.length >= T.findings.rows.length) { toast(`แบบฟอร์มรองรับสูงสุด ${T.findings.rows.length} ข้อ`, 'error'); return; }
        const f = newFinding(); state.findings.push(f); markDirty(); draw();
        document.getElementById('fd-' + f.uid).scrollIntoView({ behavior: 'smooth' });
      } }, '+ เพิ่ม Finding'));
  }
  function stat(label, n, cls = '') { return h('div', { class: 'stat ' + cls }, h('span', { class: 'n' }, n), h('span', { class: 'l' }, label)); }
  function findingCard(f, i, redraw, redrawSummary) {
    const row = T.findings.rows[i];
    const chipsBox = h('span', { class: 'chips' });
    const paintChips = () => chipsBox.replaceChildren(...parseIds(f.C).filter(id => tpl.controlsById[id])
      .map(id => h('button', { class: 'chip', title: 'ไปที่ข้อนี้ในหน้า Controls', onclick: () => gotoControl(id) }, '→ ' + id)));
    paintChips();
    const card = h('article', { class: 'finding' + (isOverdue(f) ? ' overdue' : ''), id: 'fd-' + f.uid },
      h('header', {},
        h('span', { class: 'cid' }, `Finding #${i + 1}`),
        h('span', { class: 'muted small' }, `→ ${T.findings.sheet} แถว ${row}`),
        chipsBox,
        h('span', { class: 'spacer' }),
        h('button', { class: 'linkbtn', disabled: i === 0, onclick: () => { [state.findings[i - 1], state.findings[i]] = [state.findings[i], state.findings[i - 1]]; markDirty(); redraw(); } }, '↑'),
        h('button', { class: 'linkbtn', disabled: i === state.findings.length - 1, onclick: () => { [state.findings[i + 1], state.findings[i]] = [state.findings[i], state.findings[i + 1]]; markDirty(); redraw(); } }, '↓'),
        h('button', { class: 'linkbtn danger', onclick: () => { if (confirm(`ลบ Finding #${i + 1}?`)) { state.findings.splice(i, 1); markDirty(); redraw(); } } }, 'ลบ')),
      findingForm(f, {
        rerender: redraw,
        onChange: k => {
          if (k === 'F' || k === 'H' || k === 'status' || k === 'pending') { card.classList.toggle('overdue', isOverdue(f)); redrawSummary(); }
          if (k === 'C') paintChips();
        },
      }));
    return card;
  }
  function label(col) { return clean(col.label).split('\n')[0] || col.col; }

  // ---------------- validation ----------------
  function validate() {
    const out = [];
    // imp = พบตอนเปิดไฟล์ (ค่าอ่านไม่ได้/ไม่ตรงตัวเลือก) · ask = ต้องถามยืนยันก่อน Export
    const add = (level, tabName, msg, flags = {}) => out.push({ level, tab: tabName, msg, ...flags });
    const B = T.basic.sheet, g = r => getVal(B, r);
    const DR = T.dateRules;
    const badDate = (where, v, unit) => [`${where}: "${trunc(v, 60)}" อ่านเป็น${unit}ไม่ได้ — เลือกใหม่ (ถ้ายังไม่แก้ Export จะคงค่าเดิมไว้)`, { imp: true, ask: true }];
    const badOption = (where, v) => [`${where}: "${trunc(v, 60)}" ไม่อยู่ในตัวเลือกของแบบฟอร์ม — เลือกใหม่`, { imp: true }];
    if (tpl.version !== T.formYearLabel) add('warn', 'start', `ไฟล์ที่ใช้อยู่ระบุ "${tpl.version || 'ไม่ระบุรอบ'}" แต่เครื่องมือนี้ทำไว้สำหรับ "${T.formYearLabel}" — ผังเซลล์อาจไม่ตรง ตรวจไฟล์ที่ Export ทุกช่องก่อนนำส่ง`);
    if (tplMeta && tplMeta.revision && tplMeta.revision.status === 'older') add('warn', 'start', `กำลังใช้แบบฟอร์ม${tplMeta.revision.label} — แนะนำย้ายข้อมูลไปฉบับ 22 ก.ย. 2026 ที่หน้าเริ่มต้นก่อน Export ส่งจริง`);
    if (tplMeta && tplMeta.revision && tplMeta.revision.status === 'unknown') add('warn', 'start', 'สูตรในแบบฟอร์มที่ใช้อยู่ไม่ตรงกับฉบับที่รู้จัก — ตรวจฉบับกับเว็บไซต์ ก.ล.ต.');
    if (!g('C5')) add('error', 'basic', 'ยังไม่ได้กรอกชื่อบริษัท (C5)');
    if (!/^\d{12,13}$/.test(g('C7'))) add('error', 'basic', 'เลขทะเบียนนิติบุคคล (C7) ต้องเป็นตัวเลข 12–13 หลัก');
    if (!g('C9') || !g('F9') || !g('H9')) add('warn', 'basic', 'ข้อมูลผู้ประสานงาน (ชื่อ/เบอร์/อีเมล) ยังไม่ครบ');
    const auditorTypes = (tpl.fields[B].C16 || {}).options || [];
    const okType = inOptions(g('C16'), auditorTypes);
    if (!g('C16')) add('error', 'basic', 'ยังไม่ได้เลือกผู้ดำเนินการตรวจสอบ (C16)');
    else if (!okType) add('error', 'basic', ...badOption('ผู้ดำเนินการตรวจสอบ (C16)', g('C16')));
    else if (g('C16') !== auditorTypes[0] && !g('C18')) add('error', 'basic', 'กรณีใช้ผู้เชี่ยวชาญภายนอก/Co-Sourcing ต้องระบุชื่อบริษัทผู้ตรวจสอบ (C18)');
    if (!g('C23') || !g('E23')) add('error', 'basic', 'ยังไม่ได้กรอกวันที่ดำเนินการตรวจสอบให้ครบ (C23, E23)');
    const d = r => okDate(g(r), 'date') ? g(r) : ''; // เทียบช่วงเฉพาะวันที่ที่อ่านได้
    for (const [r, name] of [['C23', 'วันเริ่มตรวจ'], ['E23', 'วันสุดท้ายของการตรวจ'], ['I16', 'วันที่เสนอคณะกรรมการ'], ['I18', 'วันที่เสนอ Audit Committee']]) {
      if (g(r) && !d(r)) add('error', 'basic', ...badDate(`${name} (${r})`, g(r), 'วันที่'));
    }
    if (d('C23') && d('C23') < DR.min) add('error', 'basic', `วันเริ่มตรวจ (C23) ต้องไม่ก่อน ${DR.min}`);
    if (d('E23') && (d('E23') < DR.min || d('E23') > DR.auditEndMax)) add('error', 'basic', `วันสุดท้ายของการตรวจ (E23) ต้องอยู่ระหว่าง ${DR.min} ถึง ${DR.auditEndMax}`);
    if (d('C23') && d('E23') && d('E23') < d('C23')) add('error', 'basic', 'วันสุดท้ายของการตรวจ (E23) อยู่ก่อนวันเริ่มตรวจ (C23)');
    for (const r of ['I16', 'I18']) if (d(r) && (d(r) < DR.min || d(r) > DR.boardMax)) add('error', 'basic', `วันที่เสนอคณะกรรมการ (${r}) ต้องอยู่ระหว่าง ${DR.min} ถึง ${DR.boardMax}`);
    const beYear = v => /^\d{4}/.test(v || '') && +v.slice(0, 4) > 2100;
    for (const r of ['C23', 'E23', 'I16', 'I18']) if (beYear(d(r))) add('error', 'basic', `วันที่ (${r}) ปี ${g(r).slice(0, 4)} ดูเหมือนเป็นปี พ.ศ. — แบบฟอร์มใช้ปี ค.ศ. (เช่น 2026)`);
    if (g('C26') && g('C26') === T.rlaDefault) add('info', 'basic', `ระดับ RLA เป็น "${g('C26')}" ซึ่งเป็นค่าเริ่มต้นที่มากับแบบฟอร์มด้วย — ตรวจว่าตรงกับผลประเมิน RLA ของบริษัท`);
    if (!g('I16') && !g('I18')) add('warn', 'basic', 'ยังไม่ระบุวันที่เสนอผลต่อคณะกรรมการ (I16) หรือ Audit Committee (I18)');
    const boardMax = [d('I16'), d('I18')].filter(Boolean).sort().pop();
    if (boardMax && d('E23') && d('E23') > boardMax) add('warn', 'basic', 'วันที่เสนอต่อคณะกรรมการ/AC อยู่ก่อนวันสุดท้ายของการตรวจ (แบบฟอร์มจะขึ้นข้อความเตือนที่ H21)');
    if (!g('C26')) add('error', 'basic', 'ยังไม่ได้เลือกระดับความเสี่ยง RLA (C26)');
    else if (!inOptions(g('C26'), (tpl.fields[B].C26 || {}).options)) add('error', 'basic', ...badOption('ระดับความเสี่ยง RLA (C26)', g('C26')));
    // ช่องอื่นที่แบบฟอร์มมี dropdown และความยาวข้อความ
    const tooLong = (tabName, where, v) => { if (String(v || '').length > MAX_TEXT) add('error', tabName, `${where}: ยาว ${String(v).length.toLocaleString('en-US')} ตัวอักษร Excel รับได้ไม่เกิน ${MAX_TEXT.toLocaleString('en-US')} ต่อช่อง`, { ask: true }); };
    const sheetTab = { [B]: 'basic', [T.systems.sheet]: 'systems', [T.scope.sheet]: 'scope' };
    for (const [sheet, defs] of Object.entries(tpl.fields)) {
      for (const [ref, v] of Object.entries(state.cells[sheet] || {})) {
        const def = defs[ref];
        if (!def || !v) continue;
        tooLong(sheetTab[sheet], `${sheet}!${ref}`, v);
        if (def.type === 'list' && !(sheet === B && (ref === 'C16' || ref === 'C26')) && !inOptions(v, def.options)) add('warn', sheetTab[sheet], ...badOption(`${sheet}!${ref}`, v));
      }
    }
    const A = T.basic.auditors, ac = tpl.auditorCols.map(c => c.col);
    const filled = A.rows.filter(r => ac.some(c => g(c + r)));
    if (!filled.length) add('error', 'basic', 'ยังไม่มีรายชื่อผู้ตรวจสอบ');
    for (const r of filled) {
      if (!g('B' + r)) add('warn', 'basic', `รายชื่อผู้ตรวจสอบแถว ${r} ยังไม่มีชื่อ`);
      if (!g('D' + r)) add('warn', 'basic', `รายชื่อผู้ตรวจสอบแถว ${r} ยังไม่ระบุตำแหน่ง`);
    }
    const leaderOpt = ((tpl.auditorCols.find(c => c.col === 'D') || {}).options || [])[0];
    if (filled.length && leaderOpt && !filled.some(r => g('D' + r) === leaderOpt)) add('warn', 'basic', `ยังไม่มีผู้ตรวจในตำแหน่ง "${leaderOpt}"`);

    // scope
    const SC = T.scope;
    const scopeRows = SC.rows.filter(r => SC.cols.some(c => getVal(SC.sheet, c.col + r)));
    if (!scopeRows.length) add('warn', 'scope', 'ยังไม่ได้ระบุระบบที่อยู่ในขอบเขตการตรวจสอบ');
    for (const r of scopeRows) {
      const gv = c => getVal(SC.sheet, c + r);
      if (!gv('B') || !gv('C') || !gv('E') || !gv('F')) add('warn', 'scope', `ระบบแถว ${r}: ข้อมูลยังไม่ครบ (ลักษณะ/ประเภท/ชื่อผลิตภัณฑ์/รูปแบบการใช้งาน)`);
      if (/อื่น/.test(gv('C')) && !gv('D')) add('warn', 'scope', `ระบบแถว ${r}: เลือก "ระบบอื่น ๆ" แต่ยังไม่ระบุประเภทระบบ (คอลัมน์ D)`);
    }
    // ก.ล.ต. ใช้คำว่า "ที่ควร" → เป็นข้อสังเกต ไม่ใช่ข้อผิดพลาด
    if (tpl.scopeTypes.length && !scopeInfo().types.length) add('info', 'scope', 'ยังไม่ได้เลือกประเภทธุรกิจ จึงยังไม่ได้เทียบกับระบบที่ควรอยู่ในขอบเขตตาม sheet "3.1 Critical Systems"');
    for (const x of missingSystems()) {
      const why = clean(scopeInfo().reasons[x.system]);
      add('info', 'scope', `"${x.system}" เป็นระบบที่ควรอยู่ในขอบเขต (${x.sources.map(y => y.ref).join(', ')}) แต่ไม่ได้นำเข้า — ${why ? 'เหตุผล: ' + why : 'ยังไม่ได้ระบุเหตุผล'}`);
    }

    // controls
    const col = T.rlaToCol[g('C26')] || null;
    let blankOutside = 0;
    for (const sh of tpl.ctlSheets) {
      const p = sheetProgress(sh, col);
      if (p.done < p.total) add('warn', 'controls', `${sh.short}: ยังไม่ประเมิน ${p.total - p.done} จาก ${p.total} ข้อ${col ? ' (ในระดับ RLA)' : ''}`);
      if (col) blankOutside += sh.controls.filter(c => !c.fixed && !c.appl[col] && !getVal(c.sheet, c.cell) && !badOf(c)).length;
    }
    const wrong = tpl.controls.filter(c => badOf(c));
    if (wrong.length) add('error', 'controls', `ผลประเมิน ${wrong.length} ข้อไม่ตรงตัวเลือกของแบบฟอร์ม จึงยังไม่นับว่าประเมิน: ${idList(wrong.map(c => `${c.id} = "${trunc(badOf(c), 30)}"`), 15)} — เลือกผลใหม่ (ถ้ายังไม่เลือก ช่องใน Excel จะว่าง)`, { imp: true, ask: true });
    const bareNa = col ? tpl.controls.filter(c => !c.fixed && c.appl[col] && ctlValue(c) === 'N/A' && !hasNote(c.id)) : [];
    if (bareNa.length) add('warn', 'controls', `มี ${bareNa.length} ข้อที่เข้าข่ายตามระดับ RLA "${g('C26')}" แต่เป็น N/A โดยไม่มีบันทึกของผู้ตรวจ: ${idList(bareNa.map(c => c.id), 15)} — ตรวจว่าไม่ได้ค้างจากระดับเดิม หรือใส่เหตุผลในบันทึก`);
    if (blankOutside) add('info', 'controls', `มี ${blankOutside} ข้อนอกระดับ RLA ที่ยังว่าง — sheet ของแบบฟอร์มจะขึ้น "ยังไม่ได้บันทึกผล" สำหรับข้อเหล่านี้ (ใช้ปุ่ม "ใส่ N/A ข้อนอกระดับ RLA" ได้ถ้าต้องการ)`);

    // consistency
    const referenced = new Set(state.findings.flatMap(f => parseIds(f.C)));
    const gapNoFinding = tpl.controls.filter(c => isGap(ctlValue(c)) && !referenced.has(c.id));
    if (gapNoFinding.length) add('info', 'controls', `ข้อที่ประเมินเป็น No/Partial/M1/M2 แต่ยังไม่มี Finding อ้างถึง (${gapNoFinding.length}): ${gapNoFinding.slice(0, 15).map(c => c.id).join(', ')}${gapNoFinding.length > 15 ? ' …' : ''}`);

    // findings
    state.findings.forEach((f, i) => {
      const n = `Finding #${i + 1}`;
      const ids = parseIds(f.C);
      const miss = [];
      if (!ids.length) miss.push('control ID');
      if (!f.B) miss.push('หมวด');
      if (!f.D) miss.push('หัวข้อ');
      if (!f.E) miss.push('ข้อตรวจพบ');
      if (!f.F) miss.push(Merge.isPending(f) ? `ระดับความสำคัญ (ติ๊กว่ายังไม่สรุประดับ${f.why ? ': ' + f.why : ''})` : 'ระดับความสำคัญ');
      if (!f.G) miss.push('แผนแก้ไข');
      if (!f.H) miss.push('วันที่แล้วเสร็จ');
      if (miss.length) add('error', 'findings', `${n}: ยังไม่ได้กรอก ${miss.join(', ')}`);
      const okH = okDate(f.H, 'month');
      if (f.H && !okH) add('error', 'findings', ...badDate(`${n} วันที่แล้วเสร็จ`, f.H, 'เดือน/ปี'));
      for (const [k, name] of [['B', 'หมวด'], ['D', 'หัวข้อ'], ['F', 'ระดับความสำคัญ']]) if (f[k] && !inOptions(f[k], tpl.findColByKey[k].options)) add('error', 'findings', ...badOption(`${n} ${name}`, f[k]));
      for (const [k, name] of [['C', 'control ID'], ['E', 'ข้อตรวจพบ'], ['G', 'แผนแก้ไข'], ['I', 'หมายเหตุ']]) tooLong('findings', `${n} ${name}`, f[k]);
      if (okH && beYear(f.H)) add('error', 'findings', `${n}: กำหนดเสร็จปี ${f.H.slice(0, 4)} ดูเหมือนเป็นปี พ.ศ. — แบบฟอร์มใช้ปี ค.ศ.`);
      const bad = ids.filter(id => !tpl.controlsById[id]);
      if (bad.length) add('error', 'findings', `${n}: ไม่พบ control ID ${bad.join(', ')}`);
      const okRated = ids.filter(id => tpl.controlsById[id] && ['Yes', 'M3', 'M4', 'M5'].includes(ctlValue(tpl.controlsById[id])));
      if (okRated.length) add('warn', 'findings', `${n}: อ้างถึง control ที่ประเมินผ่าน (${okRated.map(id => id + '=' + ctlValue(tpl.controlsById[id])).join(', ')}) — ตรวจความสอดคล้อง`);
      if (f.B && ids[0] && tpl.controlsById[ids[0]] && f.B !== domainFor(ids[0])) add('warn', 'findings', `${n}: หมวด "${f.B}" ไม่ตรงกับ control ${ids[0]}`);
    });

    // Finding ปีก่อน (ข้อมูลอ้างอิง) — ไม่กระทบไฟล์ที่นำส่ง จึงไม่เป็นข้อที่ต้องแก้
    if (state.prior) for (const f of state.prior.findings) {
      const ids = parseIds(f.C), n = `Finding ปี ${state.prior.year} (${ids.join(', ') || 'ไม่มี control ID'})`;
      if (!f.follow) add('info', 'findings', `${n}: ยังไม่ได้ลงผลติดตาม`);
      else if (f.follow !== 'verified' && !ids.some(id => referenced.has(id))) add('warn', 'findings', `${n}: ลงผลว่า "${Prior.FOLLOW[f.follow]}" แต่ยังไม่มี Finding ของปีนี้ที่ control เดียวกัน`);
      else if (f.follow === 'verified' && !clean(f.evidence)) add('info', 'findings', `${n}: ยืนยันว่าแก้แล้ว แต่ยังไม่ได้ระบุหลักฐาน`);
    }
    return out;
  }

  // ---------------- tab: check ----------------
  function renderCheck() {
    const issues = validate();
    const tabsName = { start: 'เริ่มต้น', basic: '1. ข้อมูลทั่วไป', systems: '2. ระบบ IT', scope: '3. ขอบเขต', controls: '4. Controls', findings: '5. Finding' };
    const levelName = { error: 'ต้องแก้', warn: 'ควรตรวจ', info: 'ข้อสังเกต' };
    const col = T.rlaToCol[getVal(T.basic.sheet, 'C26')] || null;
    const dist = { ok: 0, part: 0, gap: 0, na: 0, blank: 0 };
    const rows = tpl.ctlSheets.map(sh => {
      const d = { ok: 0, part: 0, gap: 0, na: 0, blank: 0 };
      for (const c of sh.controls) {
        if (!isApplicable(c, col)) continue;
        const k = resultClass(ctlValue(c)) || 'blank';
        d[k]++; dist[k]++;
      }
      const p = sheetProgress(sh, col);
      return h('tr', {}, h('td', {}, sh.short), h('td', {}, sh.title), h('td', { class: 'num' }, `${p.done}/${p.total}`),
        h('td', { class: 'num ok' }, d.ok), h('td', { class: 'num part' }, d.part), h('td', { class: 'num gap' }, d.gap), h('td', { class: 'num na' }, d.na), h('td', { class: 'num' }, d.blank));
    });
    return h('section', { class: 'page' },
      h('h2', {}, 'ตรวจความครบถ้วนก่อน Export'),
      h('div', { class: 'card' },
        h('p', {}, `ระดับ RLA: ${getVal(T.basic.sheet, 'C26') || '(ยังไม่เลือก — นับทุกข้อ)'}`),
        h('div', { class: 'tablewrap' }, h('table', { class: 'grid-table' },
          h('thead', {}, h('tr', {}, ['Sheet', 'หมวด', 'ประเมินแล้ว', 'Yes/M3+', 'Partial/M2', 'No/M1', 'N/A', 'ว่าง'].map(x => h('th', {}, x)))),
          h('tbody', {}, rows),
          h('tfoot', {}, h('tr', {}, h('td', {}, 'รวม'), h('td'), h('td'), h('td', { class: 'num ok' }, dist.ok), h('td', { class: 'num part' }, dist.part), h('td', { class: 'num gap' }, dist.gap), h('td', { class: 'num na' }, dist.na), h('td', { class: 'num' }, dist.blank))))),
        h('p', { class: 'hint' }, 'คะแนนและ Compliance % ตามสูตรของ ก.ล.ต. ดูได้ที่แท็บ "6. รายงาน" หรือใน sheet "6. Result" หลังเปิดไฟล์ที่ Export ด้วย Excel')),
      h('div', { class: 'card' },
        h('h3', {}, `รายการตรวจ (${issues.filter(i => i.level === 'error').length} ต้องแก้ · ${issues.filter(i => i.level === 'warn').length} ควรตรวจ · ${issues.filter(i => i.level === 'info').length} ข้อสังเกต)`),
        issues.length ? h('ul', { class: 'issues-list' }, issues.map(i => h('li', { class: i.level },
          h('span', { class: 'lvl' }, levelName[i.level]), ' ',
          h('button', { class: 'linkbtn', onclick: () => go(i.tab) }, tabsName[i.tab]), ' — ', i.msg)))
          : h('p', { class: 'ok-text' }, '✓ ไม่พบประเด็น')),
      h('div', { class: 'card' },
        h('button', { class: 'btn primary', onclick: exportXlsx }, 'Export xlsx'), ' ',
        h('button', { class: 'btn', onclick: saveJson }, 'บันทึกงาน (JSON)'),
        h('p', { class: 'hint' }, 'Export ได้แม้ยังมีประเด็นค้าง (ไฟล์ทำงานระหว่างทาง)')),
      h('div', { class: 'card presubmit' },
        h('h3', {}, 'ก่อนนำส่งไฟล์: เปิดด้วย Excel แล้วกด Save 1 ครั้ง'),
        h('p', {}, 'แอปกรอกเฉพาะช่องที่แบบฟอร์มเปิดให้กรอก และไม่แตะสูตรของ ก.ล.ต. — ผลของ sheet สรุป ("6. Result", "RawData", กราฟ) จึงถูกคำนวณและบันทึกลงไฟล์ตอนที่ Excel เปิดไฟล์และ Save'),
        h('p', { class: 'muted' }, 'ถ้าส่งไฟล์ที่ Export โดยยังไม่เคยเปิดใน Excel ค่าสรุปที่เก็บอยู่ในไฟล์จะยังเป็นของแบบฟอร์มเปล่า (ระบบที่อ่านไฟล์โดยไม่คำนวณสูตร และตัวดูไฟล์ในอีเมล/มือถือ จะเห็นค่าเปล่า)')));
  }

  // ---------------- file I/O ----------------
  function stamp() {
    const d = new Date(), p = n => String(n).padStart(2, '0');
    return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}-${p(d.getHours())}${p(d.getMinutes())}`;
  }
  function download(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = h('a', { href: url, download: name });
    document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }

  /** โหลดแบบฟอร์มจาก ArrayBuffer — ใช้ร่วมกันทั้งไฟล์ที่ผู้ใช้เลือกและแบบฟอร์มที่ฝังไว้ */
  /** สรุปค่าที่อ่านไม่ได้หรือไม่ตรงตัวเลือกหลังเปิดไฟล์ — รายละเอียดค้างอยู่ในแท็บตรวจความครบถ้วนจนกว่าจะแก้ */
  function tellImport() {
    const n = validate().filter(i => i.imp).length;
    if (n) toast(`ไฟล์นี้มีค่าที่อ่านไม่ได้หรือไม่ตรงตัวเลือกของแบบฟอร์ม (${n} รายการ) — แอปเก็บค่าเดิมไว้ให้ตรวจ`, 'error', { label: 'ดูรายการ', fn: () => go('check') }, 15000);
  }
  async function loadTemplateBuffer(buf, name, source, quiet = false) {
    const hex = await sha256Hex(buf);
    const newWb = await XL.open(buf);
    const newTpl = await parseTemplate(newWb);
    const st = await readExistingValues(newWb, newTpl);
    const revision = await detectRevision(newWb);
    dropDraft();
    wb = newWb; tpl = newTpl; tplFileName = name; tplSource = source; adoptState(st); mergeUndo = null; dirty = false; ctlSheet = null; lastCtlSheet = null;
    seedVisited();
    tplMeta = { sha256: hex, meta: newWb.meta || {}, revision, size: buf.byteLength };
    if (source === 'file' && revision.status === 'older') toast(`⚠ ไฟล์นี้เป็นแบบฟอร์ม${revision.label} — ดูคำแนะนำที่หน้าเริ่มต้น`, 'error');
    if (source === 'file' && revision.status === 'unknown') toast('⚠ สูตรในไฟล์นี้ไม่ตรงกับแบบฟอร์มฉบับที่รู้จัก — ดูรายละเอียดที่หน้าเริ่มต้น', 'error');
    if (tpl.version !== T.formYearLabel) toast(`คำเตือน: ไฟล์นี้ระบุ "${tpl.version || 'ไม่ระบุรอบ'}" แต่เครื่องมือนี้ทำไว้สำหรับ "${T.formYearLabel}" — ผังเซลล์อาจไม่ตรง`, 'error');
    if (!quiet) {
      const filledCount = Object.values(st.cells).reduce((n, o) => n + Object.keys(o).length, 0);
      toast(`โหลดแบบฟอร์มแล้ว — ${tpl.controls.length} controls${source === 'file' && filledCount ? `, พบค่าที่กรอกไว้ ${filledCount} ช่อง, Finding ${st.findings.length} ข้อ` : ''}`);
    }
    if (source === 'file') tellImport();
  }
  function confirmReplace() {
    return !(tpl && (dirty || hasData())) || confirm('ข้อมูลที่กรอกอยู่ทั้งหมดจะถูกแทนที่ — ถ้ายังไม่ได้บันทึกงาน (JSON) ข้อมูลจะหาย ดำเนินการต่อ?');
  }
  async function loadTemplateFile(file) {
    if (!confirmReplace()) return;
    try {
      await loadTemplateBuffer(await file.arrayBuffer(), file.name, 'file');
      go('start');
    } catch (err) {
      console.error(err);
      toast('อ่านไฟล์ไม่สำเร็จ: ' + err.message, 'error');
    }
  }
  /** ถอด base64 ของแบบฟอร์มที่ฝังไว้ + ตรวจ SHA-256 ให้ตรงกับไฟล์ต้นฉบับของ ก.ล.ต. */
  async function embeddedBuffer() {
    const E = EMBEDDED_TEMPLATE;
    const bin = atob(E.base64.replace(/\s+/g, ''));
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    if (window.crypto && crypto.subtle) {
      const hex = await sha256Hex(bytes);
      embeddedCheck = { ok: hex === E.sha256, hex };
      if (hex !== E.sha256) throw new Error('SHA-256 ของแบบฟอร์มที่ฝังไว้ไม่ตรงกับค่าที่ระบุ — ไฟล์อาจถูกแก้ไข');
    } else {
      toast('เบราว์เซอร์นี้ตรวจ SHA-256 ไม่ได้ — ข้ามการตรวจความถูกต้องของแบบฟอร์มที่ฝังไว้', 'error');
    }
    return bytes.buffer;
  }
  /** ย้ายข้อมูลที่กรอกอยู่ (รวม JSON-only fields) ไปไว้บนแบบฟอร์มฉบับที่ฝังไว้ — ผังเซลล์ของสองฉบับเหมือนกัน */
  async function migrateToEmbedded() {
    if (!confirm('ย้ายข้อมูลที่กรอกอยู่ทั้งหมดไปใช้แบบฟอร์มฉบับที่ฝังไว้ (แก้ไข 22 ก.ย. 2026)?\nข้อมูลไม่หาย — Export ครั้งต่อไปจะใช้ฉบับใหม่เป็นฐาน')) return;
    const keep = state, oldName = tplFileName, keepVisited = [...visited];
    try {
      await loadTemplateBuffer(await embeddedBuffer(), EMBEDDED_TEMPLATE.fileName, 'embedded', true);
      adoptState(keep);
      seedVisited();
      keepVisited.forEach(v => visited.add(v));
      markDirty();
      toast(`ย้ายข้อมูลจาก ${oldName} ไปแบบฟอร์มฉบับที่ฝังไว้แล้ว — อย่าลืมบันทึกงาน (JSON)`);
      render();
    } catch (err) {
      console.error(err);
      toast('ย้ายข้อมูลไม่สำเร็จ: ' + err.message, 'error');
    }
  }
  async function startBlank() {
    if (!confirmReplace()) return;
    try {
      await loadTemplateBuffer(await embeddedBuffer(), EMBEDDED_TEMPLATE.fileName, 'embedded');
      go('basic');
    } catch (err) {
      console.error(err);
      toast('โหลดแบบฟอร์มที่ฝังไว้ไม่สำเร็จ: ' + err.message, 'error');
    }
  }
  function hasData() {
    // ไม่นับ C26 ที่ยังเป็นค่าเริ่มต้นของแบบฟอร์ม (ไม่ใช่ข้อมูลที่ผู้ใช้กรอก)
    const n = Object.entries(state.cells).reduce((sum, [sh, o]) =>
      sum + Object.keys(o).filter(ref => !(sh === T.basic.sheet && ref === 'C26' && o[ref] === T.rlaDefault)).length, 0);
    return n || state.findings.length || Object.keys(state.notes).length || scopeInfo().types.length || !!state.prior;
  }

  // ---------------- tab: reports (Phase 2) ----------------
  let reportKind = 'summary';
  let dailyDay = '';        // '' = วันนี้ (ไม่เก็บใน JSON เพื่อไม่ให้ค้างเป็นวันเก่า)
  let dailyDetail = true;   // แสดงข้อความของ Finding ใหม่
  function reportCtx() {
    const rs = state.report || (state.report = freshReportSettings());
    return {
      h, T, tpl, state, getVal, ctlValue, parseIds,
      settings: { asOf: rs.asOf || todayISO(), includeNotes: !!rs.includeNotes },
      score: Scoring.compute(tpl.controls, ctlValue, getVal(T.basic.sheet, 'C26')),
      applies: c => isApplicable(c, companyCol()), rla: getVal(T.basic.sheet, 'C26'),
      daily: { day: dailyDay || todayISO(), detail: dailyDetail, log: state.log, applies: c => isApplicable(c, companyCol()) },
    };
  }
  async function copyDaily() {
    const text = Reports.dailyText(reportCtx());
    let ok = false;
    try { await navigator.clipboard.writeText(text); ok = true; } catch (e) {
      const ta = h('textarea', { class: 'offscreen' }, text);
      document.body.append(ta); ta.select();
      try { ok = document.execCommand('copy'); } catch (e2) { ok = false; }
      ta.remove();
    }
    toast(ok ? 'คัดลอกสรุปแล้ว — วางในแชทหรืออีเมลได้เลย' : 'เบราว์เซอร์ไม่อนุญาตให้คัดลอก', ok ? 'info' : 'error');
  }
  function renderReports() {
    if (reportKind === 'compare' && !state.prior) reportKind = 'summary';
    const rs = state.report || (state.report = freshReportSettings());
    const setRs = (k, v) => { rs[k] = v; markDirty(); drawPreview(); };
    const preview = h('div', { class: 'paper-wrap' });
    const dailyBar = h('div', { class: 'card daily-bar' },
      h('label', {}, 'วันที่สรุป ', h('input', { type: 'date', value: dailyDay || todayISO(), onchange: e => { dailyDay = e.target.value === todayISO() ? '' : e.target.value; drawPreview(); } })),
      h('label', {}, h('input', { type: 'checkbox', checked: dailyDetail, onchange: e => { dailyDetail = e.target.checked; drawPreview(); } }), ' แสดงข้อความของ Finding ใหม่'),
      h('button', { class: 'btn', onclick: copyDaily }, 'คัดลอกเป็นข้อความ'));
    function drawPreview() {
      dailyBar.hidden = reportKind !== 'daily';
      const rep = Reports.build(reportKind, reportCtx());
      preview.replaceChildren(h('div', { class: 'paper ' + rep.orientation }, rep.el));
    }
    const kindBtns = h('div', { class: 'seg' }, Object.entries(Reports.KINDS).filter(([k]) => k !== 'compare' || state.prior).map(([k, m]) =>
      h('button', { class: k === reportKind ? 'active' : '', onclick: e => { reportKind = k; kindBtns.querySelectorAll('button').forEach(b => b.classList.remove('active')); e.target.classList.add('active'); drawPreview(); } }, m.title)));
    drawPreview();
    return h('section', { class: 'page' },
      h('h2', {}, '6. รายงาน (พิมพ์เป็น PDF)'),
      h('div', { class: 'card' },
        h('div', { class: 'grid' },
          h('label', { class: 'field' }, h('span', { class: 'lbl' }, 'Document code (footer ซ้าย)'), h('input', { type: 'text', value: rs.docCode, placeholder: 'เว้นว่างได้', oninput: e => setRs('docCode', e.target.value) })),
          h('label', { class: 'field' }, h('span', { class: 'lbl' }, 'Report reference (footer กลาง)'), h('input', { type: 'text', value: rs.reportRef, placeholder: 'เว้นว่างได้ เช่น IA-XX/2026', oninput: e => setRs('reportRef', e.target.value) })),
          h('label', { class: 'field' }, h('span', { class: 'lbl' }, 'ข้อมูล ณ วันที่ (ใช้คำนวณ Finding เลยกำหนด)'), h('input', { type: 'date', value: rs.asOf || todayISO(), onchange: e => setRs('asOf', e.target.value) })),
          h('label', { class: 'field check' }, h('input', { type: 'checkbox', checked: !!rs.includeNotes, onchange: e => setRs('includeNotes', e.target.checked) }), h('span', {}, 'รวมบันทึกผู้ตรวจ (working note / evidence ref) ในรายงาน Detailed'))),
        h('p', { class: 'hint' }, 'พิมพ์ด้วย Chrome หรือ Edge → เลือก "Save as PDF" · ปิดตัวเลือก "Headers and footers" ของเบราว์เซอร์ (รายงานมีหัว/ท้ายกระดาษของตัวเองพร้อมเลขหน้า X/Y) · ป้าย "ข้อมูลลับ — ใช้ภายในเท่านั้น" อยู่ทุกหน้า')),
      h('div', { class: 'report-bar' }, kindBtns, h('button', { class: 'btn primary', onclick: () => printReport(reportKind) }, '🖨 พิมพ์ / Save as PDF')),
      dailyBar,
      preview);
  }
  function cssStr(s) { return '"' + String(s || '').replace(/\\/g, '\\\\').replace(/"/g, '\\"').replace(/[\r\n]+/g, ' ') + '"'; }
  let printCleanup = null;
  function printReport(kind) {
    if (printCleanup) printCleanup(); // ล้างของรอบก่อน (กรณีเบราว์เซอร์ไม่ส่ง afterprint)
    const ctx = reportCtx();
    const rep = Reports.build(kind, ctx);
    const rs = state.report || freshReportSettings();
    $('#printArea').replaceChildren(rep.el);
    document.body.classList.add('print-mode');
    const box = 'font-family: Sarabun, "TH Sarabun New", sans-serif; font-size: 8pt; color: #5a636e;';
    const sheet = new CSSStyleSheet();
    sheet.replaceSync(`@page { size: A4 ${rep.orientation}; margin: 15mm 12mm 14mm 12mm;
      @top-left { content: ${cssStr(rep.title + ' · IT Audit ก.ล.ต. รอบปี 2569')}; ${box} }
      @top-right { content: "ข้อมูลลับ — ใช้ภายในเท่านั้น"; ${box} color: #b3261e; font-weight: 700; }
      @bottom-left { content: ${cssStr(rs.docCode)}; ${box} }
      @bottom-center { content: ${cssStr(rs.reportRef)}; ${box} }
      @bottom-right { content: "หน้า " counter(page) "/" counter(pages); ${box} } }`);
    document.adoptedStyleSheets = [sheet];
    const oldTitle = document.title;
    document.title = rep.fileTitle;
    // ล้างหน้าพิมพ์เมื่อเบราว์เซอร์แจ้งว่าพิมพ์เสร็จ (afterprint) — ไม่ใช้การจับเวลา เพราะบางเบราว์เซอร์เปิดหน้าต่างพิมพ์แบบไม่บล็อก
    const cleanup = () => {
      if (printCleanup !== cleanup) return;
      printCleanup = null;
      window.removeEventListener('afterprint', cleanup);
      document.body.classList.remove('print-mode');
      document.adoptedStyleSheets = [];
      $('#printArea').replaceChildren();
      document.title = oldTitle;
    };
    printCleanup = cleanup;
    window.addEventListener('afterprint', cleanup);
    window.print();
  }

  function saveJson() {
    if (!tpl) return;
    keepDraft();
    const bad = Object.fromEntries(tpl.controls.filter(c => badOf(c)).map(c => [c.id, badOf(c)]));
    const payload = {
      app: T.appId, schemaVersion: SCHEMA_VERSION, formVersion: tpl.version,
      savedAt: new Date().toISOString(),
      note: 'ไฟล์นี้มีข้อมูลการตรวจสอบ — เก็บตามนโยบายข้อมูลลับของบริษัท',
      cells: state.cells, findings: state.findings, notes: state.notes, report: state.report, scope: scopeInfo(), log: state.log, prior: state.prior || undefined, bad: Object.keys(bad).length ? bad : undefined,
    };
    download(new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' }), `ITAudit2569_work_${stamp()}.json`);
    dirty = false; updateHeader();
    toast(state.prior ? `บันทึกงาน (JSON) แล้ว — ไฟล์นี้มีผลตรวจปี ${state.prior.year} ด้วย ระวังตอนส่งต่อ` : 'บันทึกงาน (JSON) แล้ว');
  }

  /** ตรวจรูปร่างและชนิดข้อมูลของ JSON ที่โหลด (ไฟล์อาจถูกแก้ด้วยมือ) — เก็บเฉพาะสิ่งที่แอปรู้จัก และแปลงค่าเป็นข้อความ */
  function sanitizeLoaded(data) {
    const str = v => (v === null || v === undefined) ? '' : String(v);
    const isObj = o => o && typeof o === 'object' && !Array.isArray(o);
    const badKey = k => k === '__proto__' || k === 'constructor' || k === 'prototype';
    const cells = {};
    for (const [sheet, o] of Object.entries(isObj(data.cells) ? data.cells : {})) {
      if (badKey(sheet) || !isObj(o)) continue;
      for (const [ref, v] of Object.entries(o)) {
        if (!/^[A-Z]{1,3}\d{1,7}$/.test(ref) || isObj(v) || Array.isArray(v) || str(v) === '') continue;
        (cells[sheet] || (cells[sheet] = {}))[ref] = str(v);
      }
    }
    const seen = new Set();
    const findings = (Array.isArray(data.findings) ? data.findings : []).filter(isObj).map(f => {
      const n = newFinding();
      for (const k of ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'closed', 'why']) if (f[k] !== undefined && !isObj(f[k])) n[k] = str(f[k]);
      n.status = f.status === 'Closed' ? 'Closed' : 'Open';
      n.pending = f.pending ? '1' : '';
      if (typeof f.uid === 'string' && /^[\w-]{1,40}$/.test(f.uid) && !seen.has(f.uid)) n.uid = f.uid;
      seen.add(n.uid);
      return n;
    });
    const notes = {};
    for (const [id, o] of Object.entries(isObj(data.notes) ? data.notes : {})) {
      if (badKey(id) || !isObj(o)) continue;
      const n = {};
      if (o.note && !isObj(o.note)) n.note = str(o.note);
      if (o.evidence && !isObj(o.evidence)) n.evidence = str(o.evidence);
      if (Object.keys(n).length) notes[id] = n;
    }
    const bad = {};
    for (const c of tpl.controls) if (!c.fixed && isObj(data.bad) && typeof data.bad[c.id] === 'string' && clean(data.bad[c.id])) bad[c.id] = clean(data.bad[c.id]);
    const r = isObj(data.report) ? data.report : {};
    const report = { docCode: isObj(r.docCode) ? '' : str(r.docCode), reportRef: isObj(r.reportRef) ? '' : str(r.reportRef), asOf: /^\d{4}-\d{2}-\d{2}$/.test(str(r.asOf)) ? str(r.asOf) : '', includeNotes: r.includeNotes === true };
    const sc = isObj(data.scope) ? data.scope : {};
    const strList = a => [...new Set((Array.isArray(a) ? a : []).filter(x => typeof x === 'string'))];
    const scope = { types: strList(sc.types), auto: strList(sc.auto), reasons: {} };
    for (const [k, v] of Object.entries(isObj(sc.reasons) ? sc.reasons : {})) if (!badKey(k) && typeof v === 'string' && v) scope.reasons[k] = v;
    return { cells, findings, notes, report, scope, log: Merge.sanitizeLog(data.log), prior: Prior.sanitize(data.prior, tpl), bad };
  }

  /** แปลงข้อมูลจาก JSON เป็นงานที่ใช้ได้ — ใช้ร่วมกันทั้งการโหลดและการรวมงาน */
  function readWork(data) {
    const st = sanitizeLoaded(data);
    st.scope.types = st.scope.types.filter(n => tpl.scopeTypes.some(t => t.name === n));
    const { ids, fixed } = tidy(st, tpl); // ids = ผลประเมินที่ไม่ตรงตัวเลือก, fixed = ค่าในข้อที่แบบฟอร์มล็อกไว้ (ไม่รับ)
    return { st, ids, fixed };
  }
  async function loadJsonFile(file) {
    try {
      const data = JSON.parse(await file.text());
      if (data.app !== T.appId) throw new Error('ไฟล์นี้ไม่ได้มาจากเครื่องมือนี้ (app id ไม่ตรง)');
      if (tpl && (dirty || hasData()) && !confirm('โหลดงานจาก JSON จะแทนที่ข้อมูลปัจจุบันทั้งหมด — ดำเนินการต่อ?')) return;
      // ยังไม่ได้เลือกแบบฟอร์ม → ใช้แบบฟอร์มที่ฝังไว้เป็นฐาน
      if (!tpl) await loadTemplateBuffer(await embeddedBuffer(), EMBEDDED_TEMPLATE.fileName, 'embedded', true);
      if (data.formVersion && tpl.version && data.formVersion !== tpl.version) toast(`คำเตือน: JSON บันทึกจากแบบฟอร์ม "${data.formVersion}" แต่ไฟล์ที่โหลดอยู่คือ "${tpl.version}"`, 'error');
      if (Number(data.schemaVersion) > SCHEMA_VERSION) toast('คำเตือน: ไฟล์ JSON นี้บันทึกจากเครื่องมือเวอร์ชันใหม่กว่า — ข้อมูลบางส่วนอาจไม่ถูกอ่าน', 'error');
      const { st, ids, fixed } = readWork(data);
      dropDraft();
      adoptState(st); mergeUndo = null;
      if (ids.length + fixed) toast(`ข้ามผลประเมิน ${ids.length + fixed} ข้อใน JSON ที่ไม่ใช่ค่าที่แบบฟอร์มรับ`, 'error');
      tellImport();
      if (state.findings.length > T.findings.rows.length) toast(`คำเตือน: JSON มี Finding ${state.findings.length} ข้อ เกินที่แบบฟอร์มรองรับ (${T.findings.rows.length})`, 'error');
      seedVisited();
      dirty = false;
      toast(`โหลดงานแล้ว (บันทึกเมื่อ ${data.savedAt ? new Date(data.savedAt).toLocaleString('th-TH') : '-'}) — ฐานแบบฟอร์ม: ${tplSource === 'embedded' ? 'แบบฟอร์มที่ฝังไว้' : tplFileName}`);
      if (tab === 'start') go('basic'); else { render(); updateHeader(); }
    } catch (err) {
      toast('โหลด JSON ไม่สำเร็จ: ' + err.message, 'error');
    }
  }

  // ---------------- รวมงานจากทีม ----------------
  async function openMerge(files) {
    if (drawer) closeDrawer('navigate');
    try {
      if (!tpl) await loadTemplateBuffer(await embeddedBuffer(), EMBEDDED_TEMPLATE.fileName, 'embedded', true);
      const works = [], problems = [];
      for (const file of files) {
        try {
          const data = JSON.parse(await file.text());
          if (data.app !== T.appId) throw new Error('ไม่ใช่ไฟล์งาน (JSON) ของเครื่องมือนี้');
          if (data.formVersion && tpl.version && data.formVersion !== tpl.version) throw new Error(`บันทึกจากแบบฟอร์ม "${data.formVersion}" ซึ่งคนละรอบกับงานหลัก`);
          const { st, ids, fixed } = readWork(data);
          if (ids.length + fixed) problems.push(`${file.name}: ข้ามผลประเมิน ${ids.length + fixed} ข้อที่ไม่ใช่ค่าที่แบบฟอร์มรับ${ids.length ? ` (${idList(ids)})` : ''}`);
          if (Merge.aheadOf(st.log, new Date().toISOString())) problems.push(`${file.name}: เวลาที่แก้ล้ำหน้ากว่าเครื่องนี้ — นาฬิกาของเครื่องอาจตั้งไม่ตรง ตรวจรายการ "เปลี่ยน" ให้ละเอียด`);
          if (!Object.keys(st.log.c).length && !Object.keys(st.log.f).length) problems.push(`${file.name}: ไม่มีเวลาที่แก้ (บันทึกจากรุ่นก่อน v2.4.0 หรือยังไม่ได้ประเมิน) — ถ้าค่าต่างจากงานหลัก แอปจะให้เลือกเอง`);
          let name = file.name;
          for (let i = 2; works.some(w => w.name === name); i++) name = `${file.name} (${i})`;
          works.push({ name, state: st, log: st.log });
        } catch (err) { problems.push(`${file.name}: อ่านไม่ได้ — ${err.message}`); }
      }
      showMerge(works, problems);
    } catch (err) {
      console.error(err);
      toast('รวมงานไม่สำเร็จ: ' + err.message, 'error');
    }
  }
  // ข้อมูลแท็บ 1–3 (และการตั้งค่ารายงาน) ใช้ทั้งชุดจากที่เดียว ไม่ผสมทีละช่อง
  const leadSheets = () => [T.basic.sheet, T.systems.sheet, T.scope.sheet];
  /** กรอกแท็บ 1–3 ไว้แค่ไหน — ไม่นับ RLA (C26) เพราะแบบฟอร์มเปล่าตั้งค่ามาให้แล้ว */
  function leadInfo(st) {
    let filled = st.scope.types.length + Object.keys(st.scope.reasons).length;
    for (const s of leadSheets()) filled += Object.keys(st.cells[s] || {}).filter(ref => !(s === T.basic.sheet && ref === 'C26')).length;
    const basic = st.cells[T.basic.sheet] || {}, rla = basic.C26 || '';
    const sorted = o => Object.entries(o || {}).sort((a, b) => a[0] < b[0] ? -1 : 1);
    return { filled, rla, score: filled * 10 + (rla && rla !== T.rlaDefault ? 1 : 0), company: basic.C5 || '',
      key: JSON.stringify([leadSheets().map(s => sorted(st.cells[s])), [...st.scope.types].sort(), sorted(st.scope.reasons)]) };
  }
  /** ตัวเลือก "แท็บ 1–3 ใช้จาก" — งานหลักมาก่อนถ้ากรอกไว้แล้ว ไม่เช่นนั้นเลือกไฟล์ที่กรอกมากที่สุด */
  function leadChoices(works) {
    const main = { name: 'งานหลักที่เปิดอยู่', state: null, info: leadInfo(state) };
    const list = [main];
    for (const w of works) {
      const info = leadInfo(w.state);
      if (info.score && !list.some(x => x.info.key === info.key)) list.push({ name: w.name, state: w.state, info });
    }
    let pick = main;
    if (!main.info.filled) for (const x of list) if (x.info.score > pick.info.score) pick = x;
    return { list, main, pick };
  }
  function takeLead(target, from) {
    const src = Merge.clone(from);
    for (const s of leadSheets()) { if (src.cells[s]) target.cells[s] = src.cells[s]; else delete target.cells[s]; }
    target.scope = src.scope; target.report = src.report;
  }
  function applyMerge(rows, leadFrom, prior) {
    const before = Merge.clone(state);
    const res = Merge.apply({ state, log: state.log }, rows, tpl, new Date().toISOString());
    res.state.log = res.log;
    if (leadFrom) takeLead(res.state, leadFrom);
    if (prior) res.state.prior = prior;
    adoptState(res.state);
    mergeUndo = before;
    seedVisited();
    dirty = true; updateHeader(); render();
    toast('รวมงานแล้ว — อย่าลืมกด "บันทึกงาน (JSON)" เก็บเป็นไฟล์หลัก', 'info', { label: 'ย้อนการรวม', fn: undoMerge }, 15000);
  }
  function undoMerge() {
    if (!mergeUndo) return;
    if (!confirm('ย้อนกลับไปก่อนการรวมครั้งล่าสุด?\nสิ่งที่แก้หลังจากรวมจะหายไปด้วย')) return;
    if (drawer) { drawer.mode = 'cancel'; closeDrawer(); }
    adoptState(mergeUndo); mergeUndo = null;
    seedVisited(); dirty = true; updateHeader(); render();
    toast('ย้อนการรวมแล้ว');
  }
  const FIELD_LABEL = { B: 'หมวด', C: 'control ID', D: 'หัวข้อ', E: 'ข้อตรวจพบ', F: 'ระดับ', G: 'แผนแก้ไข', H: 'กำหนดเสร็จ', I: 'หมายเหตุ', status: 'สถานะ', closed: 'วันที่ปิด', pending: 'ยังไม่สรุประดับ', why: 'เหตุผลที่ยังไม่สรุประดับ' };
  const fieldText = (k, v) => k === 'pending' ? (v ? 'ติ๊กไว้' : 'ไม่ได้ติ๊ก') : (trunc(v, 200) || '(ว่าง)');
  const missingFields = f => ['C', 'B', 'D', 'E', 'F', 'G', 'H'].filter(k => !clean(f[k])).map(k => k === 'F' && Merge.isPending(f) ? 'รอสรุประดับ' : FIELD_LABEL[k]);
  function showMerge(works, problems) {
    const rows = Merge.plan({ state, log: state.log }, works, tpl);
    const act = rows.filter(r => r.kind !== 'same');
    const old = $('#mergeDlg'); if (old) old.remove();
    const when = at => at && at > '2000' ? ` · ${fmtDT(at)}` : '';
    const errBox = h('p', { class: 'warn-text', role: 'alert' });
    const lead = leadChoices(works);
    const leadBox = h('div', { class: 'mg-lead' }), leadWarn = h('div'), sheetBox = h('div'), nothing = h('div');
    if (lead.list.length > 1) {
      const sel = selectEl(lead.list.map((_, i) => String(i)), String(lead.list.indexOf(lead.pick)), v => { lead.pick = lead.list[+v]; refresh(); }, null);
      sel.id = 'mergeLead';
      sel.querySelectorAll('option').forEach(o => { const x = lead.list[+o.value]; o.textContent = `${x.name} — ${x.info.filled ? `กรอก ${x.info.filled} รายการ` : 'ยังไม่ได้กรอก'}${x.info.company ? ' · ' + trunc(x.info.company, 40) : ''} · RLA ${x.info.rla || '–'}`; });
      leadBox.append(h('label', {}, h('strong', {}, 'แท็บ 1–3 ใช้จาก '), sel),
        h('p', { class: 'hint' }, 'ข้อมูลทั่วไป, RLA, ระบบ IT, ขอบเขต และการตั้งค่ารายงาน ใช้ทั้งชุดจากที่เดียว ไม่ผสมกัน'), leadWarn);
    }
    function paintLead() {
      const files = lead.list.filter(x => x.state && x.info.filled), msgs = [];
      if (lead.pick === lead.main && files.length) msgs.push(`${files.map(x => x.name).join(', ')} มีข้อมูลแท็บ 1–3 ที่ต่างจากงานหลัก และจะไม่ถูกนำเข้า`);
      if (lead.pick !== lead.main && lead.main.info.filled) msgs.push('ข้อมูลแท็บ 1–3 ของงานหลักจะถูกแทนที่ทั้งชุด');
      if (lead.pick !== lead.main && files.length > 1) msgs.push('มีมากกว่า 1 ไฟล์ที่กรอกแท็บ 1–3 — ตรวจว่าเลือกไฟล์ของ audit lead');
      if (files.concat(lead.main).some(x => x.info.filled > lead.pick.info.filled)) msgs.push('ชุดที่เลือกกรอกน้อยกว่าอีกชุดหนึ่ง');
      leadWarn.replaceChildren(...msgs.map(m => h('p', { class: 'warn-text small' }, '⚠ ' + m)));
    }
    const pr = Prior.planMerge(state.prior, works), priorNews = !!pr && !!(pr.from || pr.updated);
    const usePrior = () => priorNews && pr.on;
    const priorEl = !pr || !(priorNews || pr.conflicts.length) ? null : h('div', { class: 'mg-lead mg-prior' },
      priorNews ? h('label', {}, h('input', { type: 'checkbox', checked: true, onchange: e => { pr.on = e.target.checked; refresh(); } }),
        h('strong', {}, pr.from ? `นำผลปี ${pr.year} จาก ${pr.from} เข้ามาเป็นข้อมูลอ้างอิง` : `อัปเดตผลติดตาม Finding ปี ${pr.year} ${pr.updated} ข้อ`)) : null,
      pr.conflicts.length ? h('p', { class: 'warn-text small' }, `⚠ ${pr.conflicts.join(', ')} อ้างอิงผลปีก่อนคนละชุดกับ${pr.from ? ' ' + pr.from : 'งานหลัก'} — ไม่นำเข้าส่วนนั้น`) : null);
    const idle = () => !act.some(r => r.kind !== 'keep') && lead.pick === lead.main && !priorNews;
    const countEl = h('span', { class: 'muted' });
    const okBtn = h('button', { class: 'btn primary' }, 'ยืนยันการรวม');

    /** Finding หลังรวมตามที่ติ๊กไว้ตอนนี้ — ใช้นับจำนวนและหาข้อที่อาจซ้ำ */
    function finalFindings() {
      const map = new Map(state.findings.map(f => [f.uid, f]));
      for (const r of act) if (r.type === 'f' && r.on) { if (r.after) map.set(r.key, r.after); else map.delete(r.key); }
      return map;
    }
    const dupBoxes = [];
    function refresh() {
      const fin = finalFindings();
      for (const { r, box } of dupBoxes) {
        const ids = r.on && r.after ? parseIds(r.after.C) : [];
        const hit = [...fin].filter(([uid, f]) => uid !== r.key && parseIds(f.C).some(id => ids.includes(id)));
        box.replaceChildren(...(hit.length ? [h('span', { class: 'badge-pending' }, 'อาจซ้ำ'), h('span', { class: 'small' }, ` อ้าง control เดียวกับ: ${hit.map(([, f]) => `"${trunc(f.E, 50) || '(ไม่มีข้อความ)'}"`).join(', ')}`)] : []));
      }
      const over = fin.size > T.findings.rows.length;
      errBox.textContent = over ? `รวมแล้วมี Finding ${fin.size} ข้อ เกินที่แบบฟอร์มรองรับ (${T.findings.rows.length}) — ติ๊กบางข้อออกก่อน` : '';
      const n = act.filter(r => r.on).length;
      countEl.textContent = `นำเข้า ${n} รายการ${lead.pick !== lead.main ? ' + แท็บ 1–3' : ''}${usePrior() ? ' + ผลปีก่อน' : ''}`;
      okBtn.disabled = over || (idle() && !act.some(r => r.on));
      paintLead(); paintSheets();
      nothing.replaceChildren(...(idle() ? [h('p', { class: works.length ? 'ok-text' : 'warn-text' }, works.length ? '✓ ไม่มีรายการใหม่ — งานหลักเป็นปัจจุบันแล้ว' : 'ไม่มีไฟล์ที่รวมได้')] : []));
    }
    const tick = r => h('input', { type: 'checkbox', checked: r.on, 'aria-label': 'นำเข้า ' + r.key, onchange: e => { r.on = e.target.checked; refresh(); } });
    const show = (r, v) => v ? (r.type === 'n' ? trunc(v, 160) : v) : '(ว่าง)';
    function scalarRow(r) {
      const id = r.type === 'n' ? r.key.replace('|note', ' · Working note').replace('|evidence', ' · Evidence ref') : r.key;
      const pick = r.opts.length > 1
        ? selectEl(r.opts.map((_, i) => String(i)), String(Math.max(0, r.opts.findIndex(o => o.v === r.pick.v))), v => { r.pick = r.auto && r.opts[+v].v === r.auto.v ? r.auto : r.opts[+v]; }, null)
        : null;
      if (pick) pick.querySelectorAll('option').forEach(o => { const c = r.opts[+o.value]; o.textContent = `${show(r, c.v)} — ${c.src}${when(c.at)}`; });
      return h('tr', {}, h('td', { class: 'num' }, tick(r)), h('td', {}, id),
        h('td', {}, show(r, r.mine.v), h('div', { class: 'muted small' }, r.mine.v ? 'งานหลัก' + when(r.mine.at) : '')),
        h('td', {}, pick || [h('strong', {}, show(r, r.pick.v)), h('div', { class: 'muted small' }, r.pick.src + when(r.pick.at))],
          pick ? h('div', { class: 'warn-text small' }, 'มีมากกว่า 1 ค่า — เลือกของที่แก้ล่าสุดไว้ให้') : null));
    }
    const scalarTable = list => h('div', { class: 'tablewrap' }, h('table', { class: 'grid-table' },
      h('thead', {}, h('tr', {}, ['นำเข้า', 'ข้อ', 'เดิม', 'ใหม่'].map(x => h('th', {}, x)))), h('tbody', {}, list.map(scalarRow))));
    function findingRow(r) {
      const f = r.after || r.mine, miss = r.after ? missingFields(r.after) : [];
      const dup = h('div'); dupBoxes.push({ r, box: dup });
      const changes = r.mine && r.after ? Merge.FIELDS.filter(k => r.mine[k] !== r.after[k]) : [];
      return h('div', { class: 'mg-find' }, h('label', {}, tick(r), h('div', {},
        h('div', {}, h('strong', {}, parseIds(f.C).join(', ') || '(ไม่มี control ID)'), f.F ? h('span', { class: 'rating-' + f.F }, ` ${f.F}`) : null, ' ',
          miss.length ? h('span', { class: 'badge-pending', title: 'ยังไม่ได้กรอก: ' + miss.join(', ') }, 'ยังไม่ครบ: ' + miss.join(', ')) : null),
        changes.length ? h('ul', {}, changes.map(k => h('li', {}, `${FIELD_LABEL[k]}: `, h('del', {}, fieldText(k, r.mine[k])), ' → ', h('strong', {}, fieldText(k, r.after[k])),
          r.clash.includes(k) ? h('span', { class: 'warn-text small' }, 'มีคนแก้ช่องนี้มากกว่า 1 คน — ใช้ของที่แก้ล่าสุด') : null)))
          : h('div', { class: 'pre' }, trunc(f.E, 300) || '(ยังไม่มีข้อตรวจพบ)'),
        h('div', { class: 'muted small' }, r.srcs.join(', ') + when(r.afterL && r.afterL.at)), dup)));
    }
    const GROUPS = [
      ['ask', 'ต้องเลือกเอง', 'ค่าต่างกันแต่เทียบเวลาไม่ได้ หรือไม่แน่ใจว่าตั้งใจล้างค่า — ค่าเริ่มต้นคือคงงานหลักไว้ ติ๊กถ้าต้องการใช้ค่าจากไฟล์', true],
      ['add', 'เพิ่ม', '', false], ['change', 'เปลี่ยน', 'ค่าจากไฟล์แก้ทีหลังงานหลัก', true], ['del', 'ลบ', 'ลูกทีมลบหรือล้างรายการที่เคยส่งมา', true],
      ['keep', 'คงงานหลักไว้', 'ค่าต่างกัน แต่งานหลักแก้ทีหลัง — ติ๊กถ้าต้องการใช้ค่าจากไฟล์แทน', false],
    ];
    const sections = GROUPS.map(([k, title, hint, open]) => {
      const sc = act.filter(r => r.kind === k && r.type !== 'f'), fd = act.filter(r => r.kind === k && r.type === 'f');
      if (!sc.length && !fd.length) return null;
      return h('details', { class: 'mg-sec mg-' + k, open: open || (k === 'add' && fd.length > 0) },
        h('summary', {}, h('strong', {}, title), ` — ผลประเมิน ${sc.filter(r => r.type === 'c').length} · บันทึกผู้ตรวจ ${sc.filter(r => r.type === 'n').length} · Finding ${fd.length}`),
        hint ? h('p', { class: 'hint' }, hint) : null,
        fd.map(findingRow),
        sc.length ? (k === 'add' && sc.length > 12 ? h('details', {}, h('summary', {}, `ดูผลประเมินและบันทึกทีละข้อ (${sc.length})`), scalarTable(sc)) : scalarTable(sc)) : null);
    });
    // สรุปราย sheet: แต่ละไฟล์ประเมินมาแล้วกี่ข้อ (นับเฉพาะข้อที่เข้าข่ายตาม RLA ของชุดแท็บ 1–3 ที่เลือก)
    function paintSheets() {
      const col = T.rlaToCol[lead.pick.info.rla] || null;
      const sheetRows = tpl.ctlSheets.map(sh => {
        const list = sh.controls.filter(c => !c.fixed && isApplicable(c, col));
        return { sh, total: list.length, n: works.map(w => list.filter(c => (w.state.cells[c.sheet] || {})[c.cell]).length) };
      }).filter(x => x.n.some(Boolean));
      sheetBox.replaceChildren(...(sheetRows.length ? [h('div', { class: 'tablewrap' }, h('table', { class: 'grid-table mg-sheets' },
        h('thead', {}, h('tr', {}, h('th', {}, 'ประเมินแล้วในแต่ละไฟล์'), works.map(w => h('th', {}, w.name)))),
        h('tbody', {}, sheetRows.map(x => h('tr', {}, h('td', {}, x.sh.short), x.n.map(n => h('td', { class: 'num' }, n ? `${n}/${x.total}` : '–')))))))] : []));
    }
    const dlg = h('dialog', { class: 'merge-dlg', id: 'mergeDlg', 'aria-label': 'รวมงานจากทีม' },
      h('header', {}, h('h2', {}, 'รวมงานจากทีม'), h('button', { class: 'linkbtn dr-x', title: 'ปิด (Esc)', onclick: () => dlg.close() }, '✕')),
      h('div', { class: 'mg-body' },
        h('p', { class: 'hint' }, 'ผลประเมิน, บันทึกผู้ตรวจ และ Finding ใช้ของที่แก้ล่าสุดทีละรายการ'),
        problems.length ? h('div', { class: 'issues' }, h('strong', {}, 'ข้อควรทราบ'), h('ul', {}, problems.map(p => h('li', {}, p)))) : null,
        leadBox, priorEl, sheetBox, nothing,
        sections),
      h('footer', {}, errBox, countEl, h('button', { class: 'btn', onclick: () => dlg.close() }, 'ยกเลิก'), okBtn));
    okBtn.addEventListener('click', () => { dlg.close(); applyMerge(rows, lead.pick.state, usePrior() ? pr.result : null); });
    dlg.addEventListener('close', () => dlg.remove());
    document.body.append(dlg);
    refresh();
    dlg.showModal();
  }

  function buildUpdates() {
    const ups = {};
    const put = (sheet, ref, v) => { if (!ups[sheet]) ups[sheet] = new Map(); ups[sheet].set(ref, v); };
    for (const [sheet, defs] of Object.entries(tpl.fields)) {
      for (const [ref, def] of Object.entries(defs)) {
        const raw = getVal(sheet, ref);
        let v = raw === '' ? null : raw;
        if (v !== null && def.type === 'date' && okDate(v, 'date')) v = XL.isoToSerial(v); // อ่านไม่ได้ → เขียนค่าเดิมกลับ ไม่ทับด้วยค่าว่าง
        else if (v !== null && def.type === 'taxid' && /^\d{12,13}$/.test(v)) v = Number(v);
        put(sheet, ref, v);
      }
    }
    for (const c of tpl.controls) if (!c.fixed) put(c.sheet, c.cell, getVal(c.sheet, c.cell) || null);
    const F = T.findings;
    F.rows.forEach((r, i) => {
      const f = state.findings[i];
      for (const c of F.cols) {
        let v = f ? (f[c.key] || null) : null;
        if (v !== null && c.type === 'month' && okDate(v, 'month')) v = XL.isoToSerial(v);
        if (v !== null && c.type === 'ids') v = parseIds(v).join(', ');
        put(F.sheet, c.col + r, v);
      }
    });
    const fc = findingCounts();
    put(F.sheet, F.countRefs.M, fc.M);
    put(F.sheet, F.countRefs.L, fc.L);
    return ups;
  }

  async function exportXlsx() {
    if (!wb) return;
    keepDraft();
    if (state.findings.length > T.findings.rows.length) { toast(`Finding เกิน ${T.findings.rows.length} ข้อ`, 'error'); return; }
    const ask = validate().filter(i => i.ask).map(i => '• ' + trunc(i.msg, 170));
    if (ask.length && !confirm(`มี ${ask.length} เรื่องที่ควรแก้ก่อน Export\n\n${ask.slice(0, 6).join('\n')}${ask.length > 6 ? `\n• และอีก ${ask.length - 6} เรื่อง` : ''}\n\nกด "ตกลง" เพื่อ Export ต่อ หรือ "ยกเลิก" เพื่อกลับไปดูรายการ`)) { go('check'); return; }
    try {
      const { blob, skipped } = await XL.build(wb, buildUpdates());
      download(blob, `ITAudit2569_filled_${stamp()}.xlsx`);
      if (skipped.length) toast('ข้ามเซลล์ที่มีสูตร: ' + skipped.join(', '), 'error');
      toast('Export xlsx แล้ว — ก่อนนำส่ง ให้เปิดด้วย Excel แล้วกด Save 1 ครั้ง เพื่อให้ sheet สรุปผลถูกคำนวณและบันทึกลงไฟล์ (โน้ต/สถานะ finding อยู่ใน JSON เท่านั้น)', 'warn', null, 12000);
    } catch (err) {
      console.error(err);
      toast('Export ไม่สำเร็จ: ' + err.message, 'error');
    }
  }

  // ---------------- init ----------------
  function init() {
    document.querySelectorAll('#tabs button').forEach(b => b.addEventListener('click', () => go(b.dataset.tab)));
    $('#btnLoadJson').addEventListener('click', () => $('#jsonFile').click());
    $('#btnSaveJson').addEventListener('click', saveJson);
    $('#btnMerge').addEventListener('click', () => $('#mergeFiles').click());
    $('#mergeFiles').addEventListener('change', e => { const fs = [...e.target.files]; e.target.value = ''; if (fs.length) openMerge(fs); });
    $('#btnExport').addEventListener('click', exportXlsx);
    $('#jsonFile').addEventListener('change', e => { if (e.target.files[0]) loadJsonFile(e.target.files[0]); e.target.value = ''; });
    window.addEventListener('beforeunload', e => { if (dirty) { e.preventDefault(); e.returnValue = ''; } });
    window.addEventListener('hashchange', applyRoute);
    document.addEventListener('keydown', e => { if (e.key === 'Escape' && drawer && !$('#mergeDlg')) tryCloseDrawer(); });
    if ('scrollRestoration' in history) history.scrollRestoration = 'manual';
    const v = $('#appVersion'); if (v) v.textContent = 'v' + APP_VERSION;
    updateHeader();
    applyRoute();
  }

  // ตัวช่วยสำหรับชุดทดสอบ — เปิดเฉพาะเมื่อเรียกหน้าเว็บด้วย ?debug=1 (การใช้งานปกติไม่มี object นี้)
  if (/[?&]debug=1(&|$)/.test(location.search)) window.__app = {
    get state() { return state; }, get tpl() { return tpl; }, validate, buildUpdates,
    score: () => Scoring.compute(tpl.controls, ctlValue, getVal(T.basic.sheet, 'C26')),
    setVal, printReport, reportCtx, get undo() { return !!mergeUndo; }, printCleanup: () => { if (printCleanup) printCleanup(); },
    render: () => render(), navigate, get visited() { return [...visited]; }, get drawer() { return drawer; },
  };
  document.addEventListener('DOMContentLoaded', init);
})();
