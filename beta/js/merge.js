/*
 * merge.js — รวมงานจากหลายไฟล์ JSON แบบ "ของที่แก้ล่าสุดชนะ"
 *   - ไม่ยุ่งกับหน้าจอและไม่ยุ่งกับไฟล์ Excel: รับข้อมูลเข้า คืนแผนการรวม แล้วค่อย apply เมื่อผู้ใช้ยืนยัน
 *   - รวมเฉพาะผลประเมินของ control, working note / evidence ref และ Finding
 *   - แท็บ 1–3 ไม่ผสมทีละช่อง: app.js ให้เลือกใช้ทั้งชุดจากงานหลักหรือไฟล์ใดไฟล์หนึ่ง
 *
 * log = เวลาที่แก้ (อยู่ใน JSON เท่านั้น)
 *   c[controlId]          = { at, first }          at = แก้ล่าสุด, first = ประเมินครั้งแรก
 *   n[controlId|note]     = { at, first }          (หรือ controlId|evidence)
 *   f[uid]                = { at, first, k: { ช่อง: เวลา }, del }   first = กรอกครบพอแจ้งครั้งแรก, del = ถูกลบ
 */
'use strict';

const Merge = (() => {
  const FIELDS = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'status', 'closed', 'pending', 'why'];
  const LONG_AGO = '1970-01-01T00:00:00.000Z'; // ประเมินไว้ก่อนมีระบบบันทึกเวลา
  const ISO = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z$/;
  const own = (o, k) => Object.prototype.hasOwnProperty.call(o, k);
  const clone = o => JSON.parse(JSON.stringify(o));
  const isObj = o => !!o && typeof o === 'object' && !Array.isArray(o);

  const freshLog = () => ({ c: {}, n: {}, f: {} });
  /** วันที่ตามเวลาเครื่อง (YYYY-MM-DD) */
  function localDay(iso) {
    const d = new Date(iso), p = n => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
  }
  /** เวลาปัจจุบัน แต่ต้องหลังทุกค่าที่ส่งมา — กันกรณีนาฬิกาของเครื่องอื่นเดินเร็วกว่า */
  function tick(now, ...ats) {
    let ms = Date.parse(now);
    for (const a of ats) if (a) ms = Math.max(ms, Date.parse(a) + 1);
    return new Date(ms).toISOString();
  }
  const minAt = (a, b) => !a ? b : !b ? a : a < b ? a : b;
  const maxAt = (a, b) => !a ? b : !b ? a : a > b ? a : b;
  /** ผู้ตรวจยืนยันว่าเป็นประเด็นแล้ว แต่ยังไม่สรุประดับ — ถ้ามีระดับแล้วถือว่าสรุปแล้วเสมอ */
  const isPending = f => !!(f && !f.F && f.pending);
  /** Finding ที่พร้อมแจ้งเบื้องต้น: มี control ID, ข้อตรวจพบ และระดับ (หรือติ๊กว่ายังไม่สรุประดับ) — แผนแก้ไข/กำหนดเสร็จมักได้จาก auditee ทีหลัง */
  const reportable = f => !!(f && String(f.C || '').trim() && String(f.E || '').trim() && (f.F || isPending(f)));

  /** ภาพรวมค่าที่ติดตามเวลา */
  function view(state, tpl) {
    const v = { c: {}, n: {}, f: {} };
    for (const c of tpl.controls) {
      if (c.fixed) continue;
      const x = state.cells[c.sheet] && state.cells[c.sheet][c.cell];
      if (x) v.c[c.id] = x;
    }
    for (const [id, o] of Object.entries(state.notes)) for (const k of ['note', 'evidence']) if (o[k]) v.n[id + '|' + k] = o[k];
    for (const f of state.findings) { const o = {}; for (const k of FIELDS) o[k] = f[k] || ''; v.f[f.uid] = o; }
    return v;
  }

  /** เทียบภาพก่อน/หลัง แล้วลงเวลาเฉพาะรายการที่เปลี่ยน */
  function stamp(prev, next, log, now) {
    for (const kind of ['c', 'n']) {
      for (const k of new Set([...Object.keys(prev[kind]), ...Object.keys(next[kind])])) {
        const a = prev[kind][k] || '', b = next[kind][k] || '';
        if (a === b) continue;
        const e = own(log[kind], k) ? log[kind][k] : (log[kind][k] = {});
        if (!a && b) {
          // กดล้างแล้วตอบใหม่ในวันเดียวกัน = ยังนับวันประเมินครั้งแรกเดิม
          if (!e.first || (e.at && localDay(e.at) !== localDay(now))) e.first = now;
        } else if (!b && !e.first) e.first = LONG_AGO;
        e.at = tick(now, e.at);
      }
    }
    for (const uid of new Set([...Object.keys(prev.f), ...Object.keys(next.f)])) {
      const a = prev.f[uid], b = next.f[uid];
      const e = own(log.f, uid) ? log.f[uid] : null;
      if (!b) { log.f[uid] = { at: tick(now, e && e.at), del: true }; continue; }
      const changed = FIELDS.filter(k => !a || a[k] !== b[k]);
      if (!changed.length) continue;
      const n = e && !e.del ? e : (log.f[uid] = { k: {} });
      if (!n.k) n.k = {};
      const t = tick(now, e && e.at);
      for (const k of changed) n.k[k] = t;
      n.at = t;
      if (!n.first && reportable(b) && !reportable(a)) n.first = now;
    }
  }

  function sanitizeLog(raw) {
    const out = freshLog();
    if (!isObj(raw)) return out;
    const bad = k => k === '__proto__' || k === 'constructor' || k === 'prototype';
    const t = x => (typeof x === 'string' && ISO.test(x) && !isNaN(Date.parse(x))) ? x : undefined;
    for (const kind of ['c', 'n', 'f']) {
      for (const [k, o] of Object.entries(isObj(raw[kind]) ? raw[kind] : {})) {
        if (bad(k) || !isObj(o) || !t(o.at)) continue;
        const e = { at: o.at };
        if (t(o.first)) e.first = o.first;
        if (kind === 'f') {
          if (o.del === true) e.del = true;
          else { e.k = {}; for (const x of FIELDS) if (isObj(o.k) && t(o.k[x])) e.k[x] = o.k[x]; }
        }
        out[kind][k] = e;
      }
    }
    return out;
  }

  // ---------------- วางแผนการรวม ----------------
  /** เทียบค่าปัจจุบันกับค่าจากไฟล์ → take | keep | ask */
  function compare(cur, c) {
    if (c.v === cur.v) return 'keep';
    const sameLine = !!c.first && c.first === cur.first; // เป็นรายการที่สืบต่อกันมาจริง ไม่ใช่ต่างคนต่างกรอก
    if (!cur.v) return cur.at && sameLine && !(c.at > cur.at) ? 'keep' : 'take';
    if (!c.v) return !c.at ? 'keep' : (sameLine && c.at > cur.at) ? 'take' : (cur.at && c.at <= cur.at) ? 'keep' : 'ask';
    if (!c.at) return cur.at ? 'keep' : 'ask';           // ไม่มีเวลา = เก่ากว่าของที่มีเวลา
    return !cur.at || c.at > cur.at ? 'take' : 'keep';
  }
  // เรียงเก่า → ใหม่เสมอ ผลการรวมจึงไม่ขึ้นกับลำดับไฟล์ที่ผู้ใช้เลือก
  const byTime = (a, b) => (a.at || '') < (b.at || '') ? -1 : (a.at || '') > (b.at || '') ? 1 : 0;
  function planScalar(kind, key, mineV, mineL, files) {
    const mine = { v: mineV, at: mineL.at, first: mineL.first, src: null };
    const cands = [], same = [];
    let cur = mine, ask = null;
    const list = files.map(f => {
      const l = own(f.log[kind], key) ? f.log[kind][key] : {};
      return { v: f.view[kind][key] || '', at: l.at, first: l.first, src: f.name };
    }).sort(byTime);
    for (const c of list) {
      if (c.v === mine.v) { if (c.v) same.push(c); }
      else if (c.v || c.at) cands.push(c); else continue;
      if (c.v === cur.v) {
        // ค่าเดียวกันจากหลายคน → ใช้เวลาที่ใหม่สุด เพื่อให้ผลไม่ขึ้นกับลำดับไฟล์
        cur = Object.assign({}, cur, { at: maxAt(cur.at, c.at), first: minAt(cur.first, c.first) });
        continue;
      }
      const r = compare(cur, c);
      if (r === 'take') { cur = c; ask = null; } else if (r === 'ask') ask = c;
    }
    const opts = [];
    for (const c of cands) if (!opts.some(o => o.v === c.v)) opts.push(c);
    const base = { type: kind, key, mine, opts, same };
    if (cur.v !== mine.v) return Object.assign(base, { kind: !mine.v ? 'add' : !cur.v ? 'del' : 'change', pick: cur, auto: cur, on: true });
    if (ask) return Object.assign(base, { kind: 'ask', pick: ask, auto: null, on: false });
    const shown = opts.filter(o => o.v);
    if (shown.length && mine.v) return Object.assign(base, { kind: 'keep', opts: shown, pick: shown[0], auto: null, on: false });
    return same.length ? Object.assign(base, { kind: 'same' }) : null;
  }
  function planFinding(uid, mine, mineL, files) {
    let cur = mine ? clone(mine) : null, curL = clone(mineL), ask = false;
    const srcs = [], stale = [], seen = {}, clash = new Set();
    const list = files.map(f => {
      const l = own(f.log.f, uid) ? f.log.f[uid] : {};
      return { name: f.name, t: f.view.f[uid] || null, l, at: l.at };
    }).sort(byTime);
    for (const { name, t, l } of list) {
      if (!t) {
        if (l.del && cur) {
          if (!curL.at || l.at > curL.at) { cur = null; curL = { at: l.at, del: true }; srcs.push(name); }
        }
        continue;
      }
      if (!cur) {
        if (curL.del && curL.at >= (l.at || '')) { if (!mine) stale.push({ o: t, l, src: name }); continue; }
        cur = clone(t); curL = clone(l); srcs.push(name);
        continue;
      }
      let took = false, left = false;
      for (const k of FIELDS) {
        if (t[k] !== (mine ? mine[k] : undefined)) { if (own(seen, k) && seen[k] !== t[k]) clash.add(k); seen[k] = t[k]; }
        if (t[k] === cur[k]) { if (l.k && l.k[k]) { curL.k = curL.k || {}; curL.k[k] = maxAt(curL.k[k], l.k[k]); } continue; }
        const ta = l.k && l.k[k], ca = curL.k && curL.k[k];
        const take = ta ? (!ca || ta > ca) : (!ca && !cur[k] && !!t[k]);
        if (take) { cur[k] = t[k]; curL.k = curL.k || {}; if (ta) curL.k[k] = ta; took = true; }
        else if (!ta && !ca && t[k]) { ask = true; left = true; }
        else if (t[k]) left = true;
      }
      curL.at = maxAt(curL.at, l.at);
      curL.first = minAt(curL.first, l.first);
      if (took) srcs.push(name);
      if (left) stale.push({ o: t, l, src: name });
    }
    const diff = (a, b) => (!a || !b) ? a !== b : FIELDS.some(k => a[k] !== b[k]);
    const base = { type: 'f', key: uid, mine, srcs: [...new Set(srcs)], clash: srcs.length > 1 ? [...clash] : [] };
    if (diff(mine, cur)) return Object.assign(base, { kind: !mine ? 'add' : !cur ? 'del' : 'change', after: cur, afterL: curL, auto: true, on: true });
    if (stale.length) {
      const s = stale[stale.length - 1];
      return Object.assign(base, { kind: ask ? 'ask' : 'keep', after: clone(s.o), afterL: clone(s.l), srcs: [s.src], auto: false, on: false, quietL: curL });
    }
    return mine ? Object.assign(base, { kind: 'same', quietL: curL }) : null;
  }

  /** @param mine {state, log} @param files [{name, state, log}] */
  function plan(mine, files, tpl) {
    const mv = view(mine.state, tpl);
    const fs = files.map(f => ({ name: f.name, log: f.log, view: view(f.state, tpl) }));
    const rows = [];
    const get = (o, k) => own(o, k) ? o[k] : {};
    for (const c of tpl.controls) {
      if (c.fixed) continue;
      const r = planScalar('c', c.id, mv.c[c.id] || '', get(mine.log.c, c.id), fs);
      if (r) rows.push(r);
    }
    for (const c of tpl.controls) for (const k of ['note', 'evidence']) {
      const key = c.id + '|' + k;
      const r = planScalar('n', key, mv.n[key] || '', get(mine.log.n, key), fs);
      if (r) rows.push(r);
    }
    const uids = new Set([...Object.keys(mv.f), ...fs.flatMap(f => Object.keys(f.view.f))]);
    for (const uid of uids) {
      const r = planFinding(uid, mv.f[uid] || null, get(mine.log.f, uid), fs);
      if (r) rows.push(r);
    }
    return rows;
  }

  /** ใช้แผนที่ผู้ใช้ยืนยัน → คืน {state, log} ชุดใหม่ (ไม่แก้ของเดิม) */
  function apply(mine, rows, tpl, now) {
    const state = clone(mine.state), log = clone(mine.log);
    for (const r of rows) {
      if (r.type === 'f') { applyFinding(state, log, r, now); continue; }
      const old = own(log[r.type], r.key) ? log[r.type][r.key] : {};
      if (r.kind === 'same' || (r.kind === 'keep' && !r.on)) {
        for (const s of r.same) { old.at = maxAt(old.at, s.at); old.first = minAt(old.first, s.first); }
        if (old.at) log[r.type][r.key] = old;
        continue;
      }
      const ats = [r.mine.at, ...r.opts.map(o => o.at)];
      if (r.on) {
        put(state, tpl, r, r.pick.v);
        const at = r.pick === r.auto ? r.pick.at : tick(now, ...ats);
        if (at) log[r.type][r.key] = { at, first: r.pick.first || (r.pick.v ? undefined : r.mine.first) };
        else delete log[r.type][r.key];
      } else {
        // ผู้ใช้ไม่รับค่าจากไฟล์ → บันทึกว่าตัดสินแล้ว รอบหน้าจะไม่ขึ้นมาอีกถ้าไฟล์นั้นไม่ได้แก้เพิ่ม
        log[r.type][r.key] = { at: tick(now, ...ats), first: r.mine.v ? r.mine.first : (r.pick.first || LONG_AGO) };
      }
    }
    return { state, log };
  }
  function put(state, tpl, r, v) {
    if (r.type === 'c') {
      const c = tpl.controlsById[r.key];
      const s = state.cells[c.sheet] || (state.cells[c.sheet] = {});
      if (v) s[c.cell] = v; else delete s[c.cell];
      return;
    }
    const i = r.key.lastIndexOf('|'), id = r.key.slice(0, i), k = r.key.slice(i + 1);
    const n = state.notes[id] || (state.notes[id] = {});
    if (v) n[k] = v; else delete n[k];
    if (!Object.keys(n).length) delete state.notes[id];
  }
  function applyFinding(state, log, r, now) {
    const i = state.findings.findIndex(f => f.uid === r.key);
    const old = own(log.f, r.key) ? log.f[r.key] : {};
    if (r.kind === 'same' || (r.kind === 'keep' && !r.on)) { if (r.mine && r.quietL && r.quietL.at) log.f[r.key] = r.quietL; return; }
    if (r.on) {
      if (!r.after) state.findings.splice(i, 1);
      else if (i < 0) state.findings.push(Object.assign({ uid: r.key }, r.after));
      else Object.assign(state.findings[i], r.after);
      const l = clone(r.afterL);
      if (!r.auto && r.after) {
        const t = tick(now, old.at, l.at);
        l.k = l.k || {}; l.at = t; delete l.del;
        for (const k of FIELDS) if (!r.mine || r.mine[k] !== r.after[k]) l.k[k] = t;
        l.first = minAt(old.first, l.first);
      }
      if (r.after && !l.first && reportable(r.after) && !reportable(r.mine) && l.at) l.first = now;
      if (l.at) log.f[r.key] = l; else delete log.f[r.key];
      return;
    }
    const t = tick(now, old.at, r.afterL && r.afterL.at);
    if (!r.mine) { log.f[r.key] = { at: t, del: true }; return; }
    const l = Object.assign({ k: {} }, old, { at: t });
    l.k = Object.assign({}, l.k);
    for (const k of FIELDS) if (!r.after || r.after[k] !== r.mine[k]) l.k[k] = t;
    log.f[r.key] = l;
  }

  /** เวลาที่ล้ำหน้ากว่าเครื่องนี้มาก แปลว่านาฬิกาเครื่องใดเครื่องหนึ่งไม่ตรง */
  function aheadOf(log, now, tolMs = 600000) {
    const lim = new Date(Date.parse(now) + tolMs).toISOString();
    return ['c', 'n', 'f'].some(k => Object.values(log[k]).some(e => e.at > lim));
  }

  return { FIELDS, LONG_AGO, freshLog, sanitizeLog, view, stamp, plan, apply, aheadOf, localDay, reportable, isPending, clone };
})();
if (typeof module !== 'undefined') module.exports = Merge;
