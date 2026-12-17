
// ===== overrides of Google-only helpers (the originals were renamed *_orig_ by build.mjs) =====
function ensureHeaders_() {}
function out_(o) { return o; }
function folder_() { return __folder('item'); }
function houseFolder_() { return __folder('house'); }
function slipFolder_() { return __folder('slip'); }

// ===== D1 storage =====
const __SCHEMA = [
  'CREATE TABLE IF NOT EXISTS rows (sheet TEXT NOT NULL, rid TEXT NOT NULL, pos REAL NOT NULL, v TEXT NOT NULL, PRIMARY KEY (sheet, rid))',
  'CREATE TABLE IF NOT EXISTS meta (sheet TEXT PRIMARY KEY, head TEXT NOT NULL, ver INTEGER NOT NULL DEFAULT 0)',
  'CREATE TABLE IF NOT EXISTS kv (k TEXT PRIMARY KEY, v TEXT, exp INTEGER)',
  'CREATE TABLE IF NOT EXISTS guard (ok INTEGER CHECK (ok = 1))'
];
let __schemaOk = false;
async function __schema(db) { if (__schemaOk) return; await db.batch(__SCHEMA.map(q => db.prepare(q))); __schemaOk = true; }

const __HEAD = n => n === 'Settings' ? ['key', 'value'] : (TABLES[n] || null);

// Sheets stay parsed in memory between requests (per isolate) and are re-read only when their version changed.
// One round trip reads every sheet's version (+ the kv rows); a second one only when some sheet changed.
const __cache = {};
async function __loadAll(db, raw) {
  const [kvr, metas] = await db.batch([
    db.prepare('SELECT k, v, exp FROM kv WHERE exp = 0 OR exp IS NULL OR exp > ?').bind(Date.now()),
    db.prepare('SELECT sheet, head, ver FROM meta')
  ]);
  const kv = {}; kvr.results.forEach(x => { kv[x.k] = { v: x.v, exp: x.exp || 0 }; });
  const mv = {}; metas.results.forEach(m => { mv[m.sheet] = m; });
  const need = Object.keys(mv).filter(n => !(__cache[n] && __cache[n].ver === mv[n].ver));
  if (need.length) {
    const res = await db.batch(need.map(n => db.prepare('SELECT rid, pos, v FROM rows WHERE sheet = ? ORDER BY pos').bind(n)));
    need.forEach((n, i) => {
      const rows = res[i].results.map(r => ({ rid: r.rid, pos: r.pos, v: r.v, a: JSON.parse(r.v).map(__dec) }));
      __cache[n] = { ver: mv[n].ver, head: JSON.parse(mv[n].head), rows };
    });
  }
  for (const n in mv) raw[n] = __cache[n];
  return kv;
}
// a sheet that does not exist yet (no rows ever written)
function __loadMissing(names, raw) {
  names.forEach(n => { if (n in raw) return; const head = __HEAD(n); raw[n] = head ? { head, ver: -1, rows: [] } : null; });
}

function __build(raw) {
  const sheets = {};
  for (const n in raw) {
    if (!raw[n]) { sheets[n] = null; continue; }
    // row arrays are shared with the cache: the sheet emulation never edits a row in place (setValues swaps in a copy)
    // new columns added to TABLES in Code.gs → append to the stored head (ensureHeaders_ is a no-op here)
    const head = raw[n].head.slice();
    if (typeof TABLES !== 'undefined' && TABLES[n]) TABLES[n].forEach(c => { if (head.indexOf(c) < 0) head.push(c); });
    sheets[n] = new __Sheet(n, [head].concat(raw[n].rows.map(r => r.a)));
  }
  return sheets;
}


function __trim(a) { a = a.map(__enc); while (a.length && (a[a.length - 1] === '' || a[a.length - 1] == null)) a.pop(); return JSON.stringify(a); }

function __commitStatements(db, raw, sheets, S) {
  const st = [];
  for (const n in sheets) {
    const sh = sheets[n];
    if (!sh || !sh.dirty) continue;
    const r0 = raw[n], snap = {};
    let maxPos = 0;
    r0.rows.forEach(r => { snap[r.rid] = r; if (r.pos > maxPos) maxPos = r.pos; });
    const head = (sh.rows[0] || []).map(String);
    const seen = new Set(), ups = [];
    sh.rows.slice(1).forEach(row => {
      const rid = __rowKey(row);
      if (!rid || seen.has(rid)) return;
      seen.add(rid);
      if (snap[rid] && snap[rid].a === row) return;   // untouched row (same array as loaded)
      const v = __trim(row), old = snap[rid];
      if (old && old.v === v) return;
      ups.push([rid, old ? old.pos : ++maxPos, v]);
    });
    const dels = r0.rows.filter(r => !seen.has(r.rid)).map(r => r.rid);
    const headChanged = JSON.stringify(head) !== JSON.stringify(r0.head) || r0.ver < 0;
    if (!ups.length && !dels.length && !headChanged) continue;
    // optimistic lock: fail the whole batch if someone else changed this sheet since we loaded it
    if (r0.ver >= 0) st.push(db.prepare('INSERT INTO guard (ok) SELECT 0 WHERE NOT EXISTS (SELECT 1 FROM meta WHERE sheet = ? AND ver = ?)').bind(n, r0.ver));
    else st.push(db.prepare('INSERT INTO guard (ok) SELECT 0 WHERE EXISTS (SELECT 1 FROM meta WHERE sheet = ?)').bind(n));
    st.push(db.prepare('INSERT INTO meta (sheet, head, ver) VALUES (?, ?, 1) ON CONFLICT(sheet) DO UPDATE SET head = excluded.head, ver = meta.ver + 1').bind(n, JSON.stringify(head)));
    for (let i = 0; i < ups.length; i += 25) {
      const part = ups.slice(i, i + 25);
      st.push(db.prepare('INSERT INTO rows (sheet, rid, pos, v) VALUES ' + part.map(() => '(?, ?, ?, ?)').join(', ') + ' ON CONFLICT(sheet, rid) DO UPDATE SET v = excluded.v')
        .bind(...part.flatMap(u => [n, u[0], u[1], u[2]])));
    }
    for (let i = 0; i < dels.length; i += 90) {
      const part = dels.slice(i, i + 90);
      st.push(db.prepare('DELETE FROM rows WHERE sheet = ? AND rid IN (' + part.map(() => '?').join(', ') + ')').bind(n, ...part));
    }
  }
  S.kvDirty.forEach(k => {
    const e = S.kv[k];
    if (!e) st.push(db.prepare('DELETE FROM kv WHERE k = ?').bind(k));
    else st.push(db.prepare('INSERT INTO kv (k, v, exp) VALUES (?, ?, ?) ON CONFLICT(k) DO UPDATE SET v = excluded.v, exp = excluded.exp').bind(k, e.v, e.exp || 0));
  });
  return st;
}


async function __runAction(env, p) {
  const db = env.DB;
  for (let attempt = 0; attempt < 4; attempt++) {
    const raw = {};
    const kv = await __loadAll(db, raw);
    if (kv['sys:movedTo'] && kv['sys:movedTo'].v) return { out: { error: 'ระบบย้ายกลับไปที่เดิมแล้ว · ปิดแล้วเปิดแอปใหม่', movedTo: kv['sys:movedTo'].v }, effects: [] };
    let upload = null;
    for (let pass = 0; pass < 25; pass++) {
      __S = { sheets: __build(raw), need: new Set(), kv: Object.assign({}, kv), kvDirty: new Set(), effects: [], upload, wantUpload: null };
      const out = run_(JSON.parse(JSON.stringify(p)));
      if (__S.need.size) { __loadMissing([...__S.need], raw); continue; }
      if (__S.wantUpload) { upload = await __bridge(env, { op: 'upload', ...__S.wantUpload }); if (!upload || !upload.id) return { out: { error: 'อัปโหลดไฟล์ไม่สำเร็จ ลองใหม่อีกครั้ง' }, effects: [] }; continue; }
      const S = __S, st = __commitStatements(db, raw, S.sheets, S);
      if (st.length) {
        try { await db.batch(st); }
        catch (e) { if (/CHECK constraint/i.test(String(e && e.message))) break; throw e; }   // someone else wrote first: reload, run again
      }
      return { out, effects: S.effects };
    }
  }
  return { out: { error: 'ระบบไม่ว่าง ลองใหม่อีกครั้ง' }, effects: [] };
}

// ===== Google bridge (Drive uploads, email, calendar) =====
async function __bridge(env, body) {
  const k = await env.DB.prepare("SELECT v FROM kv WHERE k = 'sys:bridgeKey'").first();
  const url = env.BRIDGE_URL;
  if (!url || !k) return { error: 'bridge not set' };
  try {
    const r = await fetch(url, { method: 'POST', body: JSON.stringify({ bridge: 1, key: k.v, ...body }), redirect: 'follow' });
    try { return await r.json(); } catch (e) { return { error: 'bridge ' + r.status }; }
  } catch (e) { return { error: 'bridge offline' }; }   // Google unreachable: report, never crash the request
}

// ===== system actions: first import and bridge key =====
async function __sys(env, p) {
  const db = env.DB;
  const set = await db.prepare("SELECT v FROM rows WHERE sheet = 'Settings' AND rid = 'adminPin'").first();
  const admin = set ? JSON.parse(set.v)[1] : null;
  const empty = !(await db.prepare('SELECT 1 FROM rows LIMIT 1').first());
  if (!empty && String(p.admin || '') !== String(admin)) return { error: 'pin' };
  if (empty && !env.DEV_OPEN) {
    // first import: the admin PIN must be the one the current Google system accepts
    const a = String(p.admin || '');
    if (!/^\d{4,8}$/.test(a) || !env.GOOGLE_URL) return { error: 'pin' };
    const g = await fetch(env.GOOGLE_URL + '?' + new URLSearchParams({ action: 'load', pin: a, admin: a }), { redirect: 'follow' }).then(r => r.json()).catch(() => ({}));
    if (g.role !== 'admin') return { error: 'pin' };
  }
  if (p.action === 'sysStatus') {
    const r = await db.prepare('SELECT sheet, COUNT(*) n FROM rows GROUP BY sheet').all();
    return { ok: true, empty, counts: Object.fromEntries(r.results.map(x => [x.sheet, x.n])) };
  }
  if (p.action === 'sysImport') {
    // p.sheets = { name: [[head...], [row...], ...] } exactly as getValues() gives them, dates as {$d: ms}
    if (!empty && !p.replace) return { error: 'มีข้อมูลอยู่แล้ว' };
    const st = [db.prepare('DELETE FROM rows'), db.prepare('DELETE FROM meta')];
    for (const n in p.sheets) {
      let v = p.sheets[n]; if (!v || !v.length) continue;
      if (n === 'Settings') v = v.filter(r => r[0] !== 'movedTo');   // the old system's "moved" flag must not lock the new one
      st.push(db.prepare('INSERT INTO meta (sheet, head, ver) VALUES (?, ?, ?)').bind(n, JSON.stringify(v[0].map(String)), Date.now() % 1e9));   // fresh version: no isolate keeps a stale cached copy
      const seen = new Set(), ups = [];
      v.slice(1).forEach((row, i) => { const rid = __rowKey(row); if (!rid || seen.has(rid)) return; seen.add(rid); ups.push([rid, i + 1, __trim(row.map(__dec))]); });
      for (let i = 0; i < ups.length; i += 25) {
        const part = ups.slice(i, i + 25);
        st.push(db.prepare('INSERT INTO rows (sheet, rid, pos, v) VALUES ' + part.map(() => '(?, ?, ?, ?)').join(', ')).bind(...part.flatMap(u => [n, u[0], u[1], u[2]])));
      }
    }
    for (let i = 0; i < st.length; i += 400) await db.batch(st.slice(i, i + 400));
    await db.prepare("DELETE FROM kv WHERE k = 'sys:movedTo'").run();
    for (const k in __cache) delete __cache[k];
    return { ok: true };
  }
  if (p.action === 'sysExport') {   // ข้อมูลทั้งหมด (ไว้เขียนกลับลง Google ตอนถอยกลับ)
    const raw = {}; await __loadAll(db, raw);
    const out = {};
    for (const n in raw) if (raw[n]) out[n] = [raw[n].head].concat(raw[n].rows.map(r => r.a.map(__enc)));
    return { ok: true, sheets: out };
  }
  if (p.action === 'sysMoveBack') {   // หลังเขียนกลับลง Google แล้ว: ทุกเครื่องย้ายกลับไปใช้ Google
    await db.prepare("INSERT INTO kv (k, v, exp) VALUES ('sys:movedTo', ?, 0) ON CONFLICT(k) DO UPDATE SET v = excluded.v").bind(String(env.GOOGLE_URL || '')).run();
    return { ok: true };
  }
  if (p.action === 'sysBridgeKey') {
    const k = crypto.randomUUID().replace(/-/g, '') + crypto.randomUUID().replace(/-/g, '');
    await db.prepare("INSERT INTO kv (k, v, exp) VALUES ('sys:bridgeKey', ?, 0) ON CONFLICT(k) DO UPDATE SET v = excluded.v").bind(k).run();
    return { ok: true, key: k };
  }
  return { error: 'unknown action' };
}

const __CORS = { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Methods': 'GET, POST, OPTIONS', 'Access-Control-Allow-Headers': 'Content-Type' };
const __json = o => new Response(JSON.stringify(o), { headers: { 'Content-Type': 'application/json; charset=utf-8', ...__CORS } });

export default {
  async fetch(req, env, ctx) {
    const url = new URL(req.url);
    if (env.ASSETS && !url.pathname.startsWith('/api')) return env.ASSETS.fetch(req);   // website files
    if (req.method === 'OPTIONS') return new Response(null, { headers: __CORS });
    let p = {};
    try {
      if (req.method === 'POST') p = JSON.parse(await req.text() || '{}');
      else p = Object.fromEntries(new URL(req.url).searchParams);
    } catch (e) { return __json({ error: 'bad request' }); }
    if (!p.action) return __json({ ok: true, service: 'oldlab-api' });
    // tables are created only when missing (no extra round trip on every cold start)
    const once = async fn => { try { return await fn(); } catch (e) { if (!/no such table/i.test(String(e && e.message))) throw e; await __schema(env.DB); return fn(); } };
    if (/^sys/.test(p.action)) return __json(await once(() => __sys(env, p)));
    if (p.bridge) return __json({ error: 'unknown action' });
    const r = await once(() => __runAction(env, p));
    if (r.effects && r.effects.length) ctx.waitUntil(__bridge(env, { op: 'effects', effects: r.effects }).catch(() => {}));
    return __json(r.out);
  }
};
