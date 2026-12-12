/**
 * Lab Café — ตัวเชื่อม Google Sheets
 * วิธีใช้: วางโค้ดนี้ใน Code.gs และวางไฟล์แอปในไฟล์ HTML ชื่อ index
 * กด Run ที่ฟังก์ชัน setup หนึ่งครั้ง
 * จากนั้น Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone)
 * เปิดลิงก์ Web app ที่ได้ = เปิดแอป
 */

const TABLES = {
  Menu:   ['id', 'name', 'price', 'cat', 'desc', 'img', 'active', 'sort', 'nameEn', 'descEn', 'brand', 'opts'],
  Rounds: ['id', 'name', 'start', 'end', 'open', 'guests', 'createdAt', 'kind'],
  Brands: ['id', 'name', 'gp', 'note', 'sort'],
  Orders: ['id', 'roundId', 'guestId', 'guestName', 'itemId', 'itemName', 'cat', 'price', 'qty', 'total', 'note', 'paid', 'method', 'paidAt', 'createdAt', 'prep', 'doneAt', 'brand', 'opt'],
  // ระบบออนไลน์ (admin เพจ): 1 แถว = ออเดอร์ / รอบ / เลขเอกสาร เก็บเป็น JSON
  Online: ['id', 'kind', 'data', 'updatedAt'],
  // เวลางาน staff: PIN รายคน + บันทึกเข้า–ออกงาน
  Staff: ['id', 'name', 'pin', 'active', 'sort'],
  Attendance: ['id', 'staffId', 'name', 'day', 'inAt', 'inLat', 'inLng', 'inDist', 'outAt', 'outLat', 'outLng', 'outDist', 'flag', 'tok', 'note'],
  // ลงทะเบียนผู้ร่วม workshop (จากหน้า oldlab.co/reg) 1 แถว = 1 คน · ใช้ทำประกัน · ห้ามขึ้น GitHub
  Reg: ['id', 'tok', 'orderNo', 'workshop', 'start', 'k', 'name', 'nick', 'phone', 'email', 'food', 'ins', 'dob', 'idno', 'consent', 'savedAt', 'firstAt', 'orderId', 'arrivedAt']
};
const DATE_COLS = ['createdAt', 'paidAt', 'doneAt', 'inAt', 'outAt'];

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(TABLES).forEach(function (name) {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, TABLES[name].length).setValues([TABLES[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
  });
  ss.getSheetByName('Rounds').getRange('C:D').setNumberFormat('@');
  ss.getSheetByName('Rounds').getRange('F:F').setNumberFormat('@');
  ss.getSheetByName('Orders').getRange('B:C').setNumberFormat('@');
  ss.getSheetByName('Orders').getRange('E:E').setNumberFormat('@');

  let st = ss.getSheetByName('Settings');
  if (!st) {
    st = ss.insertSheet('Settings');
    st.getRange('B:B').setNumberFormat('@');
    st.getRange(1, 1, 4, 2).setValues([['key', 'value'], ['pin', '1234'], ['shopName', 'Lab Café'], ['adminPin', '0000']]);
    st.getRange(1, 1, 1, 2).setFontWeight('bold');
  }

  const menu = ss.getSheetByName('Menu');
  if (menu.getLastRow() < 2) {
    const sample = [
      ['อเมริกาโน่', 60, 'cafe', 'Americano'], ['ลาเต้', 70, 'cafe', 'Latte'], ['คาปูชิโน่', 70, 'cafe', 'Cappuccino'], ['มอคค่า', 75, 'cafe', 'Mocha'],
      ['ชาไทย', 60, 'cafe', 'Thai Tea'], ['มัทฉะลาเต้', 75, 'cafe', 'Matcha Latte'], ['โกโก้', 60, 'cafe', 'Cocoa'], ['น้ำผลไม้ปั่น', 65, 'cafe', 'Fruit Smoothie'],
      ['น้ำดื่ม', 15, 'store', 'Drinking Water'], ['ขนมขบเคี้ยว', 30, 'store', 'Snacks'], ['บะหมี่กึ่งสำเร็จรูป', 25, 'store', 'Instant Noodles'],
      ['แปรงสีฟัน', 20, 'store', 'Toothbrush'], ['ยาสีฟันหลอดเล็ก', 25, 'store', 'Travel Toothpaste'], ['ยากันยุง', 45, 'store', 'Mosquito Repellent']
    ];
    menu.getRange(2, 1, sample.length, 10).setValues(sample.map(function (r, i) {
      return ['m' + (i + 1), r[0], r[1], r[2], '', '', true, i + 1, r[3], ''];
    }));
  }
  folder_();
  Logger.log('ตั้งค่าเสร็จแล้ว PIN staff = 1234, PIN ผู้ดูแล = 0000 เปลี่ยนได้ในแอป (ตั้งค่า > PIN)');
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!p.action) {
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('Lab Café')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return out_(run_(p));
}
// เรียกจากหน้าแอปโดยตรง (google.script.run)
function api(p) { return run_(p || {}); }
function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (x) { return out_({ error: 'bad request' }); }
  return out_(run_(p));
}

// เพิ่มหัวคอลัมน์ใหม่ต่อท้ายให้ชีตเดิม (ไม่แตะข้อมูลที่มีอยู่)
function ensureHeaders_() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(TABLES).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) { sh = ss.insertSheet(name); sh.setFrozenRows(1); sh.getRange('A:A').setNumberFormat('@'); }
    const want = TABLES[name];
    const have = sh.getRange(1, 1, 1, want.length).getValues()[0];
    for (let i = 0; i < want.length; i++) {
      if (have[i] === '' || have[i] === null) sh.getRange(1, i + 1).setValue(want[i]).setFontWeight('bold');
    }
  });
}

function run_(p) {
  try {
    ensureHeaders_();
    const s = settings_();
    if (p.action === 'regGet' || p.action === 'regSave') return reg_(p);
    if (p.action === 'chkGet' || p.action === 'chkSet') return chk_(p, s);
    if (String(p.action || '').indexOf('ol') === 0) return online_(p, s);
    const pin = String(p.pin || ''), adm = String(p.admin || '');
    const hasAdmin = !!s.adminPin;
    let role = null;
    if (hasAdmin && (pin === s.adminPin || adm === s.adminPin)) role = 'admin';
    else if (pin && pin === String(s.pin || '')) role = hasAdmin ? 'staff' : 'admin';
    if (!role) return { error: 'pin' };
    const A = role === 'admin', NO = { error: 'forbidden' };
    if (p.action === 'staffList' || p.action === 'staffIn') return staffGate_(p, s);
    // เมื่อมีรายชื่อ staff แล้ว staff ต้อง "เข้างาน" ด้วย PIN ของตัวเองก่อนใช้แอป
    const crew = staffOn_(), attOn = crew.length > 0, ac = attCfg_(s);
    let me = null;
    if (!A && attOn) {
      me = meOf_(String(p.stok || ''), ac);
      if (!me) return { error: 'clock' };
    }
    switch (p.action) {
      case 'staffOut':
        if (!me) return { error: 'clock' };
        return locked_(function () {
          const g = geo_(p, ac), f = { outAt: Date.now(), outLat: g.lat, outLng: g.lng, outDist: g.dist, tok: '' };
          patch_('Attendance', [me.id], f);
          return { ok: true, row: pub_(Object.assign({}, me, f)), radius: ac.radius };
        });
      case 'attList': {
        if (!A) return NO;
        locked_(function () { closeStale_(ac); });
        const from = String(p.from || ''), to = String(p.to || '');
        return {
          rows: read_('Attendance').map(pub_).filter(function (r) { return r.day >= from && r.day <= to; }),
          staff: read_('Staff').map(function (x) { return { id: x.id, name: x.name, active: yes_(x.active), sort: x.sort }; }),
          cfg: ac, today: bizDay_(Date.now(), ac)
        };
      }
      case 'attEdit': {
        if (!A) return NO;
        const f = { flag: 'edited', note: String(p.note || '').slice(0, 120) };
        if (p.inAt) f.inAt = Number(p.inAt);
        f.outAt = p.outAt ? Number(p.outAt) : '';
        if (f.outAt) f.tok = '';
        return locked_(function () { patch_('Attendance', [p.id], f); return { ok: true }; });
      }
      case 'attDel':
        if (!A) return NO;
        return locked_(function () { remove_('Attendance', p.id); return { ok: true }; });
      case 'staffSave': {
        if (!A) return NO;
        const x = p.staff || {}, name = String(x.name || '').trim().slice(0, 40), pin = String(x.pin || '').trim();
        if (!name) return { error: 'ใส่ชื่อ staff' };
        if (pin && !/^\d{4,6}$/.test(pin)) return { error: 'PIN ต้องเป็นตัวเลข 4–6 หลัก' };
        return locked_(function () {
          const sh = sheet_('Staff');
          sh.getRange('C:C').setNumberFormat('@');
          const old = x.id ? read_('Staff').filter(function (y) { return y.id === x.id; })[0] : null;
          if (!old && !pin) return { error: 'ตั้ง PIN ให้ staff ใหม่ด้วย' };
          const row = { id: old ? old.id : 'st' + Date.now(), name: name, pin: pin || String(old.pin), active: x.active !== false, sort: old ? old.sort : Date.now() };
          upsert_('Staff', row);
          if (!row.active) {   // ปิดใช้งาน = เด้งออกทุกเครื่อง
            const ids = read_('Attendance').filter(function (r) { return r.staffId === row.id && r.tok; }).map(function (r) { return r.id; });
            if (ids.length) patch_('Attendance', ids, { tok: '' });
          }
          return { ok: true };
        });
      }
      case 'attSet': {
        if (!A) return NO;
        return locked_(function () {
          if (p.cutoff !== undefined) setSetting_('attCutoff', Math.min(12, Math.max(0, Math.round(Number(p.cutoff) || 0))));
          if (p.radius !== undefined) setSetting_('attRadius', Math.max(50, Math.round(Number(p.radius) || 200)));
          if (p.lat !== undefined) { setSetting_('shopLat', p.lat === '' ? '' : Number(p.lat)); setSetting_('shopLng', p.lng === '' ? '' : Number(p.lng)); }
          return { ok: true };
        });
      }
      case 'load':
        ensureShopRound_();
        return {
          attOn: attOn,
          me: me ? { name: me.name, inAt: me.inAt, inDist: me.inDist, radius: ac.radius } : null,
          role: role,
          hasAdminPin: hasAdmin,
          shopName: s.shopName || 'Lab Café',
          menu: read_('Menu'),
          rounds: olRooms_(read_('Rounds').map(function (r) { r.guests = parse_(r.guests); return r; }), p.roundId),
          ver: CODE_VER_,
          brands: read_('Brands'),
          orders: p.roundId ? read_('Orders').filter(function (o) { return o.roundId === p.roundId; }) : []
        };
      case 'sumAll': {
        const from = Number(p.from) || 0, to = Number(p.to) || 0;
        if (!A && (to - from) > 26 * 3600e3) return NO;   // staff: ดูได้เฉพาะรายวัน
        const ts = function (o) { const v = o.createdAt; return v instanceof Date ? v.getTime() : Number(v) || new Date(v).getTime() || 0; };
        return {
          orders: read_('Orders').filter(function (o) { const t = ts(o); return t >= from && t < to; }),
          rounds: read_('Rounds').map(function (r) { return { id: r.id, name: r.name, kind: r.kind }; })
        };
      }
      case 'upsert':
        // staff: สร้างออเดอร์ใหม่ได้อย่างเดียว
        if (!A && (p.table !== 'Orders' || !p.row || findRow_(sheet_('Orders'), p.row.id) > 0)) return NO;
        return locked_(function () { upsert_(p.table, p.row); return { ok: true }; });
      case 'patch':
        // staff: แก้ออเดอร์ได้ (ลูกค้า จำนวน สถานะการจ่าย หมายเหตุ) แต่แก้ราคาหรือสินค้าไม่ได้
        if (!A) {
          const f = p.fields || {};
          const okKeys = Object.keys(f).every(function (k) { return ['paid', 'method', 'paidAt', 'guestId', 'guestName', 'qty', 'total', 'prep', 'doneAt', 'note'].indexOf(k) >= 0; });
          if (p.table !== 'Orders' || !okKeys) return NO;
        }
        return locked_(function () { patch_(p.table, p.ids, p.fields); return { ok: true }; });
      case 'remove':
        // staff: ลบออเดอร์ได้ แต่ลบเมนูและรอบไม่ได้
        if (!A && p.table !== 'Orders') return NO;
        return locked_(function () { remove_(p.table, p.id); return { ok: true }; });
      case 'addGuest': {
        // staff เพิ่มชื่อลูกค้าใหม่ในรอบได้ (เช่นลูกค้า walk-in หรือสั่งออนไลน์)
        const g = p.guest || {};
        const name = String(g.name || '').trim().slice(0, 60), contact = String(g.contact || '').trim().slice(0, 80), gid = String(g.id || '');
        if (!name || !gid || !p.roundId) return { error: 'bad guest' };
        return locked_(function () {
          const sh = sheet_('Rounds'), row = findRow_(sh, p.roundId);
          if (row < 0) return { error: 'round not found' };
          const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], col = head.indexOf('guests') + 1;
          const list = parse_(sh.getRange(row, col).getValue());
          if (!list.some(function (x) { return x.id === gid; })) { const ng = { id: gid, name: name, at: Number(g.at) || Date.now() }; if (contact) ng.contact = contact; list.push(ng); }
          sh.getRange(row, col).setNumberFormat('@').setValue(JSON.stringify(list));
          return { ok: true };
        });
      }
      case 'editGuest': {
        // staff แก้ชื่อ / ช่องทางติดต่อของลูกค้าได้ (ชื่อในออเดอร์เดิมจะเปลี่ยนตาม)
        const g = p.guest || {};
        const name = String(g.name || '').trim().slice(0, 60), contact = String(g.contact || '').trim().slice(0, 80), gid = String(g.id || '');
        if (!name || !gid || !p.roundId) return { error: 'bad guest' };
        return locked_(function () {
          const sh = sheet_('Rounds'), row = findRow_(sh, p.roundId);
          if (row < 0) return { error: 'round not found' };
          const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], col = head.indexOf('guests') + 1;
          const list = parse_(sh.getRange(row, col).getValue());
          const x = list.find(function (y) { return y.id === gid; });
          if (!x) return { error: 'guest not found' };
          x.name = name;
          if (contact) x.contact = contact; else delete x.contact;
          sh.getRange(row, col).setNumberFormat('@').setValue(JSON.stringify(list));
          const ids = read_('Orders').filter(function (o) { return o.roundId === p.roundId && String(o.guestId) === gid; }).map(function (o) { return o.id; });
          if (ids.length) patch_('Orders', ids, { guestName: name });
          return { ok: true };
        });
      }
      case 'photo':
        if (!A) return NO;
        return photo_(p.data, p.mime);
      case 'setShop':
        if (!A) return NO;
        return locked_(function () { setSetting_('shopName', String(p.name || '').slice(0, 40)); return { ok: true }; });
      case 'setPins':
        if (!A) return NO;
        const np = String(p.newPin || ''), na = String(p.newAdmin || '');
        if (!/^\d{4,8}$/.test(np) || !/^\d{4,8}$/.test(na) || np === na) return { error: 'PIN ต้องเป็นตัวเลข 4–8 หลัก และห้ามซ้ำกัน' };
        return locked_(function () { setSetting_('pin', np); setSetting_('adminPin', na); return { ok: true }; });
      default: return { error: 'unknown action' };
    }
  } catch (err) {
    return { error: String(err && err.message || err) };
  }
}

// ---------- เวลางาน staff ----------
function yes_(v) { return v === true || v === 1 || /^(true|1|yes)$/i.test(String(v)); }
function staffOn_() { return read_('Staff').filter(function (x) { return x.name && yes_(x.active); }); }
function attCfg_(s) {
  const c = s.attCutoff === undefined || s.attCutoff === '' ? 5 : Number(s.attCutoff);
  return { cutoff: Math.min(12, Math.max(0, c || 0)), radius: Number(s.attRadius) || 200,
    lat: s.shopLat ? Number(s.shopLat) : null, lng: s.shopLng ? Number(s.shopLng) : null };
}
// วันทำงาน: ก่อนเวลาตัดรอบ (เช่น ตี 5) นับเป็นวันก่อนหน้า
function bizDay_(t, c) { return Utilities.formatDate(new Date(t - c.cutoff * 3600e3), 'Asia/Bangkok', 'yyyy-MM-dd'); }
function dayStr_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Bangkok', 'yyyy-MM-dd') : typeof v === 'number' ? Utilities.formatDate(new Date(v), 'Asia/Bangkok', 'yyyy-MM-dd') : String(v || ''); }
function pub_(r) { const o = Object.assign({}, r); delete o.tok; o.day = dayStr_(o.day); return o; }
function geo_(p, c) {
  const lat = Number(p.lat), lng = Number(p.lng);
  if (!p.lat || !p.lng || isNaN(lat) || isNaN(lng)) return { lat: '', lng: '', dist: '' };
  if (c.lat == null || c.lng == null) return { lat: lat, lng: lng, dist: '' };
  const R = 6371000, r = Math.PI / 180, dLa = (lat - c.lat) * r, dLo = (lng - c.lng) * r;
  const a = Math.sin(dLa / 2) * Math.sin(dLa / 2) + Math.cos(c.lat * r) * Math.cos(lat * r) * Math.sin(dLo / 2) * Math.sin(dLo / 2);
  return { lat: lat, lng: lng, dist: Math.round(2 * R * Math.asin(Math.sqrt(a))) };
}
function meOf_(tok, c) {
  if (!tok) return null;
  const day = bizDay_(Date.now(), c);
  return read_('Attendance').filter(function (r) { return r.tok === tok && !r.outAt && dayStr_(r.day) === day; })[0] || null;
}
// ลืมออกงาน: ข้ามเวลาตัดรอบแล้ว = ปิดให้และติดป้าย
function closeStale_(c) {
  const day = bizDay_(Date.now(), c);
  const ids = read_('Attendance').filter(function (r) { return !r.outAt && dayStr_(r.day) !== day && r.flag !== 'forgot'; }).map(function (r) { return r.id; });
  if (ids.length) patch_('Attendance', ids, { flag: 'forgot', tok: '' });
}
function staffGate_(p, s) {
  const crew = staffOn_().sort(function (a, b) { return (Number(a.sort) || 0) - (Number(b.sort) || 0); });
  if (p.action === 'staffList') return { staff: crew.map(function (x) { return { id: x.id, name: x.name }; }) };
  const x = crew.filter(function (y) { return y.id === p.sid; })[0];
  if (!x) return { error: 'ไม่พบชื่อ staff นี้' };
  if (String(x.pin) !== String(p.spin || '')) return { error: 'PIN ไม่ถูกต้อง' };
  const c = attCfg_(s);
  return locked_(function () {
    closeStale_(c);
    const sh = sheet_('Attendance');
    sh.getRange('D:D').setNumberFormat('@');
    const day = bizDay_(Date.now(), c);
    const open = read_('Attendance').filter(function (r) { return r.staffId === x.id && !r.outAt && dayStr_(r.day) === day && r.tok; })[0];
    if (open) return { tok: open.tok, me: { name: open.name, inAt: open.inAt, inDist: open.inDist, radius: c.radius } };
    const g = geo_(p, c), now = Date.now();
    const row = { id: 'a' + now + Math.floor(Math.random() * 1000), staffId: x.id, name: x.name, day: day, inAt: now, inLat: g.lat, inLng: g.lng, inDist: g.dist,
      outAt: '', outLat: '', outLng: '', outDist: '', flag: '', tok: Utilities.getUuid(), note: '' };
    upsert_('Attendance', row);
    return { tok: row.tok, me: { name: row.name, inAt: now, inDist: g.dist, radius: c.radius } };
  });
}

// รอบ "หน้าร้าน · ออนไลน์" มีเสมอ 1 รอบ (สร้างให้อัตโนมัติครั้งแรก)
function ensureShopRound_() {
  if (read_('Rounds').some(function (r) { return r.kind === 'shop'; })) return;
  locked_(function () {
    if (read_('Rounds').some(function (r) { return r.kind === 'shop'; })) return;
    upsert_('Rounds', { id: 'shop', name: 'หน้าร้าน · Walk-in / Online', start: '', end: '', open: true, guests: [{ id: 'walkin', name: 'Walk-in' }], createdAt: Date.now(), kind: 'shop' });
  });
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function sheet_(name) {
  if (!TABLES[name]) throw new Error('bad table');
  return SpreadsheetApp.getActive().getSheetByName(name);
}
function parse_(v) { try { return JSON.parse(v || '[]'); } catch (e) { return []; } }

function settings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Settings');
  const o = {};
  if (sh) sh.getDataRange().getValues().slice(1).forEach(function (r) { o[r[0]] = String(r[1]); });
  return o;
}

function setSetting_(key, value) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Settings');
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === key) { sh.getRange(i + 1, 2).setNumberFormat('@').setValue(String(value)); return; }
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 2).setNumberFormat('@');
  sh.getRange(r, 1, 1, 2).setValues([[key, String(value)]]);
}

function read_(name) {
  const sh = sheet_(name);
  const v = sh.getDataRange().getValues();
  const head = v[0];
  return v.slice(1).filter(function (r) { return r[0] !== ''; }).map(function (r) {
    const o = {};
    head.forEach(function (h, i) { o[h] = r[i] instanceof Date ? r[i].getTime() : r[i]; });
    return o;
  });
}

function toCell_(col, v) {
  if (v === undefined || v === null) return '';
  if (DATE_COLS.indexOf(col) >= 0 && typeof v === 'number') return new Date(v);
  if (Array.isArray(v) || typeof v === 'object') return JSON.stringify(v);
  return v;
}

function findRow_(sh, id) {
  const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 1;
  return -1;
}

function upsert_(name, row) {
  const sh = sheet_(name), cols = TABLES[name];
  if (!row || !row.id) throw new Error('missing id');
  const vals = [cols.map(function (c) { return toCell_(c, row[c]); })];
  const r = findRow_(sh, row.id);
  if (r > 0) sh.getRange(r, 1, 1, cols.length).setValues(vals);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, cols.length).setValues(vals);
}

function patch_(name, ids, fields) {
  const sh = sheet_(name), cols = TABLES[name];
  const v = sh.getDataRange().getValues();
  const want = {};
  (ids || []).forEach(function (id) { want[String(id)] = true; });
  for (let i = 1; i < v.length; i++) {
    if (!want[String(v[i][0])]) continue;
    const row = v[i].slice(0, cols.length);
    Object.keys(fields || {}).forEach(function (k) {
      const c = cols.indexOf(k);
      if (c > 0) row[c] = toCell_(k, fields[k]);
    });
    // ยอดรวมของออเดอร์คิดจากราคาที่บันทึกไว้ x จำนวน เสมอ
    if (name === 'Orders') {
      const pi = cols.indexOf('price'), qi = cols.indexOf('qty'), ti = cols.indexOf('total');
      const q = Math.max(1, Math.round(Number(row[qi]) || 1));
      row[qi] = q;
      if (Number(row[pi]) > 0) row[ti] = Number(row[pi]) * q;
    }
    sh.getRange(i + 1, 1, 1, cols.length).setValues([row]);
  }
}

function remove_(name, id) {
  const sh = sheet_(name);
  const r = findRow_(sh, id);
  if (r < 0) return;
  if (name === 'Menu') {
    const img = sh.getRange(r, TABLES.Menu.indexOf('img') + 1).getValue();
    if (img) { try { DriveApp.getFileById(String(img)).setTrashed(true); } catch (e) {} }
  }
  sh.deleteRow(r);
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('folderId');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('Lab Cafe Photos');
  props.setProperty('folderId', f.getId());
  return f;
}

function photo_(b64, mime) {
  if (!b64) throw new Error('no photo');
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), mime || 'image/jpeg', 'item-' + Date.now() + '.jpg');
  const file = folder_().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { id: file.getId() };
}


/* =====================================================================
 * ระบบออนไลน์ (จอง workshop / สั่งสินค้าออนไลน์) — ใช้ PIN admin เพจ
 * ===================================================================== */
function online_(p, s) {
  const key = String(p.page || '');
  const okPage = !!s.pagePin && key === s.pagePin;
  const okAdmin = !!s.adminPin && key === s.adminPin;
  if (!okPage && !okAdmin) return { error: 'pin' };
  switch (p.action) {
    case 'olLoad':
      return { ok: true, admin: okAdmin, hasPagePin: !!s.pagePin, rows: readOnline_(), now: Date.now(),
        menu: read_('Menu').filter(function (m) { return m.cat === 'store' && String(m.active) !== 'false' && m.active !== false; })
          .sort(function (a, b) { return (Number(a.sort) || 0) - (Number(b.sort) || 0); })
          .map(function (m) { return { id: m.id, name: m.name, price: m.price, img: m.img, brand: m.brand }; }) };
    case 'olPut': {
      const rows = Array.isArray(p.rows) ? p.rows : [];
      const touched = {};
      const res = locked_(function () {
        const cur = {};
        readOnline_().forEach(function (r) { cur[r.id] = r; });
        const now = Date.now();
        rows.forEach(function (r) {
          if (!r || !r.id || !r.kind) return;
          let data = r.data;
          // ข้อมูลลงทะเบียน (rg) เซิร์ฟเวอร์เป็นคนเขียน แอปส่งของเก่ามาทับไม่ได้
          if (r.kind === 'order' && data && cur[r.id] && cur[r.id].data) {
            const c = cur[r.id].data;
            if (c.rg) data.rg = c.rg;
            if (c.regTok && !data.regTok) data.regTok = c.regTok;
          }
          if (r.kind === 'seq' && cur[r.id]) {           // เลขเอกสาร: เอาค่าที่มากกว่าเสมอ กันเลขซ้ำ
            const old = cur[r.id].data || {};
            Object.keys(old).forEach(function (k) { data[k] = Math.max(Number(data[k]) || 0, Number(old[k]) || 0); });
          }
          upsert_('Online', { id: r.id, kind: r.kind, data: JSON.stringify(data), updatedAt: now });
          if (r.kind === 'order') ((data && data.items) || []).forEach(function (i) { if (i.round) touched[i.round] = 1; });
          if (r.kind === 'order' && cur[r.id]) ((cur[r.id].data && cur[r.id].data.items) || []).forEach(function (i) { if (i.round) touched[i.round] = 1; });
          if (r.kind === 'round') touched[r.id] = 1;
        });
        return { ok: true, now: now, seq: (readOnline_().filter(function (r) { return r.id === 'seq'; })[0] || {}).data || {} };
      });
      try { syncRounds_(Object.keys(touched)); } catch (e) { res.syncError = String(e.message || e); }
      return res;
    }
    case 'olDel':
      return locked_(function () { remove_('Online', String(p.id || '')); return { ok: true }; });
    case 'olSetPin': {
      if (!okAdmin) return { error: 'forbidden' };
      const np = String(p.newPin || '');
      if (!/^\d{4,8}$/.test(np) || np === s.pin || np === s.adminPin) return { error: 'PIN ต้องเป็นตัวเลข 4–8 หลัก และห้ามซ้ำกับ PIN staff / ผู้ดูแล' };
      return locked_(function () { setSetting_('pagePin', np); return { ok: true }; });
    }
    case 'olSync':
      syncRounds_(readOnline_().filter(function (r) { return r.kind === 'round'; }).map(function (r) { return r.id; }));
      return { ok: true };
    default: return { error: 'unknown action' };
  }
}

function readOnline_() {
  return read_('Online').map(function (r) {
    let d = null; try { d = JSON.parse(r.data); } catch (e) {}
    return { id: String(r.id), kind: r.kind, data: d, updatedAt: r.updatedAt };
  });
}

const LIVE_ = { unsent: 1, sent: 1, paid: 1 };

// อัปเดตรอบที่เกี่ยวข้อง: (1) แขกที่จ่ายแล้วไปโผล่ในรอบของแอปหน้าร้าน (2) ปฏิทิน Oldlab Workshop
function syncRounds_(ids) {
  if (!ids.length) return;
  const all = readOnline_();
  const rounds = {}, orders = all.filter(function (r) { return r.kind === 'order' && r.data; }).map(function (r) { return r.data; });
  all.forEach(function (r) { if (r.kind === 'round' && r.data) rounds[r.id] = r.data; });
  const today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  let cal = null;
  try { cal = calendar_(); } catch (e) {}
  const props = PropertiesService.getScriptProperties();
  ids.forEach(function (rid) {
    const r = rounds[rid];
    if (!r) return;
    const paid = [], hold = [];
    orders.forEach(function (o) {
      if (!LIVE_[o.status]) return;
      (o.items || []).forEach(function (i) {
        if (i.round !== rid) return;
        const x = { o: o, q: Number(i.qty) || 0, f: Number(i.follow) || 0, lodge: i.lodge, opt: i.opt };
        (o.status === 'paid' ? paid : hold).push(x);
      });
    });
    // (1) รอบในแอปหน้าร้าน
    if (paid.length && !r.closed) locked_(function () {
      const sid = 'ol_' + rid, sh = sheet_('Rounds'), row = findRow_(sh, sid);
      let guests = [], open = false, created = Date.now();
      if (row > 0) {
        const ex = read_('Rounds').filter(function (x) { return x.id === sid; })[0] || {};
        guests = parse_(ex.guests).filter(function (g) { return String(g.id).indexOf('ol_') !== 0; });
        open = ex.open === true || ex.open === 'TRUE' || ex.open === 'true';
        created = ex.createdAt || created;
      }
      paid.forEach(function (x) {
        const n = x.q + x.f, ppl = (x.o.rg && x.o.rg.ppl) || [];
        // ห้องพักกำกับชื่อ (ให้ staff หน้าร้านจำได้) · ชื่อจากที่ลงทะเบียน (ชื่อเล่น) ถ้ามี
        const room = x.opt === 'own' ? 'พักนอก' : (x.lodge || []).map(function (u) { return u === 'TH' ? 'บ้านต้นไม้' : u; }).join('·');
        for (let k = 0; k < n; k++) {
          const pp = ppl.filter(function (y) { return Number(y.k) === k; })[0];
          guests.push({ id: 'ol_' + x.o.id + '_' + k, name: pp ? pp.nick : (x.o.name || 'ลูกค้า') + (n > 1 ? ' ' + (k + 1) : ''), room: room, full: pp ? pp.name : '' });
        }
      });
      const soon = addDays_(r.start, -2) <= today && today <= r.end;
      upsert_('Rounds', { id: sid, name: (r.title || 'Workshop') + ' · ' + shortRange_(r.start, r.end), start: r.start, end: r.end, open: open || soon, guests: guests, createdAt: created, kind: 'workshop' });
    });
    // (2) ปฏิทิน
    if (!cal) return;
    const evKey = 'ev_' + rid, evId = props.getProperty(evKey);
    let ev = null;
    if (evId) { try { ev = cal.getEventById(evId); } catch (e) {} }
    if (r.closed) { if (ev) ev.deleteEvent(); props.deleteProperty(evKey); return; }
    const n = paid.concat(hold).reduce(function (a, x) { return a + x.q + x.f; }, 0);
    const title = (r.title || 'Workshop') + ' · ' + n + ' คน';
    const lines = paid.map(function (x) { return '✓ ' + x.o.name + ' · ' + x.q + ' คน' + (x.f ? ' + ผู้ติดตาม ' + x.f : '') + (x.o.phone ? ' · ' + x.o.phone : '') + (x.opt === 'own' ? ' · พักเอง' : (x.lodge && x.lodge.length ? ' · ' + x.lodge.join(', ') : '')); })
      .concat(hold.map(function (x) { return '… ' + x.o.name + ' · ' + x.q + ' คน (รอจ่าย)'; }));
    const desc = (lines.join('\n') || 'ยังไม่มีคนจอง') + '\n\nอัปเดตอัตโนมัติจาก LAB STORE ออนไลน์';
    const a = toDate_(r.start), b = toDate_(addDays_(r.end, 1));
    if (ev) { ev.setTitle(title); ev.setAllDayDates(a, b); ev.setDescription(desc); }
    else { ev = cal.createAllDayEvent(title, a, b, { description: desc }); props.setProperty(evKey, ev.getId()); }
  });
}

function calendar_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('calId');
  if (id) { const c = CalendarApp.getCalendarById(id); if (c) return c; }
  const c = CalendarApp.createCalendar('Oldlab Workshop', { timeZone: 'Asia/Bangkok', color: CalendarApp.Color.BROWN });
  props.setProperty('calId', c.getId());
  return c;
}
function toDate_(ymd) { const a = ymd.split('-').map(Number); return new Date(a[0], a[1] - 1, a[2]); }
function addDays_(ymd, n) { const d = toDate_(ymd); d.setDate(d.getDate() + n); return Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy-MM-dd'); }

/**
 * กด Run ฟังก์ชันนี้ 1 ครั้งหลังวางโค้ด: สร้างชีต Online, ตั้ง PIN admin เพจ (เปลี่ยนในแอปได้)
 * และขอสิทธิ์ใช้ Google Calendar
 */
function setupOnline() {
  ensureHeaders_();
  const sh = SpreadsheetApp.getActive().getSheetByName('Online');
  sh.getRange('A:A').setNumberFormat('@');
  sh.getRange('C:C').setNumberFormat('@');
  if (!settings_().pagePin) setSetting_('pagePin', String(1000 + Math.floor(Math.random() * 9000)));  // PIN สุ่ม ดูได้ใน Log / ชีต Settings
  const c = calendar_();
  Logger.log('พร้อมแล้ว · PIN admin เพจ = ' + settings_().pagePin + ' · ปฏิทิน: ' + c.getName());
}

const MSH_ = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN', 'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC'];
function shortRange_(a, b) {
  const A = a.split('-').map(Number), B = (b || a).split('-').map(Number), Y = ' ' + B[0];
  if (A[0] !== B[0]) return A[2] + ' ' + MSH_[A[1] - 1] + ' ' + A[0] + '–' + B[2] + ' ' + MSH_[B[1] - 1] + Y;
  if (A[1] === B[1]) return (A[2] === B[2] ? A[2] : A[2] + '–' + B[2]) + ' ' + MSH_[B[1] - 1] + Y;
  return A[2] + ' ' + MSH_[A[1] - 1] + '–' + B[2] + ' ' + MSH_[B[1] - 1] + Y;
}

/** Run ครั้งเดียวหลังวางโค้ด: อัปเดตชื่อรอบ workshop ในแอปหน้าร้าน (แบบ 11–13 DEC) และเอาเบอร์โทรลูกค้าออก */
function อัปเดตรอบหน้าร้าน() {
  syncRounds_(readOnline_().filter(function (r) { return r.kind === 'round'; }).map(function (r) { return r.id; }));
  Logger.log('อัปเดตรอบหน้าร้านแล้ว');
}


/* =====================================================================
 * หน้าลงทะเบียนผู้ร่วม (oldlab.co/reg/?t=รหัส) — ไม่ใช้ PIN ใช้รหัสสุ่มต่อออเดอร์
 * ข้อมูลเต็มอยู่ในชีต Reg · ในออเดอร์เก็บแค่ชื่อ ชื่อเล่น อาหาร และป้ายไม่รับประกัน (rg)
 * ===================================================================== */
const TZ_ = 'Asia/Bangkok';
const CODE_VER_ = '2026-12-12.r2';
/* ห้องของลูกค้า workshop อ่านสดจากออเดอร์ออนไลน์ (ข้อมูลชุดเดียวกับหน้าออนไลน์) ทุกครั้งที่แอปหน้าร้านโหลดรอบ */
function olRooms_(rounds, rid) {
  if (!rid || String(rid).indexOf('ol_') !== 0) return rounds;
  const r = rounds.filter(function (x) { return x.id === rid; })[0];
  if (!r || !r.guests || !r.guests.length) return rounds;
  const ords = {};
  readOnline_().forEach(function (x) { if (x.kind === 'order' && x.data) ords[x.id] = x.data; });
  const roundId = String(rid).slice(3);
  r.guests.forEach(function (g) {
    const m = String(g.id).match(/^ol_(.+)_(\d+)$/); if (!m) return;
    const o = ords[m[1]]; if (!o) return;
    const it = (o.items || []).filter(function (i) { return i.round === roundId; })[0]; if (!it) return;
    const room = it.opt === 'own' ? 'พักนอก' : (it.lodge || []).map(function (u) { return u === 'TH' ? 'บ้านต้นไม้' : u; }).join('·');
    if (room) g.room = room; else delete g.room;
  });
  return rounds;
}
function now_() { return Utilities.formatDate(new Date(), TZ_, 'yyyy-MM-dd HH:mm'); }
function regFind_(t) {
  t = String(t || '');
  if (!/^[A-Za-z0-9]{16,40}$/.test(t)) return null;
  const all = readOnline_();
  const row = all.filter(function (r) { return r.kind === 'order' && r.data && r.data.regTok === t; })[0];
  if (!row) return null;
  const o = row.data, it = (o.items || []).filter(function (i) { return i.type === 'ws'; })[0];
  if (!it) return null;
  const rr = all.filter(function (r) { return r.kind === 'round' && r.id === it.round; })[0];
  if (!rr || !rr.data) return null;
  return { row: row, o: o, it: it, r: rr.data };
}
function regSheet_() {
  const sh = sheet_('Reg'), pr = PropertiesService.getScriptProperties();
  if (!pr.getProperty('regFmt')) { sh.getRange('A:R').setNumberFormat('@'); pr.setProperty('regFmt', '1'); }
  return sh;
}
function regPeople_(t) {
  regSheet_();
  return read_('Reg').filter(function (x) { return String(x.tok) === t; });
}
function regLockDay_(r) { return addDays_(r.start, -3); }   // ทำประกันก่อนวันกิจกรรม 2 วัน → แก้ได้ถึง 23:59 ของวันก่อนนั้น
function regLocked_(r) { return Utilities.formatDate(new Date(), TZ_, 'yyyy-MM-dd') > regLockDay_(r); }
function regMask_(v) { v = String(v || ''); return v ? v.replace(/.(?=.{4})/g, '•') : ''; }
function regPub_(x) {
  return { k: Number(x.k), name: x.name, nick: x.nick, phone: x.phone, email: x.email, food: x.food,
    ins: x.ins !== 'no', dob: x.dob, idMask: regMask_(x.idno), savedAt: x.savedAt, edited: x.savedAt !== x.firstAt };
}
function reg_(p) {
  const f = regFind_(p.t);
  if (!f) return { error: 'notfound' };
  const o = f.o, it = f.it, r = f.r;
  if (['cancel', 'refund', 'refunded'].indexOf(o.status) >= 0) return { error: 'closed' };
  if (o.status !== 'paid' && o.status !== 'postpone') return { error: 'unpaid' };
  const n = (Number(it.qty) || 0) + (Number(it.follow) || 0);
  const info = function (ppl) {
    return { ok: true, no: o.no, name: o.co && o.co.name ? o.co.name : o.name, lang: o.lang || 'th', ws: it.ws,
      start: r.start, end: r.end, qty: Number(it.qty) || 0, follow: Number(it.follow) || 0, opt: it.opt, lodge: it.lodge || [],
      lockDay: regLockDay_(r), locked: regLocked_(r), c: (o.rg && o.rg.done && o.rg.c) || '', people: ppl.map(regPub_).sort(function (a, b) { return a.k - b.k; }) };
  };
  if (p.action === 'regGet') return info(regPeople_(o.regTok));
  // regSave
  if (regLocked_(r)) return { error: 'locked' };
  const k = Math.floor(Number(p.k));
  if (!(k >= 0 && k < n)) return { error: 'bad' };
  const d = p.p || {}, cl = function (v, m) { return String(v == null ? '' : v).trim().slice(0, m || 120); };
  const x = { name: cl(d.name), nick: cl(d.nick, 40), phone: cl(d.phone, 30), email: cl(d.email), food: cl(d.food, 300),
    ins: d.ins === false ? 'no' : 'yes', dob: cl(d.dob, 10), idno: cl(d.idno, 30).replace(/[\s-]/g, '') };
  if (!x.name || !x.nick || !x.phone || !d.consent) return { error: 'required' };
  if (x.email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(x.email)) return { error: 'email' };
  return locked_(function () {
    const tok = o.regTok, id = tok + '_' + k;
    const old = regPeople_(tok).filter(function (y) { return y.id === id; })[0];
    if (x.ins === 'yes') {
      if (!x.idno && old && old.idno) x.idno = String(old.idno);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(x.dob) || x.idno.length < 6) return { error: 'ins' };
    } else { x.dob = ''; x.idno = ''; }
    const t = now_();
    upsert_('Reg', { id: id, tok: tok, orderNo: o.no, workshop: it.ws, start: r.start, k: k, name: x.name, nick: x.nick, phone: x.phone,
      email: x.email, food: x.food, ins: x.ins, dob: x.dob, idno: x.idno, consent: 'yes', savedAt: t, firstAt: old ? old.firstAt : t, orderId: o.id, arrivedAt: old ? old.arrivedAt : '' });
    const ppl = regPeople_(tok);
    // เขียนสรุปกลับไปที่ออเดอร์ (เฉพาะข้อมูลที่แอปควรเห็น)
    const cur = readOnline_().filter(function (y) { return y.id === o.id; })[0];
    const od = (cur && cur.data) || o, was = od.rg || {};
    const done = ppl.length >= n;
    od.rg = { n: ppl.length, tot: n, done: done, at: t, edit: was.done && done ? t : (was.edit || ''), mailed: was.mailed || false,
      c: was.c || Utilities.getUuid().replace(/-/g, ''),   // รหัส QR เช็กอิน (แยกจากลิงก์ลูกค้า ใช้คู่กับ PIN staff)
      ppl: ppl.map(function (y) { return { k: Number(y.k), nick: y.nick, name: y.name, food: y.food, noIns: y.ins === 'no', in: y.arrivedAt || '' }; }).sort(function (a, b) { return a.k - b.k; }) };
    if (done && !was.mailed) { try { regMail_(od, it, r, ppl, p.t); od.rg.mailed = true; } catch (e) { od.rg.mailErr = String(e.message || e); } }
    try { regNotify_(od, it, r, ppl, k, !old, done && !was.done); } catch (e) { od.rg.notifyErr = String(e.message || e); }
    upsert_('Online', { id: o.id, kind: 'order', data: JSON.stringify(od), updatedAt: Date.now() });
    try { syncRounds_([it.round]); } catch (e) {}   // ชื่อเล่นที่ลงทะเบียนขึ้นในแอปหน้าร้าน
    const res = info(ppl); res.c = done ? od.rg.c : ''; return res;
  });
}
// ส่งอีเมลยืนยันการลงทะเบียน (ครั้งแรกที่ครบทุกคน) ไปที่อีเมลที่ผู้ร่วมกรอกไว้
function regMail_(o, it, r, ppl, t) {
  const to = ppl.map(function (y) { return y.email; }).filter(Boolean).filter(function (v, i, a) { return a.indexOf(v) === i; });
  if (!to.length) return;
  const en = o.lang === 'en', link = 'https://oldlab.co/reg/?t=' + t;
  const M = en ? ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'] : ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];
  const dd = function (s) { const a = s.split('-').map(Number); return a[2] + ' ' + M[a[1] - 1] + ' ' + a[0]; };
  const tm = it.ws === 'honey' ? ['8:00', '14:00'] : ['9:30', '13:00'];
  const e = function (s) { return String(s || '').replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  const list = ppl.slice().sort(function (a, b) { return a.k - b.k; }).map(function (y) { return '<li><b>' + e(y.nick) + '</b> ' + e(y.name) + '</li>'; }).join('');
  const body = '<div style="font-family:sans-serif;max-width:520px;color:#141412">' +
    '<div style="background:#141412;color:#f3ede3;padding:18px 22px;border-radius:12px 12px 0 0;font-size:14px">' + (en ? 'Registration confirmed' : 'ยืนยันการลงทะเบียน') + ' · ' + e(o.no) + '</div>' +
    '<div style="background:#f8f4ed;padding:20px 22px;border-radius:0 0 12px 12px;line-height:1.6">' +
    '<div style="display:inline-block;background:#3a7d44;color:#fff;border-radius:99px;padding:6px 14px;font-size:14px">✓ ' + (en ? 'Application complete' : 'การสมัครเสร็จสมบูรณ์') + '</div>' +
    '<p style="font-size:15px">' + (en ? 'Dates: ' : 'วันที่: ') + dd(r.start) + ' – ' + dd(r.end) + '<br>' + (en ? 'Starts ' : 'เริ่ม ') + tm[0] + (en ? ' · ends ' : ' · จบ ') + tm[1] + '<br>' +
    (en ? 'Suan Charoenwan (Oldlab), Chiang Dao, Chiang Mai' : 'สวนเจริญวัน (Oldlab) อ.เชียงดาว เชียงใหม่') + '</p>' +
    '<p style="font-size:14px;margin-bottom:4px">' + (en ? 'Participants' : 'ผู้ร่วม') + '</p><ul style="margin-top:0">' + list + '</ul>' +
    '<p><a href="' + link + '" style="display:inline-block;background:#141412;color:#f3ede3;text-decoration:none;padding:10px 18px;border-radius:10px">' + (en ? 'Open / download confirmation' : 'เปิด / ดาวน์โหลดเอกสารยืนยัน') + '</a></p>' +
    '<p style="font-size:12.5px;color:#6f6a5e">' + (en ? 'Tel' : 'โทร') + ' 093-317 2111 · hello@oldlab.co</p></div></div>';
  MailApp.sendEmail({ to: to.join(','), subject: (en ? 'Registration confirmed · ' : 'ยืนยันการลงทะเบียน · ') + o.no, htmlBody: body, name: 'Oldlab' });
}
/** Run ครั้งเดียวหลังวางโค้ด: สร้างชีต Reg และขอสิทธิ์ส่งอีเมล */
function setupReg() {
  ensureHeaders_();
  regSheet_();
  Logger.log('พร้อมแล้ว · ชีต Reg · อีเมลเหลือส่งได้วันนี้ ' + MailApp.getRemainingDailyQuota() + ' ฉบับ');
}


/* =====================================================================
 * เช็กอินวันมาถึง: staff สแกน QR ในเอกสารยืนยันการลงทะเบียน (oldlab.co/reg/?c=รหัส)
 * ต้องใส่ PIN staff / ผู้ดูแล / admin เพจ · เห็นแค่ชื่อ ห้อง อาหาร ป้ายไม่รับประกัน
 * ===================================================================== */
const UNIT_TH_ = { A1: 'ห้อง A1', A2: 'ห้อง A2', B1: 'เต็นท์ B1', B2: 'เต็นท์ B2', TH: 'บ้านต้นไม้' };
function chk_(p, s) {
  const pin = String(p.pin || '');
  if (!pin || [s.pin, s.adminPin, s.pagePin].filter(Boolean).map(String).indexOf(pin) < 0) return { error: 'pin' };
  const c = String(p.c || '');
  if (!/^[a-f0-9]{32}$/.test(c)) return { error: 'notfound' };
  const all = readOnline_();
  const me = all.filter(function (r) { return r.kind === 'order' && r.data && r.data.rg && r.data.rg.c === c; })[0];
  if (!me) return { error: 'notfound' };
  const it0 = (me.data.items || []).filter(function (i) { return i.type === 'ws'; })[0];
  const rid = it0 && it0.round, rr = all.filter(function (r) { return r.kind === 'round' && r.id === rid; })[0];
  if (!rr || !rr.data) return { error: 'notfound' };
  const inRound = function (o) { return LIVE_[o.status] && (o.items || []).some(function (i) { return i.round === rid; }); };
  if (p.action === 'chkSet') {
    const oid = String(p.o || ''), k = Math.floor(Number(p.k)), on = !!p.on;
    const row = all.filter(function (r) { return r.kind === 'order' && r.id === oid && r.data && inRound(r.data); })[0];
    if (!row || !row.data.rg || !row.data.regTok) return { error: 'bad' };
    locked_(function () {
      const cur = readOnline_().filter(function (y) { return y.id === oid; })[0], od = cur.data, t = on ? now_() : '';
      (od.rg.ppl || []).forEach(function (x) { if (x.k === k || k < 0) x.in = on ? (x.in || t) : ''; });
      regSheet_();
      read_('Reg').filter(function (y) { return String(y.tok) === od.regTok && (k < 0 || Number(y.k) === k); }).forEach(function (y) {
        patch_('Reg', [y.id], { arrivedAt: on ? (y.arrivedAt || t) : '' });
      });
      upsert_('Online', { id: oid, kind: 'order', data: JSON.stringify(od), updatedAt: Date.now() });
    });
    return chk_({ action: 'chkGet', pin: pin, c: c }, s);
  }
  const stay = function (it) {
    if (it.opt !== 'stay') return 'พักด้านนอก';
    const u = (it.lodge || []).map(function (x) { return UNIT_TH_[x] || x; });
    return u.length ? u.join(' · ') : 'พักกับเรา (ยังไม่ระบุห้อง)';
  };
  const groups = all.filter(function (r) { return r.kind === 'order' && r.data && inRound(r.data); }).map(function (r) {
    const o = r.data, it = (o.items || []).filter(function (i) { return i.round === rid; })[0];
    const n = (Number(it.qty) || 0) + (Number(it.follow) || 0), rg = o.rg || {};
    return { id: o.id, me: o.id === me.id, no: o.no, name: o.co && o.co.name ? o.co.name : o.name, n: n, paid: o.status === 'paid',
      stay: stay(it), lodge: it.opt === 'stay' ? (it.lodge || []) : ['OUT'], reg: !!rg.done,
      ppl: (rg.ppl || []).map(function (x) { return { k: x.k, nick: x.nick, name: x.name, food: x.food, noIns: x.noIns, in: x.in || '' }; }) };
  });
  return { ok: true, ws: rr.data.ws, start: rr.data.start, end: rr.data.end, groups: groups };
}


// แจ้งร้านทางอีเมลทุกครั้งที่มีคนลงทะเบียน/แก้ข้อมูล (ไม่มีเลขบัตร/วันเกิดในอีเมล)
const REG_NOTIFY_TO_ = 'hello@oldlab.co';
function regNotify_(o, it, r, ppl, k, isNew, justDone) {
  const n = (Number(it.qty) || 0) + (Number(it.follow) || 0), me = ppl.filter(function (y) { return Number(y.k) === k; })[0] || {};
  const e = function (v) { return String(v || '').replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  const who = o.co && o.co.name ? o.co.name : o.name;
  const head = justDone ? '✓ ลงทะเบียนครบ ' + ppl.length + '/' + n : isNew ? 'ลงทะเบียนเพิ่ม ' + ppl.length + '/' + n : 'แก้ไขข้อมูลผู้ร่วม';
  const rows = ppl.slice().sort(function (a, b) { return a.k - b.k; }).map(function (y) {
    return '<tr><td style="padding:4px 10px 4px 0"><b>' + e(y.nick) + '</b> ' + e(y.name) + (Number(y.k) === k ? ' <span style="color:#c24a24">(ล่าสุด)</span>' : '') + '</td><td style="padding:4px 10px 4px 0;color:#6f6a5e">' +
      e(y.food || '-') + '</td><td style="padding:4px 0;color:' + (y.ins === 'no' ? '#a33a2a' : '#6f6a5e') + '">' + (y.ins === 'no' ? 'ไม่รับประกัน' : 'รับประกัน') + '</td></tr>';
  }).join('');
  const body = '<div style="font-family:sans-serif;color:#141412;font-size:14px;line-height:1.6">' +
    '<p style="font-size:16px;margin:0 0 6px"><b>' + head + '</b> · ' + e(o.no) + ' · ' + e(who) + '</p>' +
    '<p style="margin:0 0 10px;color:#6f6a5e">' + e(it.ws) + ' · ' + e(r.start) + ' ถึง ' + e(r.end) + (me.nick ? ' · ล่าสุด: ' + e(me.nick) : '') + '</p>' +
    '<table style="border-collapse:collapse;font-size:14px">' + rows + '</table>' +
    '<p style="color:#6f6a5e;font-size:12.5px;margin-top:12px">ข้อมูลเต็ม (เบอร์ วันเกิด เลขบัตร) อยู่ในชีต Reg · ในแอปเปิดออเดอร์แล้วกด ↻ อัปเดต</p></div>';
  MailApp.sendEmail({ to: REG_NOTIFY_TO_, subject: '[ลงทะเบียน] ' + head + ' · ' + o.no + ' ' + who, htmlBody: body, name: 'Oldlab ระบบลงทะเบียน' });
}
