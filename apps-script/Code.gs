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
  Orders: ['id', 'roundId', 'guestId', 'guestName', 'itemId', 'itemName', 'cat', 'price', 'qty', 'total', 'note', 'paid', 'method', 'paidAt', 'createdAt', 'prep', 'doneAt', 'brand', 'opt']
};
const DATE_COLS = ['createdAt', 'paidAt', 'doneAt'];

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
    const pin = String(p.pin || ''), adm = String(p.admin || '');
    const hasAdmin = !!s.adminPin;
    let role = null;
    if (hasAdmin && (pin === s.adminPin || adm === s.adminPin)) role = 'admin';
    else if (pin && pin === String(s.pin || '')) role = hasAdmin ? 'staff' : 'admin';
    if (!role) return { error: 'pin' };
    const A = role === 'admin', NO = { error: 'forbidden' };
    switch (p.action) {
      case 'load':
        ensureShopRound_();
        return {
          role: role,
          hasAdminPin: hasAdmin,
          shopName: s.shopName || 'Lab Café',
          menu: read_('Menu'),
          rounds: read_('Rounds').map(function (r) { r.guests = parse_(r.guests); return r; }),
          brands: read_('Brands'),
          orders: p.roundId ? read_('Orders').filter(function (o) { return o.roundId === p.roundId; }) : []
        };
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
          if (!list.some(function (x) { return x.id === gid; })) list.push(contact ? { id: gid, name: name, contact: contact } : { id: gid, name: name });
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
