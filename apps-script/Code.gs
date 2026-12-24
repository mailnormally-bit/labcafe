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
  Staff: ['id', 'name', 'pin', 'active', 'sort', 'role', 'simple', 'noTime', 'pinTmp', 'payType', 'payRate', 'otRate'],
  Attendance: ['id', 'staffId', 'name', 'day', 'inAt', 'inLat', 'inLng', 'inDist', 'outAt', 'outLat', 'outLng', 'outDist', 'flag', 'tok', 'note', 'seenAt'],
  // ลงทะเบียนผู้ร่วม workshop (จากหน้า oldlab.co/reg) 1 แถว = 1 คน · ใช้ทำประกัน · ห้ามขึ้น GitHub
  // LAB/HOUSE. แอปหลังบ้าน staff (/staff/)
  Stock: ['id', 'kind', 'name', 'unit', 'qty', 'min', 'cat', 'menuId', 'opt', 'cost', 'note', 'active', 'sort', 'syncAt', 'updatedAt', 'locs', 'locNote', 'photo', 'costOff', 'part'],
  StockLog: ['id', 'itemId', 'name', 'kind', 'delta', 'after', 'type', 'ref', 'by', 'at', 'note'],
  Tasks: ['id', 'title', 'detail', 'who', 'due', 'status', 'prio', 'repeat', 'by', 'createdAt', 'doneAt', 'doneBy', 'sort', 'check', 'reviewBy', 'reviewAt', 'reviewNote', 'mode', 'files', 'sendNote', 'priv', 'imp', 'proj'],
  Notes: ['id', 'kind', 'title', 'body', 'tags', 'items', 'menuId', 'yield', 'by', 'createdAt', 'updatedAt', 'pin', 'syncAt', 'read'],
  // ที่เก็บของ: area = อาคาร/ห้อง · spot = ตู้/ชั้น/มุม · box = กล่อง
  Places: ['id', 'code', 'name', 'kind', 'parent', 'note', 'sort'],
  // ของต้องซื้อ: kind = raw วัตถุดิบ / prod สินค้า / tool อุปกรณ์ / other อื่นๆ · itemId ผูกกับ Stock
  // status: need ต้องซื้อ → got ซื้อแล้ว (รอของถึง) → bought ส่งเข้ารอเก็บแล้ว · cat หมวด · price/shop/bill/billId บัญชีสั่งซื้อ
  Buy: ['id', 'name', 'qty', 'unit', 'note', 'itemId', 'kind', 'urgent', 'status', 'by', 'at', 'doneBy', 'doneAt', 'photo', 'cat', 'gotBy', 'gotAt', 'price', 'shop', 'bill', 'billId', 'part'],
  // ของประจำ: ของที่สั่งบ่อย บันทึกพร้อมรูป
  BuyFav: ['id', 'name', 'qty', 'unit', 'cat', 'note', 'photo', 'itemId', 'by', 'at'],
  // ของรอเก็บ: ของเข้า (ซื้อ / จากสวน / อื่นๆ) ที่ยังไม่ได้เก็บเข้าที่ · status wait → stored
  Inbox: ['id', 'name', 'qty', 'unit', 'src', 'itemId', 'kind', 'photo', 'note', 'buyId', 'by', 'at', 'status', 'doneBy', 'doneAt', 'place'],
  // ลูกค้าเก่าก่อนมีระบบ (นำเข้าจาก Google Sheet เดิม) · ไม่มีเลขบัตร/วันเกิด · visits = JSON [[เรื่อง, วันที่, ปี], ...]
  Guests: ['id', 'name', 'nick', 'phone', 'email', 'food', 'visits', 'src', 'at'],
  Reg: ['id', 'tok', 'orderNo', 'workshop', 'start', 'k', 'name', 'nick', 'phone', 'email', 'food', 'ins', 'dob', 'idno', 'consent', 'savedAt', 'firstAt', 'orderId', 'arrivedAt'],
  // ใครเปิดดูรายชื่อทำประกัน (เลขบัตร/วันเกิด) เมื่อไหร่
  RegLog: ['id', 'at', 'who', 'round', 'n']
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
    if (p.bridge) return bridge_(p);   // เรียกจากระบบใหม่ (Cloudflare): รูป อีเมล ปฏิทิน ย้ายข้อมูล
    ensureHeaders_();
    const s = settings_();
    // ย้ายไประบบใหม่แล้ว: ไม่รับคำสั่งที่นี่อีก (กันเครื่องที่ยังเปิดแอปเก่าเขียนข้อมูลผิดที่)
    if (s.movedTo) return { error: 'ระบบย้ายไปที่ใหม่แล้ว · ปิดแล้วเปิดแอปใหม่ หรือแตะอัปเดตแอป', movedTo: s.movedTo };
    if (p.action === 'regGet' || p.action === 'regSave') return reg_(p);
    if (p.action === 'chkGet' || p.action === 'chkSet') return chk_(p, s);
    if (String(p.action || '').indexOf('ol') === 0) return online_(p, s);
    const pin = String(p.pin || ''), adm = String(p.admin || '');
    const hasAdmin = !!s.adminPin;
    let role = null;
    if (hasAdmin && (pin === s.adminPin || adm === s.adminPin)) role = 'admin';
    else if (pin && pin === String(s.pin || '')) role = hasAdmin ? 'staff' : 'admin';
    if (!role && staffOn_().length) {
      // เข้าด้วยชื่อ + PIN ส่วนตัวอย่างเดียว ไม่ต้องใช้ PIN ร้าน
      if (p.action === 'staffList' || p.action === 'staffIn') role = 'staff';
      else if (p.stok && meOf_(String(p.stok), attCfg_(s))) role = 'staff';
      else if (!pin) return { error: 'clock' };
    }
    if (!role) return { error: 'pin' };
    const NO = { error: 'forbidden' };
    if (p.action === 'staffList' || p.action === 'staffIn') return staffGate_(p, s);
    // เมื่อมีรายชื่อ staff แล้ว ทุกคน "เข้างาน" ด้วยชื่อ + PIN ของตัวเองก่อนใช้แอป
    const crew = staffOn_(), attOn = crew.length > 0, ac = attCfg_(s);
    let me = null;
    if (attOn && p.stok) me = meOf_(String(p.stok), ac);
    if (me && Date.now() - (Number(me.seenAt) || 0) > 10 * 60e3) locked_(function () { patch_('Attendance', [me.id], { seenAt: Date.now() }); });   // บันทึกเวลาใช้งานล่าสุด
    if (role !== 'admin' && attOn && !me) return { error: 'clock' };
    if (me && me.flag === 'off' && !/^(hs|pp)/.test(String(p.action)) && p.action !== 'whoAmI' && p.action !== 'staffOut') return { error: 'clock' };   // LAB/PEOPLE. กับ HOME/LAB. ทีมใช้นอกร้านได้   // เข้าแอปนอกร้าน: ใช้ LAB/HOUSE ได้ แต่ยังใช้แอปร้านไม่ได้
    // สิทธิ์: owner = แอดมินหลัก (ตั้งค่าทุกอย่าง) · lead = PROF./head ใช้แอปร้านได้ทุกส่วน ยกเว้นตั้งค่า PIN ทีม เวลางาน
    const rank = me ? String((crew.filter(function (x) { return x.id === me.staffId; })[0] || {}).role || '') : '';
    const OWNER = role === 'admin' || rank === 'owner';
    if (rank === 'owner' || rank === 'lead') role = 'admin';
    const A = role === 'admin';
    if (!OWNER && ['setPins', 'staffSave', 'attSet', 'attEdit', 'attDel', 'setShop'].indexOf(p.action) >= 0) return { error: 'เฉพาะแอดมินหลัก' };
    if (/^hs/.test(String(p.action))) return house_(p, A, me, ac, OWNER, rank);
    // HOME/LAB. (oldlab.co/api/hl) ใช้เช็คว่าเป็นทีมจริง ก่อนให้ดู/ตอบ LOG ลูกค้า
    if (p.action === 'whoAmI') return { ok: true, role: A ? 'admin' : 'staff', owner: OWNER, name: me ? me.name : '', sid: me ? me.staffId : '' };
    // LAB/PEOPLE. (oldlab.co/people) หลังบ้านลูกค้า: รอบ workshop ผู้ร่วม ประกัน ลูกค้าเก่า · สิทธิ์ตามตำแหน่งใน LAB/HOUSE
    if (/^pp/.test(String(p.action))) return people_(p, A, OWNER, me);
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
          rows: read_('Attendance').map(pub_).filter(function (r) { return r.day >= from && r.day <= to && r.flag !== 'off'; }),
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
        if (pin && !/^\d{4}$/.test(pin)) return { error: 'PIN ต้องเป็นตัวเลข 4 หลัก' };
        return locked_(function () {
          const sh = sheet_('Staff');
          sh.getRange('C:C').setNumberFormat('@');
          const old = x.id ? read_('Staff').filter(function (y) { return y.id === x.id; })[0] : null;
          if (!old && !pin) return { error: 'ตั้ง PIN ให้ staff ใหม่ด้วย' };
          const row = { id: old ? old.id : 'st' + Date.now(), name: name, pin: pin || String(old.pin), active: x.active !== false, sort: old ? old.sort : Date.now(), role: old ? old.role : '', simple: old ? old.simple : '', noTime: old ? old.noTime : '', pinTmp: pin && (!old || pin !== String(old.pin)) ? 1 : (old ? old.pinTmp : ''), payType: old ? old.payType : '', payRate: old ? old.payRate : '', otRate: old ? old.otRate : '' };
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
          // รอบหน้าร้าน (walk-in) ไม่มีวันปิด: ส่งเฉพาะ 60 วันล่าสุด + ที่ยังไม่จ่าย (ของเก่าดูในสรุปยอด)
          orders: p.roundId ? read_('Orders').filter(function (o) { return o.roundId === p.roundId && (p.roundId !== 'shop' || !yes_(o.paid) || (Number(o.createdAt) || 0) > Date.now() - 60 * 864e5); }) : []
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
    lat: s.shopLat ? Number(s.shopLat) : null, lng: s.shopLng ? Number(s.shopLng) : null,
    idle: s.attIdle === undefined || s.attIdle === '' ? 8 : Math.max(0, Number(s.attIdle) || 0) };   // ชม. ที่ไม่ได้ใช้งานแล้วออกให้อัตโนมัติ (0 = ปิด)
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
// อยู่นอกร้าน = รู้ตำแหน่งร้าน + รู้ตำแหน่งเครื่อง + ห่างเกินระยะที่ตั้งไว้ (ไม่รู้ตำแหน่ง = นับเวลาตามปกติ)
function isFar_(g, c) { return c.lat != null && g.dist !== '' && Number(g.dist) > c.radius; }
// คนที่ "ไม่นับเวลางาน" (แอดมินหลัก / PROF.) อยู่ในระบบต่อได้ข้ามวัน จนกว่าจะกดออกเอง
function noTimeIds_() { const o = {}; read_('Staff').forEach(function (x) { if (yes_(x.noTime)) o[x.id] = 1; }); return o; }
function meOf_(tok, c) {
  if (!tok) return null;
  const day = bizDay_(Date.now(), c), nt = noTimeIds_();
  return read_('Attendance').filter(function (r) { return r.tok === tok && !r.outAt && (dayStr_(r.day) === day || nt[r.staffId]); })[0] || null;
}
// ลืมออกงาน: ข้ามเวลาตัดรอบแล้ว = ปิดให้และติดป้าย
function closeStale_(c) {
  const day = bizDay_(Date.now(), c);
  const nt = noTimeIds_();
  const now = Date.now(), idleMs = (Number(c.idle) || 0) * 3600e3;
  // ลืมออกงาน: ปิดให้ที่ "เวลาใช้งานล่าสุด" · ไม่ได้ใช้งานนานเกินกำหนด: ออกให้อัตโนมัติ
  read_('Attendance').forEach(function (r) {
    if (r.outAt || nt[r.staffId] || r.flag === 'forgot') return;
    const seen = Math.max(Number(r.seenAt) || 0, Number(r.inAt) || 0);
    if (r.flag === 'off') { if (dayStr_(r.day) !== day || (idleMs && seen && now - seen > idleMs)) patch_('Attendance', [r.id], { tok: '', outAt: seen || '' }); return; }   // เข้าแอปนอกร้าน: ปิดเฉยๆ ไม่นับเวลา
    if (dayStr_(r.day) !== day) patch_('Attendance', [r.id], { flag: 'forgot', tok: '', outAt: seen || '', note: 'ลืมออกงาน · ใช้เวลาใช้งานล่าสุด' });
    else if (idleMs && seen && now - seen > idleMs) patch_('Attendance', [r.id], { flag: 'forgot', tok: '', outAt: seen, note: 'ออกอัตโนมัติ · ไม่ได้ใช้งาน ' + c.idle + ' ชม.' });
  });
}
const VIEW_ONLY_ = 'แค่เข้าดู · ไม่นับเวลา', VIEW_TASK_ = 'รับงานเพิ่ม · ไม่นับเวลา';
function viewOf_(note) { const n = String(note || ''); return n.indexOf(VIEW_ONLY_) === 0 || n.indexOf(VIEW_TASK_) === 0; }
function staffGate_(p, s) {
  const crew = staffOn_().sort(function (a, b) { return (Number(a.sort) || 0) - (Number(b.sort) || 0); });
  if (p.action === 'staffList') {
    const c0 = attCfg_(s), d0 = bizDay_(Date.now(), c0), nt0 = noTimeIds_();
    const on = read_('Attendance').filter(function (r) { return !r.outAt && r.tok && r.flag !== 'off' && (dayStr_(r.day) === d0 || nt0[r.staffId]); }).map(function (r) { return r.staffId; });
    return { staff: crew.map(function (x) { return { id: x.id, name: x.name, pl: String(x.pin || '').length || 4 }; }), hasOwner: crew.some(function (x) { return x.role === 'owner'; }), on: on };
  }
  const x = crew.filter(function (y) { return y.id === p.sid; })[0];
  if (!x) return { error: 'ไม่พบชื่อ staff นี้' };
  const cache = CacheService.getScriptCache(), ck = 'pinfail_' + x.id, fails = Number(cache.get(ck) || 0);
  if (fails >= 5) return { error: 'ใส่ PIN ผิดหลายครั้ง รอ 5 นาทีแล้วลองใหม่' };
  if (String(x.pin) !== String(p.spin || '')) { cache.put(ck, String(fails + 1), 300); return { error: 'PIN ไม่ถูกต้อง' }; }
  cache.remove(ck);
  const c = attCfg_(s);
  return locked_(function () {
    closeStale_(c);
    const sh = sheet_('Attendance');
    sh.getRange('D:D').setNumberFormat('@');
    const day = bizDay_(Date.now(), c);
    const open = read_('Attendance').filter(function (r) { return r.staffId === x.id && !r.outAt && (dayStr_(r.day) === day || yes_(x.noTime)) && r.tok; })[0];
    const g = geo_(p, c), now = Date.now(), far = isFar_(g, c) && !yes_(x.noTime);
    if (open && open.flag === 'off' && !p.link && !far && g.dist !== '' && !viewOf_(open.note)) {   // เคยเข้าแอปนอกร้าน · ตอนนี้มาถึงร้านแล้ว → เริ่มนับเวลา
      const f = { inAt: now, inLat: g.lat, inLng: g.lng, inDist: g.dist, flag: '', note: '' };
      patch_('Attendance', [open.id], f); Object.assign(open, f);
    }
    if (open && p.link && open.flag === 'off') return { error: viewOf_(open.note) ? 'วันนี้เลิกงานแล้ว · ใช้แอปร้านไม่ได้ · ถ้ากลับมาทำงาน กด OVERTIME ใน LAB/HOUSE ก่อน' : 'ยังไม่ได้เริ่มงาน (อยู่นอกพื้นที่ทำงาน) · เปิด LAB/HOUSE ที่ทำงานก่อน' };
    if (open) return { tok: open.tok, me: { name: open.name, inAt: open.inAt, inDist: open.inDist, radius: c.radius, off: open.flag === 'off', vw: viewOf_(open.note) } };
    // แอปร้าน: เชื่อมได้อย่างเดียว ต้องเข้างานที่ LAB/HOUSE ก่อน
    if (p.link) return { error: 'ยังไม่ได้เข้างาน · เข้างานที่แอป LAB/HOUSE ก่อน แล้วกลับมาแตะชื่ออีกครั้ง' };
    // วันนี้เคยกด GOOD NIGHT แล้ว → ถามก่อนว่าจะกลับมาทำงาน / รับงานเพิ่ม / แค่เข้าดู (ยังไม่สร้างแถวเวลา)
    const why = String(p.why || '');
    if (!yes_(x.noTime)) {
      const done = read_('Attendance').filter(function (r) { return r.staffId === x.id && dayStr_(r.day) === day && r.outAt && r.flag !== 'off'; });
      if (done.length && why !== 'ot' && why !== 'view' && why !== 'task') {
        const outAt = Math.max.apply(null, done.map(function (r) { return Number(r.outAt) || 0; }));
        const ms = done.reduce(function (a, r) { return a + Math.max(0, (Number(r.outAt) || 0) - (Number(r.inAt) || 0)); }, 0);
        return { ask: { st: 'done', outAt: outAt, ms: ms } };
      }
    }
    if (why === 'view' || why === 'task') {   // เข้าแอปได้ ไม่นับเวลา · ไม่เริ่มนับเองแม้อยู่ร้าน
      const vr = { id: 'a' + now + Math.floor(Math.random() * 1000), staffId: x.id, name: x.name, day: day, inAt: now, inLat: g.lat, inLng: g.lng, inDist: g.dist,
        outAt: '', outLat: '', outLng: '', outDist: '', flag: 'off', tok: Utilities.getUuid(), note: why === 'task' ? VIEW_TASK_ : VIEW_ONLY_ };
      upsert_('Attendance', vr);
      return { tok: vr.tok, me: { name: vr.name, inAt: now, inDist: g.dist, radius: c.radius, off: true, vw: true } };
    }
    const row = { id: 'a' + now + Math.floor(Math.random() * 1000), staffId: x.id, name: x.name, day: day, inAt: now, inLat: g.lat, inLng: g.lng, inDist: g.dist,
      outAt: '', outLat: '', outLng: '', outDist: '', flag: far ? 'off' : '', tok: Utilities.getUuid(), note: far ? 'เข้าแอปนอกพื้นที่ทำงาน · ไม่นับเวลางาน' : (why === 'ot' ? 'กลับมาทำงานหลังเลิกงาน (OT)' : '') };
    upsert_('Attendance', row);
    return { tok: row.tok, me: { name: row.name, inAt: now, inDist: g.dist, radius: c.radius, off: far } };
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

// ส่วนของร้านในหน้ามูลค่าของ: k คงที่ตลอด เปลี่ยนได้แค่ชื่อ
function hsParts_() {
  const v = parse_(settings_().parts || '[]');
  return Array.isArray(v) && v.length ? v : [{ k: 'ws', n: 'OLDLAB.' }, { k: 'bar', n: 'BAR' }, { k: 'st', n: 'STORE' }, { k: 'hl', n: 'HOME/LAB.' }, { k: 'mid', n: 'ส่วนกลาง' }];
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
    case 'olWho': return { ok: true, role: 'page', name: okAdmin ? 'แอดมิน' : 'แอดมินเพจ' };   // HOME/LAB. เช็ค PIN admin เพจ ก่อนส่งลิงก์ลงทะเบียน
    case 'olUpload': {   // สลิปโอน → Google Drive โฟลเดอร์ "สลิปโอน" (ในออเดอร์เก็บแค่รหัสไฟล์)
      const b64 = String(p.data || '');
      if (!b64) return { error: 'ไม่มีไฟล์' };
      if (b64.length > 8e6) return { error: 'รูปใหญ่เกินไป' };
      const name = String(p.name || 'slip.jpg').slice(0, 80), mime = String(p.mime || 'image/jpeg').slice(0, 60);
      const file = slipFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(b64), mime, Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HHmm') + ' ' + name));
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return { ok: true, file: { id: file.getId(), name: name } };
    }
    case 'olIns': {   // รายชื่อทำประกัน: เลขบัตร + วันเกิดเต็ม · เฉพาะ PIN ผู้ดูแล · บันทึกทุกครั้งที่เปิด
      if (!okAdmin) return { error: 'เฉพาะ PIN ผู้ดูแล' };
      const rid = String(p.round || ''), all = readOnline_();
      const toks = {};
      all.forEach(function (r) { if (r.kind === 'order' && r.data && r.data.regTok && ['cancel', 'refund', 'refunded'].indexOf(r.data.status) < 0 && (r.data.items || []).some(function (i) { return i.type === 'ws' && i.round === rid; })) toks[r.data.regTok] = r.data; });
      const ppl = read_('Reg').filter(function (x) { return toks[String(x.tok)]; }).map(function (x) {
        const o = toks[String(x.tok)];
        return { order: o.no || '', group: o.co && o.co.name ? o.co.name : o.name, k: Number(x.k), name: x.name, nick: x.nick, phone: x.phone, ins: x.ins !== 'no', dob: x.dob, idno: String(x.idno || '') };
      }).sort(function (a, b) { return a.order < b.order ? -1 : a.order > b.order ? 1 : a.k - b.k; });
      locked_(function () { upsert_('RegLog', { id: 'rl' + Date.now(), at: Date.now(), who: 'admin', round: rid, n: ppl.length }); });
      return { ok: true, people: ppl, keepDays: REG_KEEP_DAYS_ };
    }
    case 'olLoad':
      regPurge_();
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
          // จองก่อนมีระบบ (o.pre): ใช้ชื่อเล่นที่ admin พิมพ์ไว้ (o.nicks) ถ้ายังไม่มีคนลงทะเบียน
          const pn = x.o.nicks && String(x.o.nicks[k] || '').trim();
          guests.push({ id: 'ol_' + x.o.id + '_' + k, name: pp ? pp.nick : pn ? pn : (x.o.name || 'ลูกค้า') + (n > 1 ? ' ' + (k + 1) : ''), room: room, full: pp ? pp.name : '' });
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
const CODE_VER_ = '2026-12-14.h16';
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
// เลยกำหนดประกันแล้ว: คนที่ยังไม่เคยลงทะเบียนยังลงได้ถึงวันเริ่มกิจกรรม (คนที่ลงแล้วแก้เองไม่ได้)
function regLate_(r) { return regLocked_(r) && Utilities.formatDate(new Date(), TZ_, 'yyyy-MM-dd') <= r.start; }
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
      lockDay: regLockDay_(r), locked: regLocked_(r), late: regLate_(r), c: (o.rg && o.rg.done && o.rg.c) || '', people: ppl.map(regPub_).sort(function (a, b) { return a.k - b.k; }) };
  };
  if (p.action === 'regGet') return info(regPeople_(o.regTok));
  // regSave
  const late = regLate_(r);
  if (regLocked_(r) && !late) return { error: 'locked' };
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
    if (late && old) return { error: 'locked', late: true };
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
  const head = justDone ? '✓ ลงทะเบียนครบ ' + ppl.length + '/' + n : isNew ? 'ลงทะเบียนเพิ่ม ' + ppl.length + '/' + n : 'แก้ไขข้อมูลผู้ร่วม', late = isNew && regLate_(r);
  const rows = ppl.slice().sort(function (a, b) { return a.k - b.k; }).map(function (y) {
    return '<tr><td style="padding:4px 10px 4px 0"><b>' + e(y.nick) + '</b> ' + e(y.name) + (Number(y.k) === k ? ' <span style="color:#c24a24">(ล่าสุด)</span>' : '') + '</td><td style="padding:4px 10px 4px 0;color:#6f6a5e">' +
      e(y.food || '-') + '</td><td style="padding:4px 0;color:' + (y.ins === 'no' ? '#a33a2a' : '#6f6a5e') + '">' + (y.ins === 'no' ? 'ไม่รับประกัน' : 'รับประกัน') + '</td></tr>';
  }).join('');
  const body = '<div style="font-family:sans-serif;color:#141412;font-size:14px;line-height:1.6">' +
    '<p style="font-size:16px;margin:0 0 6px"><b>' + head + '</b> · ' + e(o.no) + ' · ' + e(who) + '</p>' +
    '<p style="margin:0 0 10px;color:#6f6a5e">' + e(it.ws) + ' · ' + e(r.start) + ' ถึง ' + e(r.end) + (me.nick ? ' · ล่าสุด: ' + e(me.nick) : '') + '</p>' +
    (late ? '<p style="margin:0 0 10px;color:#a33a2a"><b>ลงหลังกำหนดส่งประกัน</b>' + (me.ins === 'no' ? ' · คนนี้ไม่รับประกัน' : ' · เช็กว่ายังทำประกันทันไหม') + '</p>' : '') +
    '<table style="border-collapse:collapse;font-size:14px">' + rows + '</table>' +
    '<p style="color:#6f6a5e;font-size:12.5px;margin-top:12px">ข้อมูลเต็ม (เบอร์ วันเกิด เลขบัตร) อยู่ในชีต Reg · ในแอปเปิดออเดอร์แล้วกด ↻ อัปเดต</p></div>';
  MailApp.sendEmail({ to: REG_NOTIFY_TO_, subject: '[ลงทะเบียน' + (late ? ' · หลังกำหนดประกัน' : '') + '] ' + head + ' · ' + o.no + ' ' + who, htmlBody: body, name: 'Oldlab ระบบลงทะเบียน' });
}


// ================= LAB/HOUSE. แอปหลังบ้าน staff =================
// STOCK (kind prod) + RAW (kind raw) อยู่ชีต Stock · ทุกการเคลื่อนไหวลง StockLog
// เชื่อมร้าน: สินค้าที่ผูก menuId จะถูกตัดตามยอดขายใน Orders อัตโนมัติ
//            สูตร (Notes kind recipe) ที่ผูก menuId จะตัดวัตถุดิบตามจำนวนแก้วที่ขาย
function house_(p, A, me, ac, OWNER, rank) {
  const NO = { error: 'forbidden' };
  const by = me ? me.name : 'เจ้าของ', byId = me ? me.staffId : 'admin';
  const meRow = me ? read_('Staff').filter(function (x) { return x.id === me.staffId; })[0] : null;
  const LEAD = OWNER || rank === 'lead';   // PROF. (head) = สั่งงาน ตรวจงาน ดูทีม
  const now = Date.now(), num = function (v) { return Math.round((Number(v) || 0) * 1000) / 1000; };
  const str = function (v, n) { return String(v == null ? '' : v).trim().slice(0, n || 200); };
  switch (p.action) {
    case 'hsLoad': {
      locked_(function () { closeStale_(ac); hsSync_(); });
      const day = bizDay_(now, ac), from = addDays_(day, -40);
      const att = read_('Attendance').map(pub_);
      const tasks = read_('Tasks').map(function (t) { t.due = t.due ? dayStr_(t.due) : ''; t.files = parse_(t.files); return t; }).filter(function (t) {
        const mine = t.by === by || (me && String(t.who) === String(me.staffId));
        if (yes_(t.priv)) return OWNER || mine;   // งานส่วนตัว: คนสร้าง + คนรับงาน + แอดมินหลัก
        return true;                               // งานไม่ส่วนตัว: ทุกคนเห็น (ทีมงานเห็นงานเพื่อนแบบดูอย่างเดียวในหน้า TASK › ทีม · ติ๊ก/แก้แทนไม่ได้ ตรวจที่ hsTaskSet/hsTask)
      }).filter(function (t) { return t.status !== 'done' || (Number(t.doneAt) || 0) > now - 14 * 864e5; });
      const logs = read_('StockLog').sort(function (a, b) { return (Number(b.at) || 0) - (Number(a.at) || 0); }).slice(0, 300);
      return {
        role: OWNER ? 'admin' : (LEAD ? 'lead' : 'staff'), lead: LEAD, day: day, cfg: ac, ver: CODE_VER_,
        me: me ? { id: me.staffId, name: me.name, inAt: me.inAt, inDist: me.inDist, off: me.flag === 'off', vw: viewOf_(me.note), pinTmp: !!(meRow && yes_(meRow.pinTmp)) } : null,
        staff: staffOn_().sort(function (a, b) { return (Number(a.sort) || 0) - (Number(b.sort) || 0); }).map(function (x) { return { id: x.id, name: x.name, role: x.role === 'lead' || x.role === 'owner' ? x.role : '', noTime: yes_(x.noTime) }; }),
        crew: OWNER ? read_('Staff').filter(function (x) { return x.name; }).sort(function (a, b) { return (Number(a.sort) || 0) - (Number(b.sort) || 0); }).map(function (x) { return { id: x.id, name: x.name, role: x.role === 'lead' || x.role === 'owner' ? x.role : '', active: yes_(x.active), simple: yes_(x.simple), noTime: yes_(x.noTime), hasPin: !!String(x.pin || ''), payType: x.payType || '', payRate: x.payRate || '', otRate: x.otRate || '' }; }) : null,
        myPay: meRow ? { payType: meRow.payType || '', payRate: meRow.payRate || '', otRate: meRow.otRate || '' } : null,
        simple: !!(meRow && yes_(meRow.simple)),
        team: att.filter(function (r) { return r.day === day; }).map(function (r) { return { id: r.id, staffId: r.staffId, name: r.name, inAt: r.inAt, outAt: r.outAt, inDist: r.inDist, off: r.flag === 'off', vw: viewOf_(r.note) }; }),
        myAtt: att.filter(function (r) { return (OWNER || (me && r.staffId === me.staffId)) && r.day >= from; }),
        stock: read_('Stock').filter(function (x) { return yes_(x.active === '' ? true : x.active); }).map(function (x) { x.locs = parse_(x.locs); return x; }),
        places: read_('Places'),
        buy: read_('Buy').filter(function (b) { return b.status !== 'bought' || (Number(b.doneAt) || 0) > now - 120 * 864e5; }),   // ซื้อแล้ว 120 วัน = บัญชีสั่งซื้อย้อนหลัง
        buyHist: (function () { const m = {}; read_('Buy').forEach(function (b) { const k = String(b.name || '').trim().toLowerCase(), t = Number(b.gotAt || b.doneAt) || 0; if (k && Number(b.price) > 0 && (!m[k] || t > m[k].at)) m[k] = { name: b.name, qty: b.qty, unit: b.unit, price: Number(b.price), at: t }; }); return Object.keys(m).map(function (k) { return m[k]; }); })(),   // ราคาล่าสุดต่อชื่อ → งบที่คาดไว้
        packs: parse_(settings_().packs || '{}') || {},   // ขนาดแพ็คต่อชื่อของ
        buyCats: parse_(settings_().buyCats || '[]'), parts: LEAD ? hsParts_() : [],
        buyFav: read_('BuyFav'),
        inbox: read_('Inbox').filter(function (r) { return r.status !== 'stored' || (Number(r.doneAt) || 0) > now - 3 * 864e5; }),
        logs: logs, tasks: tasks, notes: read_('Notes').filter(function (n) { return n.kind !== 'msg' || OWNER || n.by === by; }).map(function (n) { n.items = parse_(n.items); return n; }),   // ข้อความแจ้งแอดมิน: เห็นแค่แอดมินหลัก + คนส่ง
        menu: read_('Menu').map(function (m) { return { id: m.id, name: m.name, cat: m.cat, opts: parse_(m.opts), brand: m.brand, price: m.price, active: m.active === '' ? true : yes_(m.active) }; })
      };
    }
    case 'hsItem': {   // เพิ่ม / แก้รายการสต๊อก
      const x = p.item || {}, kind = (x.kind === 'raw' || x.kind === 'tool') ? x.kind : 'prod', name = str(x.name, 80);
      if (!name) return { error: 'ใส่ชื่อรายการ' };
      return locked_(function () {
        const old = x.id ? read_('Stock').filter(function (y) { return y.id === x.id; })[0] : null;
        const menuId = str(x.menuId, 40), opt = str(x.opt, 40);
        const row = {
          id: old ? old.id : 'sk' + now + Math.floor(Math.random() * 100), kind: kind, name: name, unit: str(x.unit, 20) || 'ชิ้น',
          qty: old ? num(old.qty) : num(x.qty), min: num(x.min), cat: str(x.cat, 40), menuId: menuId, opt: opt,
          cost: x.cost === '' || x.cost == null ? '' : num(x.cost), note: str(x.note, 300), active: true,
          sort: old ? old.sort : now,
          syncAt: old && old.menuId === menuId && old.opt === opt ? old.syncAt : (menuId ? now : ''), updatedAt: now,
          locs: (Array.isArray(x.locs) ? x.locs : []).slice(0, 12).map(function (v) { return str(v, 40); }).filter(String), locNote: str(x.locNote, 120),
          photo: x.photo === undefined ? (old ? old.photo || '' : '') : str(x.photo, 200),
          costOff: x.costOff === undefined ? (old ? old.costOff || '' : '') : (x.costOff ? 1 : ''),   // 1 = ไม่นำไปคิดต้นทุนสินค้า
          part: old ? old.part || '' : ''   // ของส่วนไหน (ตั้งผ่าน hsPart)
        };
        upsert_('Stock', row);
        if (!old && row.qty) hsLog_(row, row.qty, 'count', '', by, 'ยอดตั้งต้น');
        return { ok: true, item: row };
      });
    }
    case 'hsMove': {   // รับเข้า / เบิกใช้ / นับจริง / เสีย / ผลิตเพิ่ม
      const type = String(p.type || ''), q = num(p.qty);
      if (['in', 'out', 'count', 'waste', 'make'].indexOf(type) < 0) return { error: 'bad type' };
      if (type !== 'count' && !(q > 0)) return { error: 'ใส่จำนวน' };
      if (type === 'count' && q < 0) return { error: 'จำนวนติดลบไม่ได้' };
      return locked_(function () {
        const it = read_('Stock').filter(function (y) { return y.id === p.id; })[0];
        if (!it) return { error: 'ไม่พบรายการนี้' };
        const cur = num(it.qty), delta = type === 'count' ? num(q - cur) : (type === 'in' || type === 'make' ? q : -q);
        const after = num(cur + delta);
        patch_('Stock', [it.id], { qty: after, updatedAt: now });
        hsLog_(it, delta, type, '', by, str(p.note, 200), after);
        return { ok: true, qty: after };
      });
    }
    case 'hsPart': {   // แยกว่าเป็นของส่วนไหน (แอดมินหลัก) · ทีละหลายรายการ
      if (!OWNER) return { error: 'เฉพาะแอดมินหลัก' };
      const part = String(p.part || ''), ids = (Array.isArray(p.ids) ? p.ids : []).slice(0, 500).map(String), tb = p.of === 'buy' ? 'Buy' : 'Stock';   // part ว่าง = ตามหมวด
      if ((part && !hsParts_().some(function (y) { return y.k === part; })) || !ids.length) return { error: 'เลือกส่วนและของก่อน' };
      return locked_(function () { patch_(tb, ids, tb === 'Buy' ? { part: part } : { part: part, updatedAt: now }); return { ok: true }; });
    }
    case 'hsParts': {   // เพิ่ม / เปลี่ยนชื่อ / ลบส่วน (แอดมินหลัก) · ลบแล้วของในส่วนนั้นกลับไป "ยังไม่ได้แยก"
      if (!OWNER) return { error: 'เฉพาะแอดมินหลัก' };
      const inp = Array.isArray(p.parts) ? p.parts : [], seen = {};
      return locked_(function () {
        const old = hsParts_(), out = [];
        for (let i = 0; i < inp.length; i++) {
          const n = str(inp[i] && inp[i].n, 24), k0 = String((inp[i] && inp[i].k) || '');
          if (!n) return { error: 'ใส่ชื่อให้ครบ' };
          if (seen['n' + n.toLowerCase()]) return { error: 'ชื่อซ้ำ: ' + n };
          const k = old.some(function (y) { return y.k === k0; }) && !seen['k' + k0] ? k0 : 'p' + now.toString(36) + i;
          seen['n' + n.toLowerCase()] = seen['k' + k] = 1; out.push({ k: k, n: n });
        }
        if (!out.length || out.length > 12) return { error: 'ต้องมี 1–12 ส่วน' };
        const gone = old.filter(function (y) { return !seen['k' + y.k]; }).map(function (y) { return y.k; });
        const ids = gone.length ? read_('Stock').filter(function (y) { return gone.indexOf(String(y.part || '')) >= 0; }).map(function (y) { return y.id; }) : [];
        if (ids.length) patch_('Stock', ids, { part: '' });
        if (gone.length) {
          const bi = read_('Buy').filter(function (y) { return gone.indexOf(String(y.part || '')) >= 0; }).map(function (y) { return y.id; });
          if (bi.length) patch_('Buy', bi, { part: '' });
          const cs = parse_(settings_().buyCats || '[]');   // หมวดที่ผูกกับส่วนที่ลบ = ยังไม่จับคู่
          if (cs.some(function (c) { return c && gone.indexOf(c.pt) >= 0; })) setSetting_('buyCats', JSON.stringify(cs.map(function (c) { if (c && gone.indexOf(c.pt) >= 0) c.pt = '-'; return c; })));
        }
        setSetting_('parts', JSON.stringify(out));
        return { ok: true, parts: out };
      });
    }
    case 'hsItemDel':
      if (!LEAD) return NO;
      return locked_(function () { patch_('Stock', [p.id], { active: false, menuId: '', updatedAt: now }); return { ok: true }; });
    case 'hsTask': {
      const x = p.task || {}, title = str(x.title, 120);
      if (!title) return { error: 'ใส่ชื่องาน' };
      return locked_(function () {
        sheet_('Tasks').getRange('E:E').setNumberFormat('@');
        const old = x.id ? read_('Tasks').filter(function (y) { return y.id === x.id; })[0] : null;
        if (old && yes_(old.priv) && old.by !== by && !(me && String(old.who) === String(me.staffId)) && !OWNER) return { error: 'ไม่พบงานนี้' };
        if (!LEAD && old && old.by !== by) return { error: 'แก้ได้เฉพาะงานที่ตัวเองสร้าง' };
        if (!LEAD && x.who && !(me && String(x.who) === String(me.staffId))) return { error: 'มอบงานให้คนอื่นได้เฉพาะ PROF. / แอดมิน' };
        upsert_('Tasks', {
          id: old ? old.id : 'tk' + now + Math.floor(Math.random() * 100), title: title, detail: str(x.detail, 1000), who: str(x.who, 40),
          due: str(x.due, 10), status: old ? old.status : 'todo', prio: x.prio ? 1 : '', repeat: ['day', 'week'].indexOf(x.repeat) >= 0 ? x.repeat : '',
          by: old ? old.by : by, createdAt: old ? old.createdAt : now, doneAt: old ? old.doneAt : '', doneBy: old ? old.doneBy : '', sort: old ? old.sort : now,
          check: x.check ? 1 : '', reviewBy: old ? old.reviewBy : '', reviewAt: old ? old.reviewAt : '', reviewNote: old ? old.reviewNote : '',
          mode: x.check && x.mode === 'online' ? 'online' : (x.check ? 'onsite' : ''), files: old ? parse_(old.files) : [], sendNote: old ? old.sendNote : '',
          priv: old && old.by !== by ? old.priv : (x.priv ? 1 : ''), imp: x.imp ? 1 : '', proj: str(x.proj, 60)
        });
        return { ok: true };
      });
    }
    case 'hsClaim': {   // งานกลาง → "ฉันรับ" (PROF. ปล่อยคืนได้ด้วย release)
      return locked_(function () {
        const t = read_('Tasks').filter(function (y) { return y.id === p.id; })[0];
        if (!t) return { error: 'ไม่พบงานนี้' };
        if (p.release) { if (!LEAD && !(me && String(t.who) === String(me.staffId))) return NO; patch_('Tasks', [t.id], { who: '' }); return { ok: true }; }
        if (!me) return { error: 'เข้างานก่อน' };
        if (t.who && String(t.who) !== String(me.staffId)) return { error: 'มีคนรับงานนี้แล้ว' };
        patch_('Tasks', [t.id], { who: me.staffId });
        return { ok: true };
      });
    }
    case 'hsTaskSet': {   // ติ๊กเสร็จ / ย้อนกลับ · งานที่ต้องตรวจ → รอ PROF. ตรวจ · งานทำซ้ำสร้างรอบถัดไป
      let st = ['todo', 'doing', 'done'].indexOf(p.status) >= 0 ? p.status : 'todo';
      return locked_(function () {
        const t = read_('Tasks').filter(function (y) { return y.id === p.id; })[0];
        if (!t) return { error: 'ไม่พบงานนี้' };
        if (!LEAD && t.who && !(me && String(t.who) === String(me.staffId)) && t.by !== by) return { error: 'งานนี้เป็นของคนอื่น' };
        if (st === 'done' && yes_(t.check) && !LEAD) st = 'review';
        if (t.status === 'done' && yes_(t.check) && !LEAD) return { error: 'งานนี้ PROF. ตรวจผ่านแล้ว' };
        const fin = st === 'done' || st === 'review';
        const files = hsFiles_(p.files);
        if (st === 'review' && t.mode === 'online' && !files.length) return { error: 'งานนี้ต้องแนบรูปหรือไฟล์ก่อนส่ง' };
        const f = { status: st, doneAt: fin ? now : '', doneBy: fin ? by : '', reviewBy: st === 'done' && yes_(t.check) ? by : '', reviewAt: st === 'done' && yes_(t.check) ? now : '' };
        if (fin) { f.files = files; f.sendNote = str(p.note, 500); }
        if (fin && !t.who && me) f.who = me.staffId;   // งานกลาง: คนที่ทำเสร็จเป็นเจ้าของงานรอบนี้ (รอบถัดไปยังเป็นงานกลาง)
        patch_('Tasks', [t.id], f);
        if (st === 'done' && t.status !== 'done') hsRepeat_(t, ac);
        return { ok: true, status: st };
      });
    }
    case 'hsUpload': {   // แนบรูป/ไฟล์ส่งงาน → เก็บใน Google Drive โฟลเดอร์ "LAB HOUSE งานส่ง" (ในชีตเก็บแค่รหัสไฟล์)
      const b64 = String(p.data || '');
      if (!b64) return { error: 'ไม่มีไฟล์' };
      if (b64.length > 14e6) return { error: 'ไฟล์ใหญ่เกิน 10 MB' };
      const name = str(p.name, 80) || ('file-' + now), mime = str(p.mime, 80) || 'application/octet-stream';
      const file = houseFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(b64), mime, by + ' ' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HHmm') + ' ' + name));
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return { ok: true, file: { id: file.getId(), name: name, mime: mime, size: file.getSize() } };
    }
    case 'hsReview': {   // PROF. ตรวจงาน: ผ่าน / ตีกลับพร้อมเหตุผล
      if (!LEAD) return { error: 'เฉพาะ PROF. / เจ้าของ' };
      return locked_(function () {
        const t = read_('Tasks').filter(function (y) { return y.id === p.id; })[0];
        if (!t) return { error: 'ไม่พบงานนี้' };
        if (p.ok) {
          patch_('Tasks', [t.id], { status: 'done', doneAt: Number(t.doneAt) || now, reviewBy: by, reviewAt: now, reviewNote: str(p.note, 300) });
          if (t.status !== 'done') hsRepeat_(t, ac);
        } else patch_('Tasks', [t.id], { status: 'todo', doneAt: '', doneBy: '', reviewBy: by, reviewAt: now, reviewNote: str(p.note, 300) || 'ตีกลับ' });
        return { ok: true };
      });
    }
    case 'hsStaff': {   // แอดมินหลัก เพิ่ม / แก้ทีม: ชื่อ PIN ตำแหน่ง (owner / lead / ทีมงาน) โหมดง่าย ไม่นับเวลางาน เปิด/ปิดใช้
      if (!OWNER) return NO;
      const x = p.staff || {}, name = str(x.name, 40), pin = String(x.pin || '').trim();
      if (!name) return { error: 'ใส่ชื่อ' };
      if (pin && !/^\d{4}$/.test(pin)) return { error: 'PIN ต้องเป็นตัวเลข 4 หลัก' };
      return locked_(function () {
        const sh = sheet_('Staff'); sh.getRange('C:C').setNumberFormat('@');
        const all = read_('Staff'), old = x.id ? all.filter(function (y) { return y.id === x.id; })[0] : null;
        if (!old && !pin) return { error: 'ตั้ง PIN ให้คนใหม่ด้วย' };
        if (pin && all.some(function (y) { return String(y.pin) === pin && y.id !== (old && old.id); })) return { error: 'PIN นี้มีคนใช้แล้ว' };
        const ss = settings_();
        if (pin && (pin === String(ss.pin || '') || pin === String(ss.adminPin || ''))) return { error: 'PIN ซ้ำกับ PIN ร้าน/ผู้ดูแล ใช้เลขอื่น' };
        const row = { id: old ? old.id : 'st' + now, name: name, pin: pin || String(old.pin), active: x.active !== false, sort: old ? old.sort : now,
          role: x.role === 'lead' || x.role === 'owner' ? x.role : '', simple: x.simple ? 1 : '', noTime: x.noTime ? 1 : '',
          pinTmp: pin && (!old || pin !== String(old.pin)) ? 1 : (old ? old.pinTmp : ''),
          payType: ['day', 'month'].indexOf(x.payType) >= 0 ? x.payType : '', payRate: Number(x.payRate) > 0 ? Number(x.payRate) : '', otRate: Number(x.otRate) > 0 ? Number(x.otRate) : '' };   // ค่าแรง (เห็นเฉพาะแอดมิน + เจ้าตัว) · แอดมินตั้ง PIN ให้ → ให้คนนั้นตั้ง PIN ของตัวเองตอนเข้าครั้งแรก
        if (old && old.role === 'owner' && row.role !== 'owner' && !read_('Staff').some(function (y) { return y.id !== old.id && y.role === 'owner' && yes_(y.active); })) return { error: 'ต้องมีแอดมินหลักอย่างน้อย 1 คน' };
        upsert_('Staff', row);
        if (!row.active || (old && pin && pin !== String(old.pin))) {   // ปิดใช้ / เปลี่ยน PIN = เด้งออกทุกเครื่อง
          const ids = read_('Attendance').filter(function (r) { return r.staffId === row.id && r.tok; }).map(function (r) { return r.id; });
          if (ids.length) patch_('Attendance', ids, row.active ? { tok: '' } : { tok: '', outAt: now });
        }
        return { ok: true };
      });
    }
    case 'hsImport': {   // ดึงสินค้าจากแอปร้านเข้า STOCK ทีละหลายรายการ (ผูกให้เลย ยอดเริ่ม 0 แล้วค่อยกดนับจริง)
      const list = (Array.isArray(p.items) ? p.items : []).slice(0, 80);
      if (!list.length) return { error: 'เลือกสินค้าก่อน' };
      return locked_(function () {
        const have = read_('Stock').filter(function (y) { return yes_(y.active === '' ? true : y.active) && y.menuId; }).map(function (y) { return y.menuId + '|' + (y.opt || ''); });
        const sh = sheet_('Stock'), rows = [];
        list.forEach(function (x, i) {
          const menuId = str(x.menuId, 40), opt = str(x.opt, 40);
          if (!menuId || have.indexOf(menuId + '|' + opt) >= 0) return;
          have.push(menuId + '|' + opt);
          const row = { id: 'sk' + now + i, kind: 'prod', name: str(x.name, 80) || menuId, unit: str(x.unit, 20) || 'ชิ้น', qty: 0, min: 0, cat: str(x.cat, 40), menuId: menuId, opt: opt,
            cost: '', note: '', active: true, sort: now + i, syncAt: now, updatedAt: now, locs: [], locNote: '' };
          rows.push(TABLES.Stock.map(function (c) { return toCell_(c, row[c]); }));
        });
        if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, TABLES.Stock.length).setValues(rows);
        return { ok: true, n: rows.length };
      });
    }
    case 'hsBuy': {   // เพิ่ม / แก้ของต้องซื้อ (ทุกคน)
      const x = p.item || {}, name = str(x.name, 80);
      if (!name) return { error: 'ใส่ชื่อของ' };
      return locked_(function () {
        const old = x.id ? read_('Buy').filter(function (y) { return y.id === x.id; })[0] : null;
        upsert_('Buy', { id: old ? old.id : 'by' + now + Math.floor(Math.random() * 100), name: name, qty: x.qty === '' || x.qty == null ? '' : num(x.qty), unit: str(x.unit, 20),
          note: str(x.note, 200), itemId: str(x.itemId, 40), kind: ['raw', 'prod', 'tool', 'other'].indexOf(x.kind) >= 0 ? x.kind : 'other', urgent: x.urgent ? 1 : '',
          status: old ? old.status : 'need', by: old ? old.by : by, at: old ? old.at : now, doneBy: old ? old.doneBy : '', doneAt: old ? old.doneAt : '',
          photo: x.photo === undefined ? (old ? old.photo || '' : '') : str(x.photo, 200),
          cat: x.cat === undefined ? (old ? old.cat || '' : '') : str(x.cat, 40),
          gotBy: old ? old.gotBy || '' : '', gotAt: old ? old.gotAt || '' : '', price: old ? old.price : '', shop: old ? old.shop || '' : '', bill: old ? old.bill || '' : '', billId: old ? old.billId || '' : '', part: old ? old.part || '' : '' });
        return { ok: true };
      });
    }
    case 'hsBuySet': {   // ติ๊กซื้อแล้ว (รับเข้าสต๊อกได้ถ้าผูกไว้) / ย้อนกลับ
      return locked_(function () {
        const b = read_('Buy').filter(function (y) { return y.id === p.id; })[0];
        if (!b) return { error: 'ไม่พบรายการนี้' };
        if (p.status === 'got') {   // ซื้อแล้ว รอของถึง (ยังไม่เข้ารอเก็บ)
          const f = { status: 'got', gotBy: b.status === 'got' ? b.gotBy : by, gotAt: b.status === 'got' ? b.gotAt : now };
          if (p.price !== undefined) f.price = p.price === '' || p.price == null ? '' : num(p.price);
          if (p.shop !== undefined) f.shop = str(p.shop, 60);
          if (p.bill !== undefined) f.bill = str(p.bill, 200);
          if (p.qty !== undefined && p.qty !== '') f.qty = num(p.qty);
          patch_('Buy', [b.id], f); return { ok: true };
        }
        if (p.status === 'need' && b.status === 'got') { patch_('Buy', [b.id], { status: 'need', gotBy: '', gotAt: '' }); return { ok: true }; }
        const got = p.status === 'bought';
        const f2 = { status: got ? 'bought' : 'need', doneBy: got ? by : '', doneAt: got ? now : '' };
        if (got && num(p.recv) > 0) f2.qty = num(p.recv);
        if (got && p.photo) f2.photo = str(p.photo, 200);
        patch_('Buy', [b.id], f2);
        // ซื้อแล้ว → ไปกองที่ "รอเก็บ" ก่อน (ยังไม่บวกสต๊อกจนกว่าจะเก็บเข้าที่) · ย้อนกลับ → ลบออกจากรอเก็บถ้ายังไม่ได้เก็บ
        const wait = read_('Inbox').filter(function (y) { return y.buyId === b.id && y.status === 'wait'; });
        if (got && !wait.length) {
          const q = num(p.recv) > 0 ? num(p.recv) : (b.qty === '' ? '' : num(b.qty));
          upsert_('Inbox', { id: 'in' + now + Math.floor(Math.random() * 100), name: b.name, qty: q, unit: b.unit, src: 'buy', itemId: b.itemId, kind: b.kind, photo: b.photo || '',
            note: b.note, buyId: b.id, by: by, at: now, status: 'wait', doneBy: '', doneAt: '', place: '' });
        }
        if (!got) wait.forEach(function (y) { remove_('Inbox', y.id); });
        return { ok: true };
      });
    }
    case 'hsBuyBill': {   // แก้ราคา / ร้าน / บิล ทีหลัง
      return locked_(function () {
        const b = read_('Buy').filter(function (y) { return y.id === p.id; })[0];
        if (!b) return { error: 'ไม่พบรายการนี้' };
        const f = { price: p.price === '' || p.price == null ? '' : num(p.price), shop: str(p.shop, 60), bill: str(p.bill, 200) };
        if (p.qty !== undefined && p.qty !== '') f.qty = num(p.qty);
        patch_('Buy', [b.id], f); return { ok: true };
      });
    }
    case 'hsBuyMany': {   // ติ๊กซื้อแล้วหลายรายการ + ราคา / บิล
      const items = (Array.isArray(p.items) ? p.items : []).slice(0, 200);
      return locked_(function () {
        const all = read_('Buy');
        items.forEach(function (x) {
          const b = all.filter(function (y) { return y.id === x.id; })[0];
          if (!b || b.status === 'bought') return;
          patch_('Buy', [b.id], { status: 'got', gotBy: b.status === 'got' ? b.gotBy : by, gotAt: b.status === 'got' ? b.gotAt : now,
            price: x.price === '' || x.price == null ? '' : num(x.price), shop: str(x.shop, 60), bill: str(x.bill, 200), billId: str(x.billId, 40) });
        });
        return { ok: true };
      });
    }
    case 'hsBuySendMany': {   // ส่งของที่ซื้อแล้วเข้ารอเก็บทีเดียว
      const ids = (Array.isArray(p.ids) ? p.ids : []).slice(0, 200);
      return locked_(function () {
        const all = read_('Buy'), wait = read_('Inbox');
        ids.forEach(function (id, i) {
          const b = all.filter(function (y) { return y.id === id; })[0];
          if (!b || b.status === 'bought') return;
          patch_('Buy', [b.id], { status: 'bought', doneBy: by, doneAt: now });
          if (!wait.some(function (y) { return y.buyId === b.id && y.status === 'wait'; }))
            upsert_('Inbox', { id: 'in' + now + i + Math.floor(Math.random() * 100), name: b.name, qty: b.qty, unit: b.unit, src: 'buy', itemId: b.itemId, kind: b.kind, photo: b.photo || '',
              note: b.note, buyId: b.id, by: by, at: now, status: 'wait', doneBy: '', doneAt: '', place: '' });
        });
        return { ok: true };
      });
    }
    case 'hsPack': {   // จำขนาดแพ็ค เช่น ไข่ 1 แผง = 30 ฟอง (ทุกคน) · pack {u, z:[{p,n}], skip}
      const nm = str(p.name, 80).toLowerCase(), k = p.pack || {}, u = str(k.u, 12);
      if (!nm || nm.slice(0, 2) === '__') return { error: 'ไม่รู้ชื่อของ' };
      const z = (Array.isArray(k.z) ? k.z : []).slice(0, 8).map(function (x) { return { p: str(x && x.p, 12), n: num(x && x.n) }; }).filter(function (x) { return x.p && x.n > 0 && x.n < 100000; });
      return locked_(function () {
        const was = parse_(settings_().packs || '{}'), all = Array.isArray(was) ? {} : was;
        all[nm] = { u: u, z: z, skip: k.skip ? 1 : 0 };
        setSetting_('packs', JSON.stringify(all));
        return { ok: true };
      });
    }
    case 'hsBuyCats': {   // หมวดของสั่ง [{n, ic}] (PROF.+)
      if (!LEAD) return NO;
      const cats = (Array.isArray(p.cats) ? p.cats : []).slice(0, 30).map(function (c) { return { n: str(c && c.n, 40), ic: str(c && c.ic, 12) || 'tag', pt: c && c.pt === undefined ? undefined : str(c && c.pt, 24) }; }).filter(function (c) { return c.n; });
      const cat0 = parse_(settings_().buyCats || '[]');
      const ren = p.ren && typeof p.ren === 'object' ? p.ren : {}, old = (Array.isArray(p.old) ? p.old : []).map(function (x) { return String(x); });
      const dflt = function (k) { const d = k === 'raw' ? 'วัตถุดิบผลิตสินค้า' : 'ของใช้ทั่วไป'; return old.indexOf(d) >= 0 ? d : ''; };
      return locked_(function () {
        const okp = hsParts_().map(function (y) { return y.k; });
        cats.forEach(function (c) {   // แอปรุ่นเก่าไม่ส่ง pt มา = คงค่าเดิมของหมวดนั้น
          if (c.pt === undefined) { const was = cat0.filter(function (o) { return o && (o.n === c.n || (p.ren && p.ren[o.n] === c.n)); })[0]; c.pt = was && was.pt || ''; }
          if (c.pt !== '-' && okp.indexOf(c.pt) < 0) c.pt = '';
        });
        setSetting_('buyCats', JSON.stringify(cats));
        const stk = Object.keys(ren).length ? read_('Stock') : [];   // อ่านก่อนแก้ สลับชื่อ 2 หมวดได้ถูก
        if (Object.keys(ren).length) {   // แก้ชื่อหมวด → ย้ายของในหมวดเดิม (รวมที่ยังไม่มีหมวด แต่ได้หมวดเริ่มต้นตามประเภท) ไปชื่อใหม่
          read_('Buy').forEach(function (b) { const c = b.cat ? (old.indexOf(b.cat) >= 0 ? b.cat : '') : dflt(b.kind); if (ren[c]) patch_('Buy', [b.id], { cat: str(ren[c], 40) }); });
          read_('BuyFav').forEach(function (f) { if (ren[f.cat]) patch_('BuyFav', [f.id], { cat: str(ren[f.cat], 40) }); });
          Object.keys(ren).forEach(function (c) {   // ของใน SUPPLY ใช้หมวดชุดเดียวกัน
            const ids = stk.filter(function (y) { return c && y.cat === c; }).map(function (y) { return y.id; });
            if (ids.length) patch_('Stock', ids, { cat: str(ren[c], 40) });
          });
        }
        return { ok: true };
      });
    }
    case 'hsFav': {   // ของประจำ เพิ่ม / แก้
      const x = p.fav || {}, name = str(x.name, 80);
      if (!name) return { error: 'ใส่ชื่อของ' };
      return locked_(function () {
        const old = x.id ? read_('BuyFav').filter(function (y) { return y.id === x.id; })[0] : null;
        upsert_('BuyFav', { id: old ? old.id : 'bf' + now + Math.floor(Math.random() * 100), name: name, qty: x.qty === '' || x.qty == null ? '' : num(x.qty), unit: str(x.unit, 20),
          cat: str(x.cat, 40), note: str(x.note, 200), photo: str(x.photo, 200), itemId: str(x.itemId, 40), by: old ? old.by : by, at: old ? old.at : now });
        return { ok: true };
      });
    }
    case 'hsFavDel':
      return locked_(function () { remove_('BuyFav', String(p.id || '')); return { ok: true }; });
    case 'hsIn': {   // ของเข้า (จากสวน / อื่นๆ) → รอเก็บ · ทุกคนเพิ่มได้
      const x = p.item || {}, name = str(x.name, 80);
      if (!name) return { error: 'ใส่ชื่อของ' };
      return locked_(function () {
        const old = x.id ? read_('Inbox').filter(function (y) { return y.id === x.id; })[0] : null;
        upsert_('Inbox', { id: old ? old.id : 'in' + now + Math.floor(Math.random() * 100), name: name, qty: x.qty === '' || x.qty == null ? '' : num(x.qty), unit: str(x.unit, 20),
          src: ['buy', 'garden', 'other'].indexOf(x.src) >= 0 ? x.src : 'other', itemId: str(x.itemId, 40), kind: ['raw', 'prod', 'tool', 'other'].indexOf(x.kind) >= 0 ? x.kind : 'other',
          photo: str(x.photo, 200), note: str(x.note, 200), buyId: old ? old.buyId : '', by: old ? old.by : by, at: old ? old.at : now, status: 'wait', doneBy: '', doneAt: '', place: '' });
        return { ok: true };
      });
    }
    case 'hsInStore': {   // เก็บเข้าที่: บวกเข้าสต๊อก (หรือสร้างรายการใหม่) + จดที่เก็บ
      return locked_(function () {
        const r = read_('Inbox').filter(function (y) { return y.id === p.id; })[0];
        if (!r) return { error: 'ไม่พบรายการนี้' };
        if (r.status === 'stored') return { ok: true };
        const place = str(p.place, 40), q = num(p.qty);
        let it = p.itemId ? read_('Stock').filter(function (y) { return y.id === p.itemId; })[0] : null;
        if (!it && p.newItem) {
          const n = p.newItem, kind = ['raw', 'prod', 'tool'].indexOf(n.kind) >= 0 ? n.kind : 'raw';
          it = { id: 'sk' + now + Math.floor(Math.random() * 100), kind: kind, name: str(n.name, 80) || r.name, unit: str(n.unit, 20) || r.unit || 'ชิ้น', qty: 0, min: 0, cat: str(n.cat, 40),
            menuId: '', opt: '', cost: '', note: '', active: true, sort: now, syncAt: '', updatedAt: now, locs: [], locNote: '', photo: r.photo || '' };
          upsert_('Stock', it);
        }
        if (it) {
          const locs = Array.isArray(it.locs) ? it.locs : parse_(it.locs) || [];
          if (place && locs.indexOf(place) < 0) locs.push(place);
          const after = num((Number(it.qty) || 0) + q);
          patch_('Stock', [it.id], { qty: after, updatedAt: now, locs: locs, photo: it.photo || r.photo || '' });
          if (q) hsLog_(it, q, 'in', '', by, 'เก็บจากของรอเก็บ' + (r.src === 'garden' ? ' · จากสวน' : r.src === 'buy' ? ' · ซื้อมา' : ''), after);
        }
        patch_('Inbox', [r.id], { status: 'stored', doneBy: by, doneAt: now, place: place, itemId: it ? it.id : '' });
        return { ok: true };
      });
    }
    case 'hsInDel':
      return locked_(function () { remove_('Inbox', str(p.id, 40)); return { ok: true }; });
    case 'hsBuyDel':
      return locked_(function () {
        const b = read_('Buy').filter(function (y) { return y.id === p.id; })[0];
        if (!b) return { ok: true };
        if (!LEAD && b.by !== by) return { error: 'ลบได้เฉพาะที่ตัวเองเพิ่ม' };
        remove_('Buy', b.id); return { ok: true };
      });
    case 'hsIdle': {   // แอดมินหลักตั้งชั่วโมงที่ไม่ได้ใช้งานแล้วออกให้อัตโนมัติ
      if (!OWNER) return NO;
      return locked_(function () { setSetting_('attIdle', Math.min(24, Math.max(0, Math.round(Number(p.hours) || 0)))); return { ok: true }; });
    }
    case 'hsStart': {   // เข้าแอปนอกร้านไว้ · ถึงร้านแล้วกดเริ่มงาน (เช็กตำแหน่งอีกครั้ง)
      if (!me) return { error: 'clock' };
      if (me.flag !== 'off') return { ok: true };
      const g = geo_(p, ac);
      if (g.dist === '' && !viewOf_(me.note)) return { error: 'ไม่ทราบตำแหน่ง · เปิดให้แอปใช้ตำแหน่งแล้วลองใหม่' };
      if (g.dist !== '' && isFar_(g, ac)) return { error: 'ยังอยู่นอกพื้นที่ทำงาน (ห่าง ' + (g.dist >= 1000 ? (g.dist / 1000).toFixed(1) + ' กม.' : g.dist + ' ม.') + ')' };
      const f = { inAt: Date.now(), inLat: g.lat, inLng: g.lng, inDist: g.dist, flag: '', note: viewOf_(me.note) ? 'กลับมาทำงานหลังเลิกงาน (OT)' : '' };
      locked_(function () { patch_('Attendance', [me.id], f); });
      return { ok: true };
    }
    case 'hsAttAdd': {   // แอดมินหลัก เพิ่มวันทำงานย้อนหลัง (ก่อนใช้ระบบ) · หลายวันพร้อมกัน · เวลาเข้า–ออกเดียวกัน
      if (!OWNER) return NO;
      const st = read_('Staff').filter(function (y) { return y.id === String(p.staffId || ''); })[0];
      if (!st) return { error: 'ไม่พบชื่อนี้' };
      const days = (Array.isArray(p.days) ? p.days : []).map(String).filter(function (d) { return /^\d{4}-\d{2}-\d{2}$/.test(d); }).slice(0, 62);
      const hm = function (v) { const m = /^(\d{1,2}):(\d{2})$/.exec(String(v || '')); return m ? Number(m[1]) * 60 + Number(m[2]) : -1; };
      const a1 = hm(p.inTime), a2 = hm(p.outTime);
      if (!days.length) return { error: 'เลือกวันก่อน' };
      if (a1 < 0 || a2 < 0 || a2 <= a1) return { error: 'เวลาเข้า–ออกไม่ถูกต้อง' };
      const today = bizDay_(now, attCfg_(settings_()));
      return locked_(function () {
        const have = {}; read_('Attendance').forEach(function (r) { if (r.staffId === st.id) have[dayStr_(r.day)] = 1; });
        let n = 0;
        days.forEach(function (d, i) {
          if (d > today || have[d]) return;
          const base = new Date(d + 'T00:00:00+07:00').getTime();
          upsert_('Attendance', { id: 'at' + now + i, staffId: st.id, name: st.name, day: d, inAt: base + a1 * 60000, outAt: base + a2 * 60000, inDist: '', flag: 'added', tok: '', note: str(p.note, 120) || ('เพิ่มย้อนหลังโดย ' + by), seenAt: '' });
          n++;
        });
        return { ok: true, added: n };
      });
    }
    case 'hsAttEdit': {   // แอดมินหลัก แก้เวลาเข้า–ออกของวันที่บันทึกไปแล้ว (เก็บเวลาเดิมไว้ใน note)
      if (!OWNER) return NO;
      const hm = function (v) { const m = /^(\d{1,2}):(\d{2})$/.exec(String(v || '')); return m ? Number(m[1]) * 60 + Number(m[2]) : -1; };
      const a1 = hm(p.inTime), a2 = p.outTime ? hm(p.outTime) : null;
      if (a1 < 0 || (a2 !== null && (a2 < 0 || a2 <= a1))) return { error: 'เวลาเข้า–ออกไม่ถูกต้อง' };
      return locked_(function () {
        const r = read_('Attendance').filter(function (y) { return y.id === p.id; })[0];
        if (!r) return { error: 'ไม่พบรายการนี้' };
        const base = new Date(dayStr_(r.day) + 'T00:00:00+07:00').getTime(), fmt = function (t) { return t ? Utilities.formatDate(new Date(Number(t)), 'Asia/Bangkok', 'HH:mm') : '…'; };
        const was = 'เดิม ' + fmt(r.inAt) + '–' + fmt(r.outAt);
        const f = { inAt: base + a1 * 60000, flag: r.flag === 'added' ? 'added' : 'edited',
          note: (str(p.note, 80) || 'แก้โดย ' + by) + ' · ' + (String(r.note || '').indexOf('เดิม ') >= 0 ? String(r.note).replace(/^.*?(เดิม [^·]*).*$/, '$1') : was) };
        if (a2 !== null) { f.outAt = base + a2 * 60000; f.tok = ''; }
        patch_('Attendance', [r.id], f);
        return { ok: true };
      });
    }
    case 'hsAttDel': {   // แอดมินหลัก ลบวันทำงาน (เช่น ระบบบันทึกผิด ไม่ได้มาจริง)
      if (!OWNER) return NO;
      return locked_(function () {
        const r = read_('Attendance').filter(function (y) { return y.id === p.id; })[0];
        if (!r) return { ok: true };
        remove_('Attendance', r.id); return { ok: true };
      });
    }
    case 'hsMyPin': {   // ทุกคนเปลี่ยน PIN ของตัวเองได้ (ต้องใส่ PIN เดิม)
      if (!meRow) return { error: 'ต้องเข้าระบบด้วยชื่อตัวเองก่อน' };
      const np = String(p.newPin || '').trim();
      if (String(meRow.pin) !== String(p.oldPin || '')) return { error: 'PIN เดิมไม่ถูกต้อง' };
      if (!/^\d{4}$/.test(np)) return { error: 'PIN ใหม่ต้องเป็นตัวเลข 4 หลัก' };
      const ss = settings_();
      if (np === String(ss.pin || '') || np === String(ss.adminPin || '') || read_('Staff').some(function (y) { return y.id !== meRow.id && String(y.pin) === np; })) return { error: 'PIN นี้ใช้ไม่ได้ ลองเลขอื่น' };
      return locked_(function () { patch_('Staff', [meRow.id], { pin: np, pinTmp: '' }); return { ok: true }; });
    }
    case 'hsShopItem': {   // เพิ่มสินค้าใหม่เข้าแอปร้าน (Store) จาก LAB/HOUSE แล้วผูกกับสต๊อก
      if (!LEAD) return { error: 'เฉพาะแอดมินหลัก / PROF.' };
      const name = str(p.name, 80), price = Number(p.price) || 0;
      if (!name || !(price > 0)) return { error: 'ใส่ชื่อและราคาขาย' };
      return locked_(function () {
        const id = 'm' + now;
        upsert_('Menu', { id: id, name: name, price: price, cat: 'store', desc: '', img: '', active: true, sort: now, nameEn: '', descEn: '', brand: str(p.brand, 60), opts: '' });
        return { ok: true, id: id };
      });
    }
    case 'hsPlace': {
      const x = p.place || {}, name = str(x.name, 60), kind = ['area', 'spot', 'box'].indexOf(x.kind) >= 0 ? x.kind : 'box';
      if (!name) return { error: 'ใส่ชื่อที่เก็บ' };
      return locked_(function () {
        const sh = sheet_('Places'); sh.getRange('A:B').setNumberFormat('@'); sh.getRange('E:E').setNumberFormat('@');
        const all = read_('Places'), old = x.id ? all.filter(function (y) { return y.id === x.id; })[0] : null;
        const code = str(x.code, 20).toUpperCase();
        if (code && all.some(function (y) { return String(y.code).toUpperCase() === code && y.id !== (old && old.id); })) return { error: 'รหัส ' + code + ' ใช้แล้ว' };
        const row = { id: old ? old.id : 'pl' + now + Math.floor(Math.random() * 100), code: code, name: name, kind: kind, parent: str(x.parent, 40), note: str(x.note, 200), sort: old ? old.sort : now };
        if (row.parent === row.id) row.parent = '';
        upsert_('Places', row);
        return { ok: true, place: row };
      });
    }
    case 'hsPlaceDel': {
      if (!LEAD) return { error: 'เฉพาะ PROF. / เจ้าของ' };
      return locked_(function () {
        if (read_('Places').some(function (y) { return y.parent === p.id; })) return { error: 'ย้ายหรือลบที่เก็บย่อยข้างในก่อน' };
        const used = read_('Stock').filter(function (y) { return yes_(y.active === '' ? true : y.active) && parse_(y.locs).indexOf(p.id) >= 0; });
        if (used.length) return { error: 'ยังมีของ ' + used.length + ' รายการเก็บที่นี่' };
        remove_('Places', p.id); return { ok: true };
      });
    }
    case 'hsTaskDel':
      return locked_(function () {
        const t = read_('Tasks').filter(function (y) { return y.id === p.id; })[0];
        if (!t) return { ok: true };
        if (!LEAD && t.by !== by) return { error: 'ลบได้เฉพาะงานที่ตัวเองสร้าง' };
        remove_('Tasks', t.id); return { ok: true };
      });
    case 'hsNote': {
      const x = p.note || {}, title = str(x.title, 120), kind = ['recipe', 'trial', 'info', 'msg'].indexOf(x.kind) >= 0 ? x.kind : 'info';
      if (!title) return { error: 'ใส่หัวข้อ' };
      const items = (Array.isArray(x.items) ? x.items : []).slice(0, 40).map(function (i) {
        return { rawId: str(i.rawId, 40), name: str(i.name, 80), qty: num(i.qty), unit: str(i.unit, 20) };
      }).filter(function (i) { return i.name || i.rawId; });
      return locked_(function () {
        const old = x.id ? read_('Notes').filter(function (y) { return y.id === x.id; })[0] : null;
        if (old && old.kind === 'msg' && !OWNER && old.by !== by) return NO;   // ข้อความแจ้งแอดมิน: แก้ได้แค่คนส่ง / แอดมินหลัก
        const menuId = kind === 'recipe' ? str(x.menuId, 40) : '';
        upsert_('Notes', {
          id: old ? old.id : 'nt' + now + Math.floor(Math.random() * 100), kind: kind, title: title, body: str(x.body, 20000), tags: str(x.tags, 200),
          items: items, menuId: menuId, yield: str(x.yield, 60), by: old ? old.by : by, createdAt: old ? old.createdAt : now, updatedAt: now,
          pin: x.pin ? 1 : '', syncAt: old && old.menuId === menuId ? old.syncAt : (menuId ? now : ''),
          read: kind === 'msg' && OWNER && x.read ? (old && old.read ? old.read : now) : (old ? old.read : '')   // แอดมินกด "รับทราบ"
        });
        return { ok: true };
      });
    }
    case 'hsNoteDel':
      return locked_(function () {
        const n = read_('Notes').filter(function (y) { return y.id === p.id; })[0];
        if (!n) return { ok: true };
        if (!A && n.by !== by) return { error: 'ลบได้เฉพาะบันทึกที่ตัวเองเขียน' };
        remove_('Notes', n.id); return { ok: true };
      });
    default: return { error: 'unknown action' };
  }
}

function hsFiles_(v) {
  return (Array.isArray(v) ? v : []).slice(0, 12).map(function (f) {
    return { id: String(f.id || '').slice(0, 80), name: String(f.name || '').slice(0, 80), mime: String(f.mime || '').slice(0, 80) };
  }).filter(function (f) { return f.id; });
}
function slipFolder_() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('slipFolderId');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('สลิปโอน');
  props.setProperty('slipFolderId', f.getId());
  return f;
}
function houseFolder_() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('houseFolderId');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('LAB HOUSE งานส่ง');
  props.setProperty('houseFolderId', f.getId());
  return f;
}
function hsRepeat_(t, ac) {
  if (!t.repeat) return;
  const now = Date.now(), today = bizDay_(now, ac), step = t.repeat === 'week' ? 7 : 1;
  let next = addDays_((t.due ? dayStr_(t.due) : '') || today, step);
  while (next <= today) next = addDays_(next, step);
  upsert_('Tasks', { id: 'tk' + now + 'r', title: t.title, detail: t.detail, who: t.who, due: next, status: 'todo', prio: t.prio, repeat: t.repeat, by: t.by,
    createdAt: now, doneAt: '', doneBy: '', sort: now, check: t.check, reviewBy: '', reviewAt: '', reviewNote: '', mode: t.mode, files: [], sendNote: '', priv: t.priv, imp: t.imp, proj: t.proj || '' });
}
function hsLog_(it, delta, type, ref, by, note, after) {
  const sh = sheet_('StockLog');
  if (sh.getLastRow() < 2) sh.getRange('A:C').setNumberFormat('@');
  upsert_('StockLog', { id: 'lg' + Date.now() + Math.floor(Math.random() * 1e4), itemId: it.id, name: it.name, kind: it.kind,
    delta: delta, after: after == null ? Number(it.qty) || 0 : after, type: type, ref: ref || '', by: by, at: Date.now(), note: note || '' });
}

// ตัดสต๊อกตามยอดขายจากแอปร้าน (เรียกตอน hsLoad ภายใน lock)
function hsSync_() {
  const stock = read_('Stock').filter(function (x) { return yes_(x.active === '' ? true : x.active); });
  const prods = stock.filter(function (x) { return x.kind === 'prod' && x.menuId; });
  const recipes = read_('Notes').filter(function (n) { return n.kind === 'recipe' && n.menuId; });
  if (!prods.length && !recipes.length) return;
  const ts = function (o) { const v = o.createdAt; return typeof v === 'number' ? v : new Date(v).getTime() || 0; };
  const orders = read_('Orders').filter(function (o) { return o.itemId && o.cat !== 'ship'; });
  const byId = {}; stock.forEach(function (x) { byId[x.id] = x; });
  const pick = function (menuId, opt, since) {
    let q = 0, last = since, n = 0;
    orders.forEach(function (o) {
      const t = ts(o);
      if (String(o.itemId) !== String(menuId) || t <= since) return;
      if (opt && String(o.opt || '') !== String(opt)) return;
      q += Number(o.qty) || 1; n++; if (t > last) last = t;
    });
    return { q: q, last: last, n: n };
  };
  prods.forEach(function (x) {
    const r = pick(x.menuId, x.opt, Number(x.syncAt) || 0);
    if (!r.n) return;
    const after = Math.round(((Number(x.qty) || 0) - r.q) * 1000) / 1000;
    patch_('Stock', [x.id], { qty: after, syncAt: r.last, updatedAt: Date.now() });
    x.qty = after;
    hsLog_(x, -r.q, 'sale', r.n + ' ออเดอร์', 'LAB/STORE', '', after);
  });
  recipes.forEach(function (n) {
    const r = pick(n.menuId, '', Number(n.syncAt) || 0);
    if (!r.n) return;
    parse_(n.items).forEach(function (i) {
      const x = byId[i.rawId]; if (!x || !(Number(i.qty) > 0)) return;
      const use = Math.round(Number(i.qty) * r.q * 1000) / 1000;
      const after = Math.round(((Number(x.qty) || 0) - use) * 1000) / 1000;
      patch_('Stock', [x.id], { qty: after, updatedAt: Date.now() });
      x.qty = after;
      hsLog_(x, -use, 'use', r.q + ' × ' + n.title, 'LAB/STORE', '', after);
    });
    patch_('Notes', [n.id], { syncAt: r.last });
  });
}


/* =====================================================================
 * Google bridge: ระบบใหม่บน Cloudflare (oldlab.co/api) เรียกมาที่นี่เฉพาะงานที่ต้องใช้ Google
 * (อัปโหลดรูป/ไฟล์ขึ้น Drive · ส่งอีเมล · ปฏิทิน Oldlab Workshop) + ส่งออกข้อมูลตอนย้ายระบบ
 * ===================================================================== */
function bridge_(p) {
  const props = PropertiesService.getScriptProperties();
  const s = settings_();
  const isAdmin = !!s.adminPin && String(p.admin || '') === String(s.adminPin);
  // ส่งออกข้อมูลทั้งหมด + ตั้งรหัสเชื่อม: ต้องใช้ PIN ผู้ดูแล (กดจากแอปในเครื่องแอดมิน)
  if (p.op === 'dump') {
    if (!isAdmin) return { error: 'pin' };
    const ss = SpreadsheetApp.getActive(), out = {};
    Object.keys(TABLES).concat(['Settings']).forEach(function (n) {
      const sh = ss.getSheetByName(n); if (!sh) return;
      out[n] = sh.getDataRange().getValues().map(function (r) { return r.map(function (v) { return v instanceof Date ? { $d: v.getTime() } : v; }); });
    });
    return { ok: true, sheets: out };
  }
  if (p.op === 'setKey') {
    if (!isAdmin || !/^[a-f0-9]{40,}$/.test(String(p.newKey || ''))) return { error: 'pin' };
    props.setProperty('bridgeKey', String(p.newKey));
    if (p.movedTo) setSetting_('movedTo', String(p.movedTo));
    return { ok: true };
  }
  if (p.op === 'unmove' || p.op === 'restore') {   // ถอยกลับมาใช้ระบบเดิม (restore = เขียนข้อมูลจากระบบใหม่กลับลงชีตก่อน)
    if (!isAdmin) return { error: 'pin' };
    if (p.op === 'restore') {
      const ss = SpreadsheetApp.getActive(), sheets = p.sheets || {};
      Object.keys(sheets).forEach(function (n) {
        if (!TABLES[n] && n !== 'Settings') return;
        const v = sheets[n]; if (!v || !v.length) return;
        const w = v.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
        const vals = v.map(function (r) { const o = []; for (let i = 0; i < w; i++) { const x = r[i]; o.push(x && typeof x === 'object' && '$d' in x ? new Date(x.$d) : (x == null ? '' : x)); } return o; });
        const sh = ss.getSheetByName(n) || ss.insertSheet(n);
        sh.clearContents();
        sh.getRange(1, 1, vals.length, w).setNumberFormat('@').setValues(vals);
      });
    }
    setSetting_('movedTo', '');
    return { ok: true };
  }
  const key = props.getProperty('bridgeKey');
  if (!key || String(p.key || '') !== key) return { error: 'bridge key' };
  if (p.op === 'upload') {
    const blob = Utilities.newBlob(Utilities.base64Decode(String(p.b64 || '')), p.mime || 'application/octet-stream', p.name || ('file-' + Date.now()));
    const file = (p.kind === 'house' ? houseFolder_() : p.kind === 'slip' ? slipFolder_() : folder_()).createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return { ok: true, id: file.getId(), size: file.getSize() };
  }
  if (p.op === 'effects') {
    const done = [];
    (p.effects || []).forEach(function (e) {
      try {
        if (e.op === 'mail') MailApp.sendEmail(e.mail);
        else if (e.op === 'trash') DriveApp.getFileById(String(e.id)).setTrashed(true);
        else if (e.op === 'calSet' || e.op === 'calDel') {
          const cal = calendar_(), evId = props.getProperty(e.key);
          let ev = null;
          if (evId) { try { ev = cal.getEventById(evId); } catch (x) {} }
          if (e.op === 'calDel') { if (ev) ev.deleteEvent(); props.deleteProperty(e.key); }
          else {
            const a = toDate_(e.a), b = toDate_(e.b);
            if (ev) { ev.setTitle(e.title); ev.setAllDayDates(a, b); ev.setDescription(e.desc || ''); }
            else { ev = cal.createAllDayEvent(e.title, a, b, { description: e.desc || '' }); props.setProperty(e.key, ev.getId()); }
          }
        }
        done.push(e.op);
      } catch (x) { done.push(e.op + ':' + String(x && x.message || x)); }
    });
    return { ok: true, done: done };
  }
  return { error: 'unknown bridge op' };
}


// ลบเลขบัตร + วันเกิด หลังวันเริ่ม workshop เกิน REG_KEEP_DAYS_ วัน (ชื่อ ชื่อเล่น เบอร์ อาหาร ยังเก็บไว้)
const REG_KEEP_DAYS_ = 90;

/* =====================================================================
 * LAB/PEOPLE. หลังบ้านลูกค้า
 *   ทีมงาน  : รอบ ผู้ร่วม ห้อง อาหาร (เบอร์ปิดกลาง ไม่มีอีเมล แท็ก โน้ต)
 *   PROF.   : + เบอร์เต็ม อีเมล แท็ก โน้ต
 *   แอดมินหลัก: + รายชื่อทำประกัน (ppIns) + นำเข้าลูกค้าเก่า (ppImport)
 * ===================================================================== */
function ppKey_(name, phone) { const d = String(phone || '').replace(/\D/g, ''); return d.length >= 9 ? 'p' + d.slice(-9) : 'n' + String(name || '').trim().toLowerCase(); }
function ppMask_(ph) { const d = String(ph || '').replace(/\D/g, ''); return d.length >= 9 ? d.slice(0, 3) + '-xxx-' + d.slice(-4) : (ph ? 'xxx' : ''); }
function people_(p, A, OWNER, me) {
  const role = OWNER ? 'own' : A ? 'prof' : 'staff', who = me ? me.name : 'admin';
  const ph = function (v) { return A ? String(v || '') : ppMask_(v); };
  const DEAD = { cancel: 1, refund: 1, refunded: 1 };
  switch (p.action) {
    case 'ppLoad': {
      regPurge_();
      const all = readOnline_(), rounds = [], orders = [], toks = {};
      let cm = null;
      all.forEach(function (r) {
        if (!r.data) return;
        if (r.kind === 'round') rounds.push({ id: r.data.id || r.id, ws: r.data.ws, start: r.data.start, end: r.data.end, full: !!r.data.full, closed: !!r.data.closed, priv: !!r.data.priv });
        else if (r.kind === 'cmeta') cm = r.data;
        else if (r.kind === 'order') {
          const o = r.data;
          if (DEAD[o.status]) return;
          (o.items || []).forEach(function (i) {
            if (i.type !== 'ws') return;
            orders.push({ id: o.id, no: o.no || '', name: o.co && o.co.name ? o.co.name : o.name, ph: ph(o.phone), key: ppKey_(o.name, o.phone), ch: o.channel || '', st: o.status, pre: !!o.pre,
              round: i.round, ws: i.ws, qty: Number(i.qty) || 0, follow: Number(i.follow) || 0, lodge: Array.isArray(i.lodge) ? i.lodge : [], nicks: o.nicks || [], note: A ? (o.preNote || '') : '', tok: o.regTok ? 1 : 0, done: !!(o.rg && o.rg.done) });
            if (o.regTok) toks[o.regTok] = o.id;
          });
        }
      });
      const reg = read_('Reg').filter(function (x) { return toks[String(x.tok)]; }).map(function (x) {
        return { order: toks[String(x.tok)], k: Number(x.k), name: x.name, nick: x.nick, ph: ph(x.phone), key: ppKey_(x.name, x.phone), em: A ? String(x.email || '') : '', food: x.food, ins: x.ins !== 'no', hasIns: !!(x.dob || x.idno), in: !!x.arrivedAt };
      });
      const guests = read_('Guests').map(function (g) {
        let v = []; try { v = JSON.parse(g.visits || '[]'); } catch (e) {}
        return { id: String(g.id), name: g.name, nick: g.nick, ph: ph(g.phone), key: ppKey_(g.name, g.phone), em: A ? String(g.email || '') : '', food: g.food, v: v, src: g.src };
      });
      return { ok: true, me: { name: who, role: role }, rounds: rounds, orders: orders, reg: reg, guests: guests, cm: A ? cm : null, keepDays: REG_KEEP_DAYS_, now: Date.now() };
    }
    case 'ppIns': {
      if (!OWNER) return { error: 'เฉพาะแอดมินหลัก' };
      const rid = String(p.round || ''), all = readOnline_(), toks = {};
      all.forEach(function (r) { if (r.kind === 'order' && r.data && r.data.regTok && !DEAD[r.data.status] && (r.data.items || []).some(function (i) { return i.type === 'ws' && i.round === rid; })) toks[r.data.regTok] = r.data; });
      const ppl = read_('Reg').filter(function (x) { return toks[String(x.tok)] && x.ins !== 'no'; }).map(function (x) {
        const o = toks[String(x.tok)];
        return { order: o.no || '', k: Number(x.k), name: x.name, nick: x.nick, dob: x.dob, idno: String(x.idno || '') };
      }).sort(function (a, b) { return a.order < b.order ? -1 : a.order > b.order ? 1 : a.k - b.k; });
      locked_(function () { upsert_('RegLog', { id: 'rl' + Date.now(), at: Date.now(), who: who + ' (LAB/PEOPLE)', round: rid, n: ppl.length }); });
      return { ok: true, people: ppl, keepDays: REG_KEEP_DAYS_ };
    }
    case 'ppImport': {   // ลูกค้าเก่า ทีละชุด · id = คีย์เดียวกับรายชื่อลูกค้า (เบอร์ 9 ตัวท้าย หรือ อีเมล)
      if (!OWNER) return { error: 'เฉพาะแอดมินหลัก' };
      const rows = Array.isArray(p.rows) ? p.rows.slice(0, 600) : [], t = now_();
      return locked_(function () {
        let n = 0;
        rows.forEach(function (g) {
          const d = String(g.phone || '').replace(/\D/g, ''), em = String(g.email || '').trim().toLowerCase();
          const id = d.length >= 9 ? 'p' + d.slice(-9) : em ? 'e' + em : '';
          if (!id || !g.name) return;
          upsert_('Guests', { id: id, name: String(g.name).slice(0, 80), nick: String(g.nick || '').slice(0, 30), phone: d, email: em.slice(0, 120), food: String(g.food || '').slice(0, 120),
            visits: JSON.stringify((Array.isArray(g.visits) ? g.visits : []).slice(0, 40)), src: String(g.src || 'sheet').slice(0, 40), at: t });
          n++;
        });
        return { ok: true, n: n };
      });
    }
  }
  return { error: 'unknown' };
}
function regPurge_() {
  const today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  const old = read_('Reg').filter(function (x) {
    const st = typeof x.start === 'number' ? Utilities.formatDate(new Date(x.start), 'Asia/Bangkok', 'yyyy-MM-dd') : String(x.start || '');
    return /^\d{4}-\d{2}-\d{2}$/.test(st) && (x.dob || x.idno) && addDays_(st, REG_KEEP_DAYS_) < today;
  });
  if (!old.length) return 0;
  locked_(function () { patch_('Reg', old.map(function (x) { return x.id; }), { dob: '', idno: '' }); });
  return old.length;
}
