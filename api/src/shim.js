// ===== Oldlab API on Cloudflare: Google Apps Script runtime emulation =====
// Code.gs runs unchanged on top of these globals. Sheets live in D1 and are loaded
// lazily: touching a sheet that is not loaded yet sets __need and aborts the run;
// the handler loads it and runs again (writes are buffered, so a rerun is safe).

let __S = null;            // per-request state

class __NeedSheet extends Error { constructor(n) { super('__need:' + n); this.need = n; } }

const __enc = v => v instanceof Date ? { $d: v.getTime() } : v;
const __dec = v => (v && typeof v === 'object' && '$d' in v) ? new Date(v.$d) : v;
const __rowKey = r => (r && r[0] !== '' && r[0] != null) ? String(r[0]) : '';
const __colNum = s => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64; return n; };

class __Range {
  constructor(sh, r, c, nr, nc) { this.sh = sh; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  getValues() {
    const out = [];
    for (let i = 0; i < this.nr; i++) {
      const row = this.sh.rows[this.r - 1 + i] || [];
      const o = [];
      for (let j = 0; j < this.nc; j++) { const v = row[this.c - 1 + j]; o.push(v === undefined || v === null ? '' : v); }
      out.push(o);
    }
    return out;
  }
  getValue() { return this.getValues()[0][0]; }
  setValues(vals) {
    for (let i = 0; i < vals.length; i++) {
      const ri = this.r - 1 + i;
      while (this.sh.rows.length <= ri) this.sh.rows.push([]);
      const row = this.sh.rows[ri].slice();
      for (let j = 0; j < vals[i].length; j++) { while (row.length < this.c - 1 + j) row.push(''); row[this.c - 1 + j] = vals[i][j]; }
      this.sh.rows[ri] = row;
    }
    this.sh.dirty = true;
    return this;
  }
  setValue(v) { return this.setValues([[v]]); }
  setNumberFormat() { return this; }
  setFontWeight() { return this; }
}

class __Sheet {
  constructor(name, rows) { this.name = name; this.rows = rows; this.dirty = false; }
  getName() { return this.name; }
  getRange(a, b, c, d) {
    if (typeof a === 'string') {
      const m = /^([A-Z]+)(\d*)(?::([A-Z]+)(\d*))?$/i.exec(a);
      if (!m) return new __Range(this, 1, 1, 1, 1);
      const c1 = __colNum(m[1]), r1 = m[2] ? +m[2] : 1, c2 = m[3] ? __colNum(m[3]) : c1, r2 = m[4] ? +m[4] : (m[2] ? r1 : Math.max(this.rows.length, 1));
      return new __Range(this, r1, c1, r2 - r1 + 1, c2 - c1 + 1);
    }
    return new __Range(this, a, b, c || 1, d || 1);
  }
  getDataRange() { return new __Range(this, 1, 1, Math.max(this.rows.length, 1), this.getLastColumn() || 1); }
  getLastRow() { let n = this.rows.length; while (n > 0 && !(this.rows[n - 1] || []).some(v => v !== '' && v != null)) n--; return n; }
  getLastColumn() { return this.rows.reduce((m, r) => Math.max(m, (r || []).length), 0); }
  deleteRow(r) { this.rows.splice(r - 1, 1); this.dirty = true; }
  setFrozenRows() { return this; }
}

const SpreadsheetApp = {
  getActive() {
    return {
      getSheetByName(n) {
        if (!(n in __S.sheets)) { __S.need.add(n); throw new __NeedSheet(n); }
        return __S.sheets[n];
      },
      insertSheet(n) { const sh = new __Sheet(n, []); __S.sheets[n] = sh; sh.dirty = true; return sh; }
    };
  }
};

const LockService = { getScriptLock() { return { waitLock() {}, tryLock() { return true; }, releaseLock() {} }; } };

const __kv = ns => ({
  get(k) {
    if (ns === 'prop' && /^ev_/.test(k)) return 'bridge:' + k;   // calendar events are tracked by the Google bridge
    const e = __S.kv[ns + ':' + k]; return e && (!e.exp || e.exp > Date.now()) ? e.v : null;
  },
  put(k, v, sec) { __S.kv[ns + ':' + k] = { v: String(v), exp: sec ? Date.now() + sec * 1000 : 0 }; __S.kvDirty.add(ns + ':' + k); },
  remove(k) { __S.kv[ns + ':' + k] = null; __S.kvDirty.add(ns + ':' + k); },
  getProperty(k) { return this.get(k); },
  setProperty(k, v) { this.put(k, v); return this; },
  deleteProperty(k) { this.remove(k); return this; }
});
const CacheService = { getScriptCache: () => __kv('cache') };
const PropertiesService = { getScriptProperties: () => __kv('prop') };

// ---- Google-only services: recorded as effects, done by the Google bridge after commit ----
const __effect = e => { __S.effects.push(e); };
const MailApp = {
  sendEmail(o) { __effect({ op: 'mail', mail: o }); },
  getRemainingDailyQuota() { return 100; }
};
const __calEvent = key => ({
  _k: key, getId() { return 'bridge:' + key; },
  deleteEvent() { __effect({ op: 'calDel', key }); },
  setTitle(t) { this._t = t; return this; }, setDescription(d) { this._d = d; this._flush(); return this; },
  setAllDayDates(a, b) { this._a = a; this._b = b; return this; },
  _flush() { __effect({ op: 'calSet', key, title: this._t, a: __ymd(this._a), b: __ymd(this._b), desc: this._d }); }
});
const CalendarApp = {
  Color: { BROWN: 'BROWN' },
  getCalendarById() { return __cal; },
  createCalendar() { return __cal; }
};
const __cal = {
  getId() { return 'bridge'; },
  getEventById(id) { return __calEvent(String(id).replace(/^bridge:/, '')); },
  createAllDayEvent(title, a, b, o) { const k = __S.calKey || 'x'; __effect({ op: 'calSet', key: k, title, a: __ymd(a), b: __ymd(b), desc: (o || {}).description || '' }); return { getId: () => 'bridge:' + k }; }
};
const DriveApp = {
  Access: { ANYONE_WITH_LINK: 1 }, Permission: { VIEW: 1 },
  getFileById(id) { return { setTrashed() { __effect({ op: 'trash', id: String(id) }); } }; },
  getFolderById() { throw new Error('Drive ทำผ่าน Google bridge'); },
  createFolder() { throw new Error('Drive ทำผ่าน Google bridge'); }
};
const ContentService = { MimeType: { JSON: 'json' }, createTextOutput(s) { return { s, setMimeType() { return this; } }; } };
const HtmlService = { XFrameOptionsMode: {}, createHtmlOutputFromFile() { throw new Error('no html'); } };
const Logger = { log() {} };

function __ymd(d) { if (!(d instanceof Date)) return String(d || ''); return Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy-MM-dd'); }

const Utilities = {
  getUuid: () => crypto.randomUUID(),
  base64Decode: s => ({ __b64: String(s) }),
  newBlob: (data, mime, name) => ({ b64: data && data.__b64, mime, name }),
  formatDate(d, tz, fmt) {
    const p = {};
    new Intl.DateTimeFormat('en-GB', { timeZone: tz || 'Asia/Bangkok', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23' })
      .formatToParts(new Date(d)).forEach(x => { p[x.type] = x.value; });
    return fmt.replace(/yyyy|MM|dd|HH|mm|ss/g, t => ({ yyyy: p.year, MM: p.month, dd: p.day, HH: p.hour, mm: p.minute, ss: p.second })[t]);
  }
};

// Drive folders: uploads go to the Google bridge. The first run records what to upload and stops;
// the handler uploads, then runs again with the result.
const __folder = kind => ({
  createFile(blob) {
    if (!__S.upload) { __S.wantUpload = { kind, b64: blob.b64, mime: blob.mime, name: blob.name }; throw new __NeedSheet('__upload'); }
    const f = __S.upload;
    return { setSharing() {}, getId: () => f.id, getSize: () => f.size || 0 };
  }
});
