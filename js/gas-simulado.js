/* ===== DEMO EN LÍNEA: simula Google Sheets / Apps Script dentro del navegador ===== */
window.confirm = function () { return true; }; // los diálogos están bloqueados en la vista web
const DEMO_KEY = 'mc_demo_v1';
let __db = null; try { __db = JSON.parse(localStorage.getItem(DEMO_KEY) || 'null'); } catch (e) { __db = null; }
const __fresh = !__db;
if (!__db) __db = { sheets: {}, props: {}, cache: {} };
function __save() { try { localStorage.setItem(DEMO_KEY, JSON.stringify(__db)); } catch (e) {} }
function __sheet(name) {
  const rows = (__db.sheets[name] = __db.sheets[name] || []);
  return {
    getMaxRows() { return Math.max(1000, rows.length); }, getLastColumn() { return 20; },
    getLastRow() { let n = rows.length; while (n > 0 && (rows[n - 1] || []).every(v => v === '' || v == null)) n--; return n; },
    getRange(r, c, nr = 1, nc = 1) {
      return {
        setNumberFormat() { return this; }, setFontWeight() { return this; }, setBackground() { return this; }, setFontColor() { return this; },
        setValues(v) { for (let i = 0; i < nr; i++) { while (rows.length < r + i) rows.push([]); for (let j = 0; j < nc; j++) rows[r + i - 1][c + j - 1] = v[i][j]; } __save(); return this; },
        getValues() { const o = []; for (let i = 0; i < nr; i++) { const row = rows[r + i - 1] || []; const x = []; for (let j = 0; j < nc; j++) x.push(row[c + j - 1] === undefined || row[c + j - 1] === null ? '' : row[c + j - 1]); o.push(x); } return o; }
      };
    },
    setFrozenRows() {}, deleteRow(i) { rows.splice(i - 1, 1); __save(); }
  };
}
const __ss = { getId() { return 'DEMO'; }, getUrl() { return ''; }, setSpreadsheetTimeZone() {}, getSpreadsheetTimeZone() { return 'America/Santiago'; },
  getSheetByName(n) { return __db.sheets[n] ? __sheet(n) : null; }, insertSheet(n) { __db.sheets[n] = []; return __sheet(n); },
  getSheets() { return Object.keys(__db.sheets).map(__sheet); }, deleteSheet() {} };
function __sha256(msg) {
  const K = [0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
  const b = Array.from(new TextEncoder().encode(String(msg))); const l = b.length * 8;
  b.push(0x80); while (b.length % 64 !== 56) b.push(0);
  for (let i = 7; i >= 0; i--) b.push(i >= 4 ? 0 : (l >>> (i * 8)) & 255);
  let H = [0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19];
  const r = (x, n) => (x >>> n) | (x << (32 - n));
  for (let o = 0; o < b.length; o += 64) {
    const w = new Array(64);
    for (let i = 0; i < 16; i++) w[i] = (b[o + 4 * i] << 24) | (b[o + 4 * i + 1] << 16) | (b[o + 4 * i + 2] << 8) | b[o + 4 * i + 3];
    for (let i = 16; i < 64; i++) { const s0 = r(w[i - 15], 7) ^ r(w[i - 15], 18) ^ (w[i - 15] >>> 3), s1 = r(w[i - 2], 17) ^ r(w[i - 2], 19) ^ (w[i - 2] >>> 10); w[i] = (w[i - 16] + s0 + w[i - 7] + s1) | 0; }
    let [a, bb, c, d, e, f, g, h] = H;
    for (let i = 0; i < 64; i++) {
      const t1 = (h + (r(e, 6) ^ r(e, 11) ^ r(e, 25)) + ((e & f) ^ (~e & g)) + K[i] + w[i]) | 0;
      const t2 = ((r(a, 2) ^ r(a, 13) ^ r(a, 22)) + ((a & bb) ^ (a & c) ^ (bb & c))) | 0;
      h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = bb; bb = a; a = (t1 + t2) | 0;
    }
    H = [H[0] + a, H[1] + bb, H[2] + c, H[3] + d, H[4] + e, H[5] + f, H[6] + g, H[7] + h].map(x => x | 0);
  }
  const out = []; H.forEach(x => { for (let i = 3; i >= 0; i--) { const v = (x >>> (i * 8)) & 255; out.push(v > 127 ? v - 256 : v); } });
  return out;
}
const __uuid = () => (crypto.randomUUID ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); }));
const SpreadsheetApp = { create() { return __ss; }, openById() { return __ss; } };
const PropertiesService = { getScriptProperties() { return { getProperty: k => __db.props[k] || null, setProperty: (k, v) => { __db.props[k] = v; __save(); } }; } };
const CacheService = { getScriptCache() { return { get: k => __db.cache[k] ?? null, put: (k, v) => { __db.cache[k] = v; __save(); }, remove: k => { delete __db.cache[k]; __save(); } }; } };
const DriveApp = { createFolder() { return DriveApp.getFolderById(); }, getFolderById() { return { getId() { return 'F'; }, createFile() { return { setName() { return this; }, getId() { return ''; }, getName() { return ''; } }; } }; }, getFileById() { return { moveTo() {}, setTrashed() {} }; }, getRootFolder() { return DriveApp.getFolderById(); } };
const Logger = { log() {} };
const Session = { getActiveUser() { return { getEmail() { return 'demo@melon'; } }; }, getEffectiveUser() { return { getEmail() { return 'demo@melon'; } }; }, getScriptTimeZone() { return 'America/Santiago'; } };
const ScriptApp = { getService() { return { getUrl() { return 'https://script.google.com/macros/s/TU-APLICACION/exec'; } }; } };
const LockService = { getScriptLock() { return { waitLock() {}, releaseLock() {} }; } };
const HtmlService = {};
const Utilities = {
  getUuid: __uuid, sleep() {}, DigestAlgorithm: { SHA_256: 1 }, Charset: { UTF_8: 1 },
  computeDigest: (alg, s) => __sha256(s),
  base64Encode: a => btoa(String.fromCharCode.apply(null, a.map(x => x & 255))),
  base64Decode: s => Array.from(atob(s), c => c.charCodeAt(0)),
  newBlob: (b, m, n) => ({ getDataAsString: () => new TextDecoder().decode(new Uint8Array(b)), getBlob() { return this; } }),
  parseCsv: s => s.replace(/\r/g, '').trim().split('\n').map(l => l.split(/[;,]/)),
  formatDate(d, tz, f) {
    const p = new Intl.DateTimeFormat('en-CA', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hour12: false }).formatToParts(d).reduce((a, x) => (a[x.type] = x.value, a), {});
    return f.replace('yyyy', p.year).replace('MM', p.month).replace('dd', p.day).replace('HH', p.hour === '24' ? '00' : p.hour).replace('mm', p.minute);
  }
};
