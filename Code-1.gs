// HISSA 1 / 2 — VahanDesk Team backend. Ise "Code.gs" file mein paste karo.
/**
 * VahanDesk Team — backend (Google Apps Script)
 * Data: is Google Sheet ke tabs mein. Selfies aur documents: aapki Google Drive ke ek private folder mein.
 * Staff, candidate aur admin Staff ID / Candidate ID + PIN se login karte hain.
 * Hiring: koi bhi apply kare (naam, mobile, resume, kahan se pata chala) → admin shortlist → interview → admin select → documents → joining letter → join.
 *
 * Pehli baar: upar "setup" function chuno aur Run dabao (permission do). Log mein ADMIN PIN dikhega.
 * Phir Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone.
 * AI (optional): Project Settings → Script properties → CLAUDE_API_KEY = aapki Anthropic API key.
 */

const TZ = 'Asia/Kolkata';
const SHEETS = {
  Staff: ['id', 'name', 'area', 'phone', 'pinHash', 'active', 'created'],
  Attendance: ['day', 'sid', 'in', 'lat', 'lng', 'real', 'selfie', 'out', 'outLat', 'outLng', 'outReal', 'outSelfie'],
  Visits: ['id', 'day', 'sid', 't', 'dealer', 'result', 'note', 'lat', 'lng', 'real', 'selfie'],
  Leaves: ['id', 'sid', 'date', 'why', 'st', 'at'],
  Cands: ['id', 'name', 'area', 'phone', 'stage', 'docs', 'pinHash', 'iv', 'ai', 'letter', 'acceptedName', 'acceptedAt', 'sid', 'created', 'status', 'app'],
  Settings: ['key', 'value']
};
const NUMF = { in: 1, out: 1, lat: 1, lng: 1, outLat: 1, outLng: 1, t: 1, at: 1, stage: 1, acceptedAt: 1, created: 1 };
const JSONF = { docs: 1, iv: 1, ai: 1, app: 1 };
const SOURCES = ['WhatsApp', 'Facebook / Instagram', 'Job website (Naukri, Indeed, Apna)', 'Dost / jaankar ne bataya', 'VahanDesk staff ne bataya', 'Poster / newspaper', 'Kuch aur'];
const APPLY_MAX_HOUR = 40; // ek ghante mein itne online applications se zyada nahi (spam rokne ke liye)
const AREAS = ['UP', 'HR', 'RJ', 'DL', 'UK', 'HP'];
const RESULTS = ['Demo diya', 'Signup hua', 'Follow-up', 'Interest nahi'];
const DEF_RULES = { target: 20, per: 300, b100: 3000, b120: 2000, att: 1000, prate: 5, prad: 15, proad: 1.3, pmax: 500 };
const UP_DOCS = ['photo', 'id', 'addr', 'pan', 'bank', 'edu', 'police', 'bike'];
const DOC_NAMES = { photo: 'Passport photo', id: 'ID proof (masked Aadhaar)', addr: 'Address proof', pan: 'PAN card', bank: 'Bank details', edu: '10th/12th marksheet', police: 'Police verification', bike: 'Bike + DL' };
const IV_MAX = 7;
const IV_FIXED = ['Apne baare mein batao — padhai, pichhla kaam, aur ye job kyun chahiye?', 'Apne area ke kitne car dealers ko jaante ho? 2-3 ke naam aur unse kaise milte ho?', 'Dealer kahe "humein website ki zaroorat nahi" — aap kya bologe?', 'Roz bike par kitne visit kar sakte ho? Bike aur DL hai?', '2-3 line mein VahanDesk bech ke dikhao, jaise dealer ke saamne bol rahe ho.', 'Selfie aur GPS se roz tracking hoti hai — isse koi dikkat?', 'Kab se join kar sakte ho aur salary expectation kya hai?'];
const CLAUDE_MODEL = 'claude-opus-5-5';

/* ---------- ek baar chalao ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(n => sheet_(n));
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SALT')) p.setProperty('SALT', Utilities.getUuid());
  if (!p.getProperty('ADMIN_PIN')) p.setProperty('ADMIN_PIN', String(Math.floor(100000 + Math.random() * 900000)));
  if (!p.getProperty('DATA_FOLDER')) p.setProperty('DATA_FOLDER', DriveApp.createFolder('VahanDesk Team data (private)').getId());
  const def = ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  Logger.log('Setup ho gaya. ADMIN PIN: ' + p.getProperty('ADMIN_PIN') + '  (Admin login: ID "admin" + ye PIN)');
}
/* Admin PIN badalna ho to: Script properties mein ADMIN_PIN badlo. */

/* ---------- web ---------- */
function doGet() {
  return ContentService.createTextOutput('VahanDesk Team API chal raha hai.');
}
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    out = { ok: true, data: route_(req) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function route_(req) {
  const a = String(req.action || ''), p = req.payload || {};
  if (a === 'login') return login_(p);
  if (a === 'pub') return { applyOpen: setting_('applyOpen', true) !== false, sources: SOURCES };
  if (a === 'apply') return apply_(p);
  const s = session_(req.token);
  const R = {
    staff: { me: staffMe_, punch: punch_, visit: visit_, leave: leave_ },
    cand: { candMe: candMe_, ivNext: ivNext_, docUp: docUp_, accept: accept_ },
    admin: { dash: dash_, imgs: imgs_, staffSave: staffSave_, rules: saveRules_, motiv: saveMotiv_, leaveSet: leaveSet_, candSave: candSave_, applyOpen: applyOpenSet_, candAi: candAi_, letterSend: letterSend_, join: join_, hr: hr_, motivAi: motivAi_, logout: logout_ }
  };
  if (a === 'logout') return logout_(p, s, req.token);
  const fn = (R[s.role] || {})[a];
  if (!fn) throw new Error('Is kaam ki permission nahi hai');
  return fn(p, s, req.token);
}

/* ---------- login ---------- */
function hash_(pin) {
  const salt = PropertiesService.getScriptProperties().getProperty('SALT') || '';
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pin, Utilities.Charset.UTF_8));
}
function login_(p) {
  const role = String(p.role || ''), id = String(p.id || '').trim().toUpperCase(), pin = String(p.pin || '').trim();
  if (!/^\d{4,8}$/.test(pin)) throw new Error('PIN 4 se 8 number ka hota hai');
  const cache = CacheService.getScriptCache(), fk = 'f:' + role + ':' + id;
  const fails = Number(cache.get(fk) || 0);
  if (fails >= 5) throw new Error('Bahut baar galat PIN — 15 minute baad try karo');
  let ok = false, name = '';
  if (role === 'admin') {
    ok = id === 'ADMIN' && pin === PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
    name = 'Admin';
  } else if (role === 'staff') {
    const r = rows_('Staff').find(x => x.id === id);
    ok = !!(r && r.active !== 'no' && r.pinHash && r.pinHash === hash_(pin));
    name = r ? r.name : '';
  } else if (role === 'cand') {
    const r = rows_('Cands').find(x => x.id === id);
    ok = !!(r && r.pinHash && r.pinHash === hash_(pin));
    if (ok && r.sid) throw new Error('Aap join ho chuke ho — "Staff" chun kar ID ' + r.sid + ' aur isi PIN se login karo');
    name = r ? r.name : '';
  }
  if (!ok) { cache.put(fk, String(fails + 1), 900); throw new Error('ID ya PIN galat hai'); }
  cache.remove(fk);
  return newSession_(role, role === 'admin' ? 'admin' : id, name);
}
/* Login 30 din chalta hai (signed token, Cache par nirbhar nahi). PIN badalne ya staff band karne par purana login apne aap khatam. */
const SES_DAYS = 30;
function sign_(t) {
  const key = PropertiesService.getScriptProperties().getProperty('SALT') || '';
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(t, key)).replace(/=+$/, '');
}
function pinMark_(role, id) {
  if (role === 'admin') return hash_('admin|' + PropertiesService.getScriptProperties().getProperty('ADMIN_PIN')).slice(0, 10);
  const r = rows_(role === 'staff' ? 'Staff' : 'Cands').find(x => x.id === id);
  if (!r || !r.pinHash || (role === 'staff' && r.active === 'no') || (role === 'cand' && r.sid)) return '';
  return r.pinHash.slice(0, 10);
}
function newSession_(role, id, name) {
  const body = Utilities.base64EncodeWebSafe(JSON.stringify({ r: role, i: id, e: Date.now() + SES_DAYS * 864e5, m: pinMark_(role, id) })).replace(/=+$/, '');
  return { token: body + '.' + sign_(body), role: role, id: id, name: name };
}

/* ---------- online job application (bina login) ---------- */
function apply_(p) {
  if (setting_('applyOpen', true) === false) throw new Error('Abhi online applications band hain');
  const name = str_(p.name, 80).trim().replace(/\s+/g, ' '), phone = String(p.phone || '').replace(/\D/g, '').slice(-10);
  const src = SOURCES.indexOf(p.source) >= 0 ? p.source : '', srcNote = str_(p.sourceNote, 120).trim(), pin = String(p.pin || '').trim();
  if (name.length < 3) throw new Error('Apna poora naam likho');
  if (!/^[6-9]\d{9}$/.test(phone)) throw new Error('10 number ka sahi mobile number likho');
  if (!p.resume) throw new Error('Resume upload karo (photo ya PDF)');
  if (!src) throw new Error('Batao ki job ke baare mein kahan se pata chala');
  if (!/^\d{4,8}$/.test(pin)) throw new Error('PIN 4 se 8 number ka rakho');
  if (!p.agree) throw new Error('Pehle tick karo ki aap apni jaankari share karne ke liye raazi ho');
  const cache = CacheService.getScriptCache(), hk = 'ap:' + Utilities.formatDate(new Date(), TZ, 'yyyyMMddHH');
  const n = Number(cache.get(hk) || 0);
  if (n >= APPLY_MAX_HOUR) throw new Error('Abhi bahut applications aa rahi hain — thodi der baad try karo');
  const old = rows_('Cands').find(x => String(x.phone).replace(/\D/g, '').slice(-10) === phone && x.status !== 'reject');
  if (old && old.status === 'applied' && old.pinHash === hash_(pin) && Date.now() - (old.created || 0) < 3600000) return newSession_('cand', old.id, old.name); // network retry
  if (old) throw new Error('Is mobile number se pehle hi apply ho chuka hai. Apni Candidate ID aur PIN se login karo.');
  const id = 'C-' + Math.floor(1000 + Math.random() * 9000) + String(Date.now()).slice(-2);
  const rs = saveResume_(p.resume, id + '-resume');
  withLock_(() => {
    if (rows_('Cands').some(x => String(x.phone).replace(/\D/g, '').slice(-10) === phone && x.status !== 'reject'))
      throw new Error('Is mobile number se pehle hi apply ho chuka hai. Apni Candidate ID aur PIN se login karo.');
    append_('Cands', { id: id, name: name, area: '', phone: phone, stage: 0, docs: {}, created: Date.now(), pinHash: hash_(pin), status: 'applied',
      app: { resume: rs.id, rtype: rs.type, source: src, sourceNote: srcNote, at: Date.now() } });
  });
  cache.put(hk, String(n + 1), 3700);
  return newSession_('cand', id, name);
}
function saveResume_(dataUrl, name) {
  const m = /^data:application\/pdf;base64,([A-Za-z0-9+/=]+)$/.exec(String(dataUrl || ''));
  if (m) {
    const bytes = Utilities.base64Decode(m[1]);
    if (bytes.length > 2000000) throw new Error('PDF 2 MB se chhoti honi chahiye');
    return { id: folder_().createFile(Utilities.newBlob(bytes, 'application/pdf', name + '.pdf')).getId(), type: 'pdf' };
  }
  const id = saveImg_(dataUrl, name + '.jpg');
  if (!id) throw new Error('Resume ki photo ya PDF nahi khuli');
  return { id: id, type: 'img' };
}
function applyOpenSet_(p) { setSetting_('applyOpen', !!p.open); return !!p.open; }
function session_(tok) {
  const parts = String(tok || '').split('.');
  if (parts.length !== 2 || sign_(parts[0]) !== parts[1]) throw new Error('LOGIN');
  let v;
  try { v = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString()); } catch (e) { throw new Error('LOGIN'); }
  if (!v || !(v.e > Date.now()) || !v.m || pinMark_(v.r, v.i) !== v.m) throw new Error('LOGIN');
  return { role: v.r, id: v.i };
}
function logout_() { return true; }

/* ---------- sheet helpers ---------- */
function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]).setFontWeight('bold');
    sh.getRange('A:Z').setNumberFormat('@');
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < SHEETS[name].length) {
    sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]).setFontWeight('bold'); // naye column jode gaye
  }
  return sh;
}
function rows_(name) {
  const sh = sheet_(name), n = sh.getLastRow();
  if (n < 2) return [];
  const h = SHEETS[name], vals = sh.getRange(2, 1, n - 1, h.length).getValues();
  return vals.map((v, i) => {
    const o = { _row: i + 2 };
    h.forEach((k, j) => {
      let x = v[j];
      if (x instanceof Date) x = Utilities.formatDate(x, sheetTz_(), 'yyyy-MM-dd'); // purane rows jinhe Sheet ne date bana diya tha
      if (typeof x === 'string' && x.charAt(0) === "'") x = x.slice(1); // agar Sheet ne ' ko text mein hi rakh liya ho
      if (NUMF[k]) x = x === '' ? null : Number(x);
      else if (JSONF[k]) { try { x = x ? JSON.parse(x) : null; } catch (e) { x = null; } }
      else x = String(x);
      o[k] = x;
    });
    return o;
  });
}
let TZS_ = null;
function sheetTz_() { return TZS_ || (TZS_ = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || TZ); }
function cell_(k, v) {
  if (v === null || v === undefined || v === '') return '';
  if (NUMF[k] && typeof v === 'number') return v;
  const t = JSONF[k] ? JSON.stringify(v) : String(v);
  return "'" + t; // ' lagane se Sheet ise hamesha text rakhta hai (date/number/formula nahi banata); padhte waqt ' nahi aata
}
/* Ek din ki ek hi attendance: agar galti se do row ban gayi hon to pehli (sabse jaldi punch-in) rakho, out doosri se le lo */
function attRows_() {
  const m = {}, out = [];
  rows_('Attendance').sort((x, y) => (x.in || 9e15) - (y.in || 9e15)).forEach(r => {
    const k = r.day + '|' + r.sid, a = m[k];
    if (!a) { m[k] = r; out.push(r); return; }
    if (!a.out && r.out) ['out', 'outLat', 'outLng', 'outReal', 'outSelfie'].forEach(f => { a[f] = r[f]; });
  });
  return out;
}
function append_(name, o) {
  sheet_(name).appendRow(SHEETS[name].map(k => cell_(k, o[k])));
}
function update_(name, row, o) {
  const sh = sheet_(name), h = SHEETS[name];
  Object.keys(o).forEach(k => { const j = h.indexOf(k); if (j >= 0) sh.getRange(row, j + 1).setValue(cell_(k, o[k])); });
}
function withLock_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { return fn(); } finally { l.releaseLock(); }
}
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function setting_(k, def) {
  const r = rows_('Settings').find(x => x.key === k);
  try { return r ? JSON.parse(r.value) : def; } catch (e) { return def; }
}
function setSetting_(k, v) {
  withLock_(() => {
    const r = rows_('Settings').find(x => x.key === k);
    if (r) update_('Settings', r._row, { value: JSON.stringify(v) }); else append_('Settings', { key: k, value: JSON.stringify(v) });
  });
}
function rules_() { return Object.assign({}, DEF_RULES, setting_('rules', {})); }
function str_(v, n) { return String(v == null ? '' : v).slice(0, n); }
function num_(v) { const x = Number(v); return isFinite(x) ? x : null; }
const clean_ = o => { const c = Object.assign({}, o); delete c._row; delete c.pinHash; return c; };

/* ---------- Drive images ---------- */
function folder_() { return DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('DATA_FOLDER')); }
function saveImg_(dataUrl, name) {
  const m = /^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+/=]+)$/.exec(String(dataUrl || ''));
  if (!m) return '';
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 600000) throw new Error('Photo bahut badi hai');
  return folder_().createFile(Utilities.newBlob(bytes, 'image/' + m[1], name)).getId();
}
function imgData_(id) {
  const f = DriveApp.getFileById(id);
  const fid = PropertiesService.getScriptProperties().getProperty('DATA_FOLDER');
  let inside = false; const it = f.getParents(); while (it.hasNext()) if (it.next().getId() === fid) inside = true;
  if (!inside) return '';
  const b = f.getBlob();
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}
function imgs_(p) {
  const out = {};
  (p.ids || []).slice(0, 40).forEach(id => { try { out[id] = imgData_(String(id)); } catch (e) { out[id] = ''; } });
  return out;
}

/* ---------- staff ---------- */
function staffRow_(id) {
  const r = rows_('Staff').find(x => x.id === id);
  if (!r || r.active === 'no') throw new Error('LOGIN');
  return r;
}
function staffMe_(p, s) {
  const me = staffRow_(s.id), month = today_().slice(0, 7);
  return {
    today: today_(), me: clean_(me), rules: rules_(), motiv: setting_('motiv', null),
    att: attRows_().filter(x => x.sid === s.id && x.day.startsWith(month)).map(clean_),
    visits: rows_('Visits').filter(x => x.sid === s.id && x.day.startsWith(month)).map(clean_),
    leaves: rows_('Leaves').filter(x => x.sid === s.id).slice(-20).map(clean_)
  };
}
function punch_(p, s) {
  staffRow_(s.id);
  const day = today_(), now = Date.now();
  const sf = saveImg_(p.selfie, s.id + '-' + day + '-punch.jpg');
  if (!sf) throw new Error('Selfie zaroori hai');
  return withLock_(() => {
    const r = attRows_().find(x => x.sid === s.id && x.day === day);
    if (!r) { append_('Attendance', { day: day, sid: s.id, in: now, lat: num_(p.lat), lng: num_(p.lng), real: p.real ? 'yes' : 'no', selfie: sf }); return 'in'; }
    if (r.out) throw new Error('Aaj ka din pehle hi poora ho chuka hai');
    if (now - (r.in || 0) < 10 * 60000) return 'dup'; // 10 minute ke andar dobara dabaya (double tap / network retry) — punch-out mat karo
    update_('Attendance', r._row, { out: now, outLat: num_(p.lat), outLng: num_(p.lng), outReal: p.real ? 'yes' : 'no', outSelfie: sf });
    return 'out';
  });
}
// ---- HISSA 1 KHATAM ----
