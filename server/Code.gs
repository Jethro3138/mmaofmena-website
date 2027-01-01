/**
 * MMA of Mena login server (Google Apps Script, attached to the private
 * "Website logins" Google Sheet). This file holds no phone numbers, folder
 * ids, or secrets: members live in the sheet, secrets in Script Properties.
 *
 * Members: cell number -> texted code (Twilio Verify), only if the number is
 *          in the sheet. Every number gets the same answer.
 * Admin:   password + authenticator app code.
 */
const DAY = 86400000, MIN = 60000;
const LIMITS = {
  sendGapMs: MIN,            // one code a minute per number
  sendsPerHour: 5,           // per number
  sendsPerDay: 60,           // whole site, caps the Twilio bill
  triesPer15Min: 5,          // wrong codes per number
  triesPerDay: 20,           // wrong codes per number
  adminTriesPer15Min: 5,
  adminTriesPerDay: 30,
  maxFileBytes: 25 * 1024 * 1024
};
const REPLY_MS = { start: 4000, check: 3000, admin: 2000 }; // even out timing
const ADMIN_LINKS = [
  { t: 'Payment received', d: "Use this when a member's check comes in. Needs a picture of the check.", u: 'https://form.jotform.com/262952428365061' },
  { t: 'Claim check written', d: 'Use this when MMA writes a claim check.', u: 'https://form.jotform.com/263494418129060' }
];

function doGet() { return json_({ ok: true }); }

function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    const routes = { start: start_, check: check_, admin: adminLogin_, me: me_, file: file_, signout: signout_ };
    const fn = Object.prototype.hasOwnProperty.call(routes, q.action) ? routes[q.action] : null;
    const began = Date.now();
    out = fn ? fn(q) : { ok: false, error: 'bad_request' };
    const pad = REPLY_MS[q.action];
    if (pad) Utilities.sleep(Math.max(0, pad - (Date.now() - began)));
  } catch (err) {
    console.error(err && err.stack || err);
    out = { ok: false, error: 'server' };
  }
  return json_(out);
}

/* ---------- members ---------- */

function start_(q) {
  const phone = phone_(q.phone), channel = q.call === true ? 'call' : 'sms';
  const m = phone && member_(phone);
  // Same answer whether or not the number is on the list.
  if (m && allowSend_(phone)) {
    const r = twilio_('Verifications', { To: '+1' + phone, Channel: channel });
    if (r.code >= 300) console.error('Twilio could not send a code, status ' + r.code);
  }
  return { ok: true };
}

function check_(q) {
  const phone = phone_(q.phone), code = String(q.code || '').replace(/\D/g, '');
  const no = { ok: false, error: 'no_match' };
  if (!phone || !/^\d{4,10}$/.test(code)) return no;
  const m = member_(phone);
  if (!m || !takeTry_('m' + phone, LIMITS.triesPer15Min, LIMITS.triesPerDay)) return no;
  const r = twilio_('VerificationCheck', { To: '+1' + phone, Code: code });
  if (r.code !== 200 || r.body.status !== 'approved') return no;
  clearTries_('m' + phone);
  return { ok: true, token: newSession_({ p: phone }, q.remember === true ? 30 * DAY : DAY / 2) };
}

/* ---------- admin ---------- */

function adminLogin_(q) {
  const no = { ok: false, error: 'no_match' };
  const admin = JSON.parse(props_().getProperty('admin') || 'null');
  if (!admin || !takeTry_('admin', LIMITS.adminTriesPer15Min, LIMITS.adminTriesPerDay)) return no;
  const passOk = same_(hashPassword_(String(q.password || ''), admin.salt), admin.hash);
  const step = totpStep_(admin.secret, String(q.code || ''), Date.now());
  if (!passOk || step === null) return no;
  // A code works once, even inside its 30 seconds.
  const fresh = locked_(() => {
    const p = props_(), last = Number(p.getProperty('adminStep') || 0);
    if (step <= last) return false;
    p.setProperty('adminStep', String(step));
    return true;
  });
  if (!fresh) return no;
  clearTries_('admin');
  return { ok: true, token: newSession_({ a: admin.id }, DAY / 2) };
}

/* ---------- signed-in requests ---------- */

function me_(q) {
  const s = session_(q.token);
  if (!s) return { ok: false, error: 'signed_out' };
  if (s.admin) return { ok: true, admin: true, links: ADMIN_LINKS };
  const files = [], it = DriveApp.getFolderById(s.member.folder).getFiles();
  while (it.hasNext() && files.length < 500) {
    const f = it.next();
    if (f.getMimeType() !== 'application/vnd.google-apps.shortcut') files.push({ id: f.getId(), name: f.getName() });
  }
  files.sort((a, b) => a.name.localeCompare(b.name, 'en', { numeric: true }));
  return { ok: true, name: s.member.name, files: files };
}

function file_(q) {
  const s = session_(q.token);
  if (!s || !s.member) return { ok: false, error: 'signed_out' };
  const gone = { ok: false, error: 'not_found' };
  if (!/^[\w-]{10,100}$/.test(String(q.id || ''))) return gone;
  // Only files sitting directly in this member's own folder. Look inside the
  // folder: a file's own getParents() comes back empty for link-shared files.
  let f = null;
  const it = DriveApp.getFolderById(s.member.folder).getFiles();
  while (!f && it.hasNext()) { const x = it.next(); if (x.getId() === q.id) f = x; }
  if (!f || f.isTrashed()) return gone;
  if (f.getSize() > LIMITS.maxFileBytes) return { ok: false, error: 'too_big' };
  const google = f.getMimeType().indexOf('application/vnd.google-apps.') === 0;
  const blob = google ? f.getAs('application/pdf') : f.getBlob();
  return { ok: true, name: f.getName(), type: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}

function signout_(q) {
  if (q.token) props_().deleteProperty('s_' + sha_(String(q.token)));
  return { ok: true };
}

/* ---------- member list (the sheet) ---------- */

function member_(phone) {
  const rows = SpreadsheetApp.openById(props_().getProperty('sheetId')).getSheets()[0].getDataRange().getDisplayValues();
  const head = rows[0].map(h => h.trim().toLowerCase());
  const at = n => head.indexOf(n);
  for (const r of rows.slice(1)) {
    if (phone_(r[at('cell number')]) !== phone) continue;
    if (r[at('can log in')].trim().toLowerCase() !== 'yes') continue;
    const id = (r[at('folder')].match(/[\w-]{20,}/) || [])[0];
    if (id) return { name: r[at('name')].trim(), folder: id };
  }
  return null;
}

function phone_(v) {
  const d = String(v || '').replace(/\D/g, '').replace(/^1(?=\d{10}$)/, '');
  return /^[2-9]\d{9}$/.test(d) ? d : '';
}

/* ---------- sessions ---------- */

function newSession_(who, ms) {
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  const p = props_(), all = p.getProperties(), now = Date.now();
  // Tidy up anything expired while we are here.
  Object.keys(all).forEach(k => {
    if (k.indexOf('s_') === 0 && JSON.parse(all[k]).x < now) p.deleteProperty(k);
    if (k.indexOf('t_') === 0 && !JSON.parse(all[k]).some(t => t > now - DAY)) p.deleteProperty(k);
  });
  p.setProperty('s_' + sha_(token), JSON.stringify(Object.assign({ x: now + ms }, who)));
  return token;
}

function session_(token) {
  if (!token) return null;
  const s = JSON.parse(props_().getProperty('s_' + sha_(String(token))) || 'null');
  if (!s || s.x < Date.now()) return null;
  if (s.a) {
    const admin = JSON.parse(props_().getProperty('admin') || 'null');
    return admin && admin.id === s.a ? { admin: true } : null; // new setup signs out old devices
  }
  const m = member_(s.p); // taking someone off the sheet signs them out
  return m ? { member: m } : null;
}

/* ---------- limits ---------- */

function recent_(key, ms) {
  const now = Date.now();
  return JSON.parse(props_().getProperty(key) || '[]').filter(t => t > now - ms);
}

function takeTry_(who, per15, perDay) {
  return locked_(() => {
    const day = recent_('t_' + who, DAY), now = Date.now();
    if (day.length >= perDay || day.filter(t => t > now - 15 * MIN).length >= per15) return false;
    props_().setProperty('t_' + who, JSON.stringify(day.concat(now)));
    return true;
  });
}

function clearTries_(who) { props_().deleteProperty('t_' + who); }

function allowSend_(phone) {
  return locked_(() => {
    const now = Date.now(), mine = recent_('t_send' + phone, DAY), all = recent_('t_sendall', DAY);
    if (mine.some(t => t > now - LIMITS.sendGapMs)) return false;
    if (mine.filter(t => t > now - 60 * MIN).length >= LIMITS.sendsPerHour) return false;
    if (all.length >= LIMITS.sendsPerDay) return false;
    props_().setProperty('t_send' + phone, JSON.stringify(mine.concat(now)));
    props_().setProperty('t_sendall', JSON.stringify(all.concat(now)));
    return true;
  });
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- Twilio Verify ---------- */

function twilio_(path, payload) {
  const t = JSON.parse(props_().getProperty('twilio') || 'null');
  if (!t) return { code: 503, body: {} };
  const r = UrlFetchApp.fetch('https://verify.twilio.com/v2/Services/' + t.service + '/' + path, {
    method: 'post', payload: payload, muteHttpExceptions: true,
    headers: { Authorization: 'Basic ' + Utilities.base64Encode(t.key + ':' + t.secret) }
  });
  let body = {};
  try { body = JSON.parse(r.getContentText()); } catch (err) {}
  return { code: r.getResponseCode(), body: body };
}

/* ---------- crypto ---------- */

function bytes_(s) { return Utilities.newBlob(s).getBytes(); }
function hex_(b) { return b.map(x => ((x + 256) % 256).toString(16).padStart(2, '0')).join(''); }
function sha_(s) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }

function hashPassword_(pw, salt) {
  const key = bytes_(pw || ' ');
  let h = bytes_(salt);
  for (let i = 0; i < 1000; i++) h = Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256, h, key);
  return hex_(h);
}

function same_(a, b) {
  let d = a.length ^ b.length;
  for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i % b.length);
  return d === 0;
}

const B32 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567';
function b32decode_(s) {
  const out = [];
  let v = 0, n = 0;
  for (const c of s) {
    v = (v << 5) | B32.indexOf(c); n += 5;
    if (n >= 8) { n -= 8; const b = (v >> n) & 255; out.push(b > 127 ? b - 256 : b); v &= (1 << n) - 1; }
  }
  return out;
}

function totp_(secret, step) {
  const msg = [0, 0, 0, 0, 0, 0, 0, 0];
  for (let i = 7, n = step; i >= 0; i--) { const b = n % 256; msg[i] = b > 127 ? b - 256 : b; n = Math.floor(n / 256); }
  const h = Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_1, msg, b32decode_(secret)).map(x => (x + 256) % 256);
  const o = h[19] & 15;
  const n = ((h[o] & 127) << 24 | h[o + 1] << 16 | h[o + 2] << 8 | h[o + 3]) % 1000000;
  return String(n).padStart(6, '0');
}

/** The 30-second step a code belongs to (one step of clock drift allowed), or null. */
function totpStep_(secret, code, now) {
  const c = code.replace(/\D/g, ''), s = Math.floor(now / 30000);
  if (c.length !== 6) return null;
  for (const k of [s, s - 1, s + 1]) if (same_(totp_(secret, k), c)) return k;
  return null;
}

function props_() { return PropertiesService.getScriptProperties(); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- setup, from the sheet's "MMA logins" menu ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('MMA logins')
    .addItem('Set up my admin login', 'openAdminSetup')
    .addItem('Connect Twilio', 'openTwilioSetup')
    .addItem('Check the Twilio connection', 'checkTwilio')
    .addSeparator()
    .addItem('Sign everyone out', 'signEveryoneOut')
    .addItem('Unlock after too many tries', 'unlockAll')
    .addToUi();
}

/** Only the sheet's owner, never a website visitor. */
function ownerOnly_() {
  const me = Session.getActiveUser().getEmail();
  if (!me || me !== Session.getEffectiveUser().getEmail()) throw new Error('Not allowed');
}

function dialog_(mode, title) {
  ownerOnly_();
  props_().setProperty('sheetId', SpreadsheetApp.getActiveSpreadsheet().getId());
  const t = HtmlService.createTemplateFromFile('Setup');
  t.mode = mode;
  t.secret = '';
  if (mode === 'admin') {
    const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid());
    t.secret = raw.map(b => B32[(b + 256) % 32]).join('');
  }
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(460).setHeight(640), title);
}

function openAdminSetup() { dialog_('admin', 'Set up my admin login'); }
function openTwilioSetup() { dialog_('twilio', 'Connect Twilio'); }

function saveAdmin(secret, password, code) {
  ownerOnly_();
  if (!/^[A-Z2-7]{32}$/.test(secret)) throw new Error('Close this box and start again.');
  if (String(password).length < 12) throw new Error('Use at least 12 characters for the password.');
  if (totpStep_(secret, String(code), Date.now()) === null) throw new Error('That code did not match. Wait for a new one and try again.');
  const salt = Utilities.getUuid();
  props_().setProperty('admin', JSON.stringify({ id: Utilities.getUuid(), secret: secret, salt: salt, hash: hashPassword_(String(password), salt) }));
  props_().deleteProperty('adminStep');
  clearTries_('admin');
}

function saveTwilio(service, key, secret) {
  ownerOnly_();
  service = service.trim(); key = key.trim(); secret = secret.trim();
  if (!/^VA[0-9a-f]{32}$/i.test(service)) throw new Error('The Service SID starts with VA.');
  if (!/^SK[0-9a-f]{32}$/i.test(key)) throw new Error('The API key SID starts with SK.');
  if (!secret) throw new Error('Paste the API key secret too.');
  secret = once_(secret);
  props_().setProperty('twilio', JSON.stringify({ service: service, key: key, secret: secret }));
}

/** The secret box hides what is typed, so pasting twice is easy to miss: keep one copy. */
function once_(s) {
  const half = s.length / 2;
  return s.length >= 64 && s.slice(0, half) === s.slice(half) ? s.slice(0, half) : s;
}

/** Asks Twilio two questions that never send a text, to see if the saved key works. */
function checkTwilio() {
  ownerOnly_();
  const t = JSON.parse(props_().getProperty('twilio') || '{}');
  if (t.secret && once_(t.secret) !== t.secret) { t.secret = once_(t.secret); props_().setProperty('twilio', JSON.stringify(t)); }
  const send = twilio_('Verifications', { To: '+1', Channel: 'sms' });                     // 400 = allowed, bad number
  const check = twilio_('VerificationCheck', { To: '+12025550123', Code: '000000' });      // 404 = allowed, no such code
  const saved = 'Saved key: ' + String(t.key || 'none').slice(0, 6) + '..., secret has ' + String(t.secret || '').length + ' characters';
  const say = (what, r, good) => what + ': ' + (r.code === good ? 'OK' : 'problem ' + r.code + ' ' + (r.body.code || '') + ' ' + (r.body.message || ''));
  SpreadsheetApp.getUi().alert('Twilio connection', say('Sending codes', send, 400) + '\n' + say('Checking codes', check, 404) + '\n' + saved, SpreadsheetApp.getUi().ButtonSet.OK);
}

function signEveryoneOut() { ownerOnly_(); clearKeys_('s_'); }
function unlockAll() { ownerOnly_(); clearKeys_('t_'); }
function clearKeys_(prefix) {
  const p = props_();
  p.getKeys().forEach(k => { if (k.indexOf(prefix) === 0) p.deleteProperty(k); });
}
