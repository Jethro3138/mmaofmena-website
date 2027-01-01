// Runs server/Code.gs in Node with stand-ins for the Google services it uses. Made-up members only.
const vm = require('vm'), fs = require('fs'), path = require('path'), crypto = require('crypto');
const signed = b => [...b].map(x => x > 127 ? x - 256 : x);
const buf = v => typeof v === 'string' ? Buffer.from(v) : Buffer.from(v.map(x => (x + 256) % 256));
module.exports = function () {
  const w = { props: {}, clock: 1800000000000, slept: [], texts: [], user: '', twilio: '123456',
    rows: [['Name', 'Cell number', 'Folder', 'Can log in', 'Notes'],
      ['Ann Example', '479-555-0101', 'https://drive.google.com/drive/folders/FOLDER_ann_0000000000000', 'Yes', ''],
      ['Ben Example', '(479) 555-0102', 'FOLDER_ben_0000000000000', 'yes', ''],
      ['Cal Former', '479-555-0103', 'FOLDER_cal_0000000000000', 'No', '']],
    files: { FILE_ann_letter: { n: '2027 State Letter - Example Ann.pdf', p: 'FOLDER_ann_0000000000000' },
      FILE_ben_bill01: { n: 'Assessment bill Ben.pdf', p: 'FOLDER_ben_0000000000000' } } };
  const iter = a => { let i = 0; return { hasNext: () => i < a.length, next: () => a[i++] }; };
  const pdf = Buffer.from('%PDF-1.4 test');
  const file = id => ({ getId: () => id, getName: () => w.files[id].n, getMimeType: () => 'application/pdf', isTrashed: () => false, getSize: () => 13,
    getParents: () => iter([{ getId: () => w.files[id].p }]), getBlob: () => ({ getContentType: () => 'application/pdf', getBytes: () => signed(pdf) }) });
  const props = { getProperty: k => w.props[k] ?? null, setProperty: (k, v) => { w.props[k] = v; }, deleteProperty: k => { delete w.props[k]; },
    getProperties: () => ({ ...w.props }), getKeys: () => Object.keys(w.props) };
  const FakeDate = class extends Date { static now() { return w.clock; } };
  const ctx = vm.createContext({ console: { error: m => (w.lastError = m) }, Date: FakeDate,
    PropertiesService: { getScriptProperties: () => props },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    ContentService: { MimeType: { JSON: 1 }, createTextOutput: t => ({ t, setMimeType() { return this; } }) },
    Session: { getActiveUser: () => ({ getEmail: () => w.user }), getEffectiveUser: () => ({ getEmail: () => 'owner' }) },
    SpreadsheetApp: { openById: () => ({ getSheets: () => [{ getDataRange: () => ({ getDisplayValues: () => w.rows }) }] }) },
    DriveApp: { getFolderById: id => ({ getFiles: () => iter(Object.keys(w.files).filter(f => w.files[f].p === id).map(file)) }),
      getFileById: id => { if (!w.files[id]) throw new Error('none'); return file(id); } },
    Utilities: { DigestAlgorithm: { SHA_256: 'sha256' }, MacAlgorithm: { HMAC_SHA_1: 'sha1', HMAC_SHA_256: 'sha256' }, Charset: { UTF_8: 1 },
      sleep: ms => w.slept.push(ms), getUuid: () => crypto.randomUUID(), newBlob: s => ({ getBytes: () => signed(Buffer.from(s)) }),
      computeDigest: (a, s) => signed(crypto.createHash(a).update(s).digest()),
      computeHmacSignature: (a, v, k) => signed(crypto.createHmac(a, buf(k)).update(buf(v)).digest()),
      base64Encode: v => buf(v).toString('base64') },
    UrlFetchApp: { fetch: (url, o) => {
      w.texts.push({ url, ...o.payload });
      const ok = url.endsWith('Verifications') || o.payload.Code === w.twilio;
      return { getResponseCode: () => 200, getContentText: () => JSON.stringify({ status: ok ? 'approved' : 'pending' }) }; } } });
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../server/Code.gs'), 'utf8'), ctx);
  w.ctx = ctx;
  w.raw = body => ctx.doPost({ postData: { contents: body } }).t;
  w.call = (action, q) => JSON.parse(w.raw(JSON.stringify({ action, ...q })));
  w.code = (secret, at = w.clock) => ctx.totp_(secret, Math.floor(at / 30000));
  w.SECRET = 'GEZDGNBVGY3TQOJQGEZDGNBVGY3TQOJQ'; // RFC 6238 test key
  w.PASS = 'a long test password';
  w.props.sheetId = 'x';
  w.props.twilio = JSON.stringify({ service: 'VAtest', key: 'SKtest', secret: 'fake' });
  w.user = 'owner'; ctx.saveAdmin(w.SECRET, w.PASS, w.code(w.SECRET)); w.user = '';
  return w;
};
