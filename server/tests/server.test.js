const test = require('node:test'), assert = require('node:assert'), make = require('./fake-google');
const A = '479-555-0101', MIN = 60000, DAY = 86400000;
const signIn = (w, phone = A, remember) => { w.call('start', { phone }); return w.call('check', { phone, code: w.twilio, remember }).token; };

test('authenticator codes match the published RFC 6238 examples', () => {
  const w = make();
  for (const [t, c] of [[59, '287082'], [1111111109, '081804'], [1234567890, '005924'], [20000000000, '353130']]) assert.equal(w.code(w.SECRET, t * 1000), c);
});
test('a listed number gets a text, and unlisted, switched-off and junk numbers look the same but get none', () => {
  const w = make(), good = w.raw(JSON.stringify({ action: 'start', phone: A }));
  assert.equal(w.texts.length, 1); assert.equal(w.texts[0].To, '+14795550101');
  for (const phone of ['479-555-0199', '479-555-0103', 'hello', '', '+44 20 7946 0000']) assert.equal(w.raw(JSON.stringify({ action: 'start', phone })), good);
  assert.equal(w.texts.length, 1);
  assert.equal(new Set(w.slept).size, 1); // same wait too
});
test('unlisted numbers can never sign in, even with a right code', () => {
  const w = make();
  for (const phone of ['479-555-0199', '479-555-0103']) assert.deepEqual(w.call('check', { phone, code: w.twilio }), { ok: false, error: 'no_match' });
});
test('call option asks Twilio for a voice call', () => { const w = make(); w.call('start', { phone: A, call: true }); assert.equal(w.texts[0].Channel, 'call'); });
test('texts are limited per minute, per hour and per day', () => {
  const w = make(); w.call('start', { phone: A }); w.call('start', { phone: A }); assert.equal(w.texts.length, 1);
  for (let i = 0; i < 9; i++) { w.clock += MIN + 1; w.call('start', { phone: A }); } assert.equal(w.texts.length, 5);
  for (let i = 0; i < 200; i++) { w.clock += 6 * MIN; w.call('start', { phone: i % 2 ? A : '4795550102' }); } // 20 hours
  assert.equal(w.texts.length, 60);
});
test('five wrong codes lock that number, then it opens again', () => {
  const w = make(); w.call('start', { phone: A });
  for (let i = 0; i < 5; i++) assert.equal(w.call('check', { phone: A, code: '000000' }).ok, false);
  assert.equal(w.call('check', { phone: A, code: w.twilio }).ok, false);
  w.clock += 16 * MIN; assert.equal(w.call('check', { phone: A, code: w.twilio }).ok, true);
});
test('a member sees and opens only their own papers', () => {
  const w = make(), token = signIn(w), me = w.call('me', { token });
  assert.equal(me.name, 'Ann Example'); assert.deepEqual(me.files.map(f => f.id), ['FILE_ann_letter']);
  assert.equal(Buffer.from(w.call('file', { token, id: 'FILE_ann_letter' }).data, 'base64').toString(), '%PDF-1.4 test');
  assert.equal(w.call('file', { token, id: 'FILE_ben_bill01' }).error, 'not_found');
  assert.equal(w.call('file', { token: 'nope', id: 'FILE_ann_letter' }).error, 'signed_out');
  assert.ok(!JSON.stringify(w.props).includes(token)); // only a fingerprint is stored
});
test('sign-in ends on time, on sign out, and when a member is taken off the sheet', () => {
  const w = make(), short = signIn(w); w.clock += MIN * 2; const long = signIn(w, A, true); w.clock += DAY;
  assert.equal(w.call('me', { token: short }).error, 'signed_out'); assert.equal(w.call('me', { token: long }).ok, true);
  w.rows[1][3] = 'No'; assert.equal(w.call('me', { token: long }).error, 'signed_out'); w.rows[1][3] = 'Yes';
  w.call('signout', { token: long }); assert.equal(w.call('me', { token: long }).error, 'signed_out');
});
test('admin needs both the password and a fresh code', () => {
  const w = make(), code = w.code(w.SECRET);
  assert.equal(w.call('admin', { password: 'wrong', code }).ok, false);
  assert.equal(w.call('admin', { password: w.PASS, code: '000000' }).ok, false);
  assert.equal(w.call('admin', { password: w.PASS }).ok, false);
  const token = w.call('admin', { password: w.PASS, code }).token;
  assert.equal(w.call('me', { token }).links.length, 2);
  assert.equal(w.call('admin', { password: w.PASS, code }).ok, false); // used once already
  assert.equal(w.call('file', { token, id: 'FILE_ann_letter' }).ok, false);
});
test('admin locks after five misses', () => {
  const w = make(); for (let i = 0; i < 5; i++) w.call('admin', { password: 'x', code: '000000' });
  assert.equal(w.call('admin', { password: w.PASS, code: w.code(w.SECRET) }).ok, false);
  w.clock += 16 * MIN; assert.equal(w.call('admin', { password: w.PASS, code: w.code(w.SECRET) }).ok, true);
});
test('member sign-in never opens admin, and setup is refused to visitors', () => {
  const w = make(), token = signIn(w); assert.equal(w.call('me', { token }).admin, undefined);
  for (const f of ['saveAdmin', 'saveTwilio', 'checkTwilio', 'signEveryoneOut', 'unlockAll']) { assert.throws(() => w.ctx[f]('a', 'b', 'c'), /Not allowed/); assert.equal(w.call(f, {}).error, 'bad_request'); }
  assert.equal(JSON.parse(w.raw('not json')).error, 'server'); assert.equal(w.call('constructor', {}).error, 'bad_request');
});
test('a secret pasted twice is kept once', () => { const w = make(), s = 'a1'.repeat(15) + 'zz'; assert.equal(w.ctx.once_(s + s), s); assert.equal(w.ctx.once_(s), s); assert.equal(w.ctx.once_(s + 'b'.repeat(32)), s + 'b'.repeat(32)); });
