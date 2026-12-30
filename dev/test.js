// node --test dev/test.js
const test = require('node:test'), assert = require('node:assert/strict'), fs = require('fs'), vm = require('vm'), path = require('path');
const makeFakeGoogle = require('./fake-google.js');
const read = f => fs.readFileSync(path.join(__dirname, '../src', f), 'utf8');
const plain = x => JSON.parse(JSON.stringify(x));

function app({ now = '2027-01-04T12:00:00Z', ...opts } = {}) { // a Monday, 6:00 in Chicago
  const g = makeFakeGoogle(opts), clock = { now: Date.parse(now) };
  class FakeDate extends Date { constructor(...a) { a.length ? super(...a) : super(clock.now); } static now() { return clock.now; } }
  const ctx = vm.createContext({ ...g, Date: FakeDate, console: { error() {} } });
  vm.runInContext(read('Slots.gs') + '\n' + read('Code.gs'), ctx);
  ctx.setup();
  const set = (tab, r, c, v) => g._.sheets[tab].getRange(r, c, 1, 1).setValues([[v]]);
  return { ...ctx, ctx, g: g._, clock, set };
}
const at = s => Date.parse(s);
const slots = (a, slug, from, to) => { const r = a.ctx.apiSlots(slug, at(from), at(to)); assert.ok(r.ok, r.error); return plain(r.slots).map(s => new Date(s).toISOString()); };
const guest = (o = {}) => ({ slug: 'meeting', start: at('2027-01-05T15:00:00Z'), name: 'Ana', email: 'ana@example.com', answer: 'Hi', linkedin: 'ana-lopez', tz: 'Europe/Paris', ...o });

test('reads the ways people type times', () => {
  const { ctx } = app();
  for (const [t, v] of [['9:00', 540], ['09:00', 540], ['9am', 540], ['5:30 PM', 1050], ['12am', 0], ['12 pm', 720], ['24:00', 1440], ['25:00', null], ['noon', null], ['', null]])
    assert.equal(ctx.parseTime_(t), v, t);
});
test('offers weekly hours in host time, with the lunch gap', () => {
  const s = slots(app(), 'meeting', '2027-01-05T00:00Z', '2027-01-06T00:00Z');
  assert.equal(s[0], '2027-01-05T15:00:00.000Z'); // 9:00 Chicago
  assert.equal(s.length, 14);
  assert.ok(!s.includes('2027-01-05T18:00:00.000Z'));
});
test('weekends and days off are closed; changed hours replace the weekly ones', () => {
  const a = app();
  assert.equal(slots(a, 'meeting', '2027-01-09T06:00Z', '2027-01-11T06:00Z').length, 0);
  a.set('Date changes', 2, 1, '2027-01-05');
  assert.equal(slots(a, 'meeting', '2027-01-05T06:00Z', '2027-01-06T06:00Z').length, 0);
  a.set('Date changes', 2, 2, '10am'); a.set('Date changes', 2, 3, '11am');
  assert.deepEqual(slots(a, 'meeting', '2027-01-05T06:00Z', '2027-01-06T06:00Z'), ['2027-01-05T16:00:00.000Z', '2027-01-05T16:30:00.000Z']);
});
test('9:00 stays 9:00 when the clocks change', () => {
  const a = app({ now: '2027-03-10T12:00:00Z' });
  assert.equal(slots(a, 'meeting', '2027-03-12T06:00Z', '2027-03-13T06:00Z')[0], '2027-03-12T15:00:00.000Z'); // CST
  assert.equal(slots(a, 'meeting', '2027-03-15T05:00Z', '2027-03-16T05:00Z')[0], '2027-03-15T14:00:00.000Z'); // CDT
});
test('skips times that do not exist on the spring change day', () => {
  const a = app({ now: '2027-03-10T12:00:00Z' });
  a.set('Weekly hours', 11, 1, 'Sunday'); a.set('Weekly hours', 11, 2, '1:00'); a.set('Weekly hours', 11, 3, '4:00');
  assert.deepEqual(slots(a, 'meeting', '2027-03-14T00:00Z', '2027-03-15T00:00Z'),
    ['07:00', '07:30', '08:00', '08:30'].map(t => `2027-03-14T${t}:00.000Z`)); // 1:00, 1:30, 3:00, 3:30
});
test('works for a half-hour time zone', () => {
  const a = app({ zone: 'Asia/Kolkata' });
  assert.equal(slots(a, 'meeting', '2027-01-05T18:30Z', '2027-01-06T18:30Z')[0], '2027-01-06T03:30:00.000Z');
});
test('notice and days-ahead limits hold', () => {
  const a = app();
  assert.equal(slots(a, 'meeting', '2027-01-04T00:00Z', '2027-01-05T00:00Z')[0], undefined); // 12h notice: from 18:00 Chicago
  assert.equal(slots(a, 'meeting', '2027-02-19T00:00Z', '2027-03-19T00:00Z').length, 0);
});
test('avoids calendar clashes and the gap after a meeting', () => {
  const a = app();
  a.set('Settings', 6, 2, 'work@example.com');
  a.g.events.x = { cal: 'work@example.com', start: { dateTime: '2027-01-05T16:00:00Z' }, end: { dateTime: '2027-01-05T16:30:00Z' } };
  const s = slots(a, 'meeting', '2027-01-05T06:00Z', '2027-01-06T06:00Z');
  assert.ok(s.includes('2027-01-05T15:00:00.000Z'));
  assert.ok(!s.includes('2027-01-05T15:30:00.000Z')); // its 10 min gap would overlap
  assert.ok(!s.includes('2027-01-05T16:00:00.000Z'));
  assert.ok(s.includes('2027-01-05T16:30:00.000Z'));
});
test('an unreadable calendar shows an error, not open times', () => {
  const a = app({ bad: { 'typo@example.com': true } });
  a.set('Settings', 6, 2, 'typo@example.com');
  assert.equal(a.ctx.apiSlots('meeting', at('2027-01-05'), at('2027-01-06')).ok, false);
  assert.equal(a.ctx.apiBook(guest()).ok, false);
});
test('books once, invites the guest, tells the host', () => {
  const a = app(), r = a.ctx.apiBook(guest());
  assert.ok(r.ok, r.error);
  const ev = Object.values(a.g.events)[0];
  assert.equal(ev.attendees[0].email, 'ana@example.com');
  assert.match(ev.description, new RegExp('manage=' + r.booking.token));
  assert.equal(r.booking.meet, 'https://meet.google.com/demo-link');
  assert.equal(a.g.mail[0].to, 'host@example.com');
  const again = a.ctx.apiBook(guest({ email: 'b@example.com' }));
  assert.equal(again.ok, false); assert.match(again.error, /just taken/);
  assert.equal(Object.keys(a.g.events).length, 1);
});
test('refuses times that were never offered', () => {
  const a = app();
  for (const start of [at('2027-01-05T15:07:00Z'), at('2027-01-05T08:00:00Z'), at('2020-01-01T15:00:00Z'), NaN, 'x', undefined])
    assert.equal(a.ctx.apiBook(guest({ start })).ok, false);
});
test('bad input and bots are refused', () => {
  const a = app();
  for (const o of [{ name: ' ' }, { email: 'nope' }, { email: 'a@b.c, d@e.f' }, { answer: '' }, { website: 'x' }, { slug: 'nope' }, { linkedin: '' }, { linkedin: 'https://evil.com/in/ana' }, { post: 'https://evil.com/posts/1' }, { post: 'https://linkedin.com.evil.com/posts/1' }])
    assert.equal(a.ctx.apiBook(guest(o)).ok, false, JSON.stringify(o));
  assert.equal(a.ctx.apiBook().ok, false);
});
test('guest text cannot become a formula or HTML', () => {
  const a = app(), r = a.ctx.apiBook(guest({ name: '=IMPORTXML("x")', answer: '<img src=x>' }));
  assert.ok(r.ok, r.error);
  assert.ok(!Object.values(a.g.events)[0].description.includes('<img'));
  const boot = a.ctx.doGet({ parameter: { manage: r.booking.token } }).boot;
  assert.ok(!boot.includes('<'));
});
test('limits per day, per guest and per meeting type', () => {
  const a = app(), day = h => at(`2027-01-05T${h}:00Z`);
  for (const h of ['15:00', '16:00', '17:00']) assert.ok(a.ctx.apiBook(guest({ start: day(h) })).ok);
  assert.match(a.ctx.apiBook(guest({ start: day('19:00') })).error, /most bookings/);
  assert.ok(a.ctx.apiBook(guest({ start: day('19:00'), email: 'b@example.com' })).ok);
  assert.equal(slots(a, 'meeting', '2027-01-05T06:00Z', '2027-01-06T06:00Z').length, 0); // most per day = 4
  a.set('Settings', 8, 2, '4');
  assert.match(a.ctx.apiBook(guest({ start: at('2027-01-06T15:00:00Z'), email: 'c@example.com' })).error, /today/);
});
test('move and cancel', () => {
  const a = app(), t = a.ctx.apiBook(guest()).booking.token, to = at('2027-01-06T15:00:00Z');
  const m = a.ctx.apiReschedule(t, to);
  assert.ok(m.ok, m.error); assert.equal(m.booking.start, to);
  assert.equal(Object.values(a.g.events)[0].start.dateTime, '2027-01-06T15:00:00.000Z');
  assert.equal(a.ctx.apiCancel(t).booking.status, 'Cancelled');
  assert.equal(Object.keys(a.g.events).length, 0);
  assert.equal(a.ctx.apiCancel(t).ok, false);
  assert.equal(a.ctx.apiCancel('0'.repeat(64)).ok, false);
  assert.ok(slots(a, 'meeting', '2027-01-06T06:00Z', '2027-01-07T06:00Z').includes('2027-01-06T15:00:00.000Z'));
});
test('cancel still works if the host already deleted the event', () => {
  const a = app(), t = a.ctx.apiBook(guest()).booking.token;
  delete a.g.events.ev1;
  assert.ok(a.ctx.apiCancel(t).ok);
});
test('reminder goes once, in guest time, and follows a moved meeting', () => {
  const a = app(); a.ctx.apiBook(guest({ start: at('2027-01-07T15:00:00Z') })); a.g.mail.length = 0;
  a.ctx.sendReminders(); assert.equal(a.g.mail.length, 0);
  a.g.events.ev1.start.dateTime = '2027-01-08T15:00:00Z'; a.g.events.ev1.end.dateTime = '2027-01-08T15:30:00Z';
  a.clock.now = at('2027-01-06T16:00:00Z'); a.ctx.sendReminders(); assert.equal(a.g.mail.length, 0);
  a.clock.now = at('2027-01-07T16:00:00Z'); a.ctx.sendReminders(); a.ctx.sendReminders();
  assert.equal(a.g.mail.length, 1);
  assert.match(a.g.mail[0].body, /Friday, January 8 at 4:00 PM \(Europe\/Paris\)/);
});
test('no reminder for a late booking or a deleted event', () => {
  const a = app(); a.ctx.apiBook(guest()); a.ctx.apiBook(guest({ start: at('2027-01-07T15:00:00Z') })); a.g.mail.length = 0;
  delete a.g.events.ev2;
  a.clock.now = at('2027-01-04T15:30:00Z'); a.ctx.sendReminders();
  assert.equal(a.g.mail.length, 1); // booked 27 h ahead, so ev1 is reminded
  a.clock.now = at('2027-01-06T16:00:00Z'); a.ctx.sendReminders();
  assert.equal(a.g.mail.length, 1);
  assert.equal(a.ctx.bookings_()[1].status, 'Cancelled');
  const b = app(); b.ctx.apiBook(guest({ slug: 'intro', start: at('2027-01-04T20:00:00Z') })); b.g.mail.length = 0;
  b.clock.now += 3600000; b.ctx.sendReminders(); assert.equal(b.g.mail.length, 0);
});
test('hidden types open only by direct link; setup twice changes nothing', () => {
  const a = app(); a.set('Meeting types', 2, 13, 'hidden');
  const list = p => JSON.parse(a.ctx.doGet({ parameter: p }).boot).types.map(t => t.slug);
  assert.deepEqual(list({}), ['meeting', 'deep-dive']);
  assert.ok(list({ e: 'intro' }).includes('intro'));
  const before = JSON.stringify(a.g.sheets.Settings.data); a.ctx.setup();
  assert.equal(JSON.stringify(a.g.sheets.Settings.data), before);
});
test('only the intended functions are open to visitors', () => {
  const names = [...(read('Code.gs') + read('Slots.gs')).matchAll(/^function (\w+)/gm)].map(m => m[1]).filter(n => !n.endsWith('_'));
  assert.deepEqual(names.sort(), ['apiBook', 'apiCancel', 'apiReschedule', 'apiSlots', 'doGet', 'onOpen', 'sendReminders', 'setup', 'showLinks']);
});
test('LinkedIn: any usual way of writing it, passed on to the host', () => {
  const { ctx } = app(), want = 'https://www.linkedin.com/in/ana-lopez';
  for (const x of ['ana-lopez', '@ana-lopez', 'linkedin.com/in/ana-lopez', 'https://www.linkedin.com/in/ana-lopez/?utm=1', 'https://uk.linkedin.com/in/ana-lopez'])
    assert.equal(ctx.profileUrl_(x), want, x);
  assert.equal(ctx.profileUrl_('josé-ñ'), ctx.profileUrl_('linkedin.com/in/jos%C3%A9-%C3%B1'));
  assert.equal(ctx.profileUrl_('%'), '');
  const a = app(), r = a.ctx.apiBook(guest({ post: 'https://www.linkedin.com/posts/ana-lopez_hello-123?x=1' }));
  assert.ok(r.ok, r.error);
  assert.match(a.g.mail[0].body, /in\/ana-lopez\/recent-activity\/all\//);
  assert.match(a.g.mail[0].body, /read: https:\/\/www\.linkedin\.com\/posts\/ana-lopez_hello-123$/);
});
test('LinkedIn can be optional or off', () => {
  const a = app(); a.set('Settings', 11, 2, 'optional');
  assert.ok(a.ctx.apiBook(guest({ linkedin: '' })).ok);
  a.set('Settings', 11, 2, 'no');
  const r = a.ctx.apiBook(guest({ start: at('2027-01-06T15:00:00Z') }));
  assert.ok(r.ok, r.error); assert.equal(r.booking.linkedin, '');
});
