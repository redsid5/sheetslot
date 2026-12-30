// node dev/build-demo.js  ->  docs/index.html (the real page and server code on fake Google services)
const fs = require('fs'), path = require('path');
const read = f => fs.readFileSync(path.join(__dirname, '..', f), 'utf8');
const server = `<script>
(function () {
${read('dev/fake-google.js')}
var G = makeFakeGoogle({ zone: 'America/Chicago' });
var SpreadsheetApp = G.SpreadsheetApp, Calendar = G.Calendar, Utilities = G.Utilities, LockService = G.LockService, MailApp = G.MailApp,
  Session = G.Session, ScriptApp = G.ScriptApp, HtmlService = G.HtmlService;
${read('src/Slots.gs')}
${read('src/Code.gs')}
setup();
G._.sheets.Settings.getRange(2, 2, 1, 1).setValues([['Alex Demo']]);
G._.sheets.Settings.getRange(3, 2, 1, 1).setValues([['This is a demo with a made-up calendar. Nothing is sent.']]);
for (var i = 0; i < 40; i++) { // some made-up busy time
  var t = Math.floor(Date.now() / DAY_) * DAY_ + i * DAY_ + (15 + (i * 5) % 7) * 3600000;
  Calendar.Events.insert({ start: { dateTime: new Date(t).toISOString() }, end: { dateTime: new Date(t + 5400000).toISOString() } }, 'primary');
}
window.DEMO_BOOT = JSON.parse(doGet({ parameter: {} }).boot);
var api = { apiSlots: apiSlots, apiBook: apiBook, apiReschedule: apiReschedule, apiCancel: apiCancel };
function runner(ok) {
  var r = { withSuccessHandler: function (f) { return runner(f); }, withFailureHandler: function () { return r; } };
  Object.keys(api).forEach(function (k) { r[k] = function () {
    var a = JSON.parse(JSON.stringify([].slice.call(arguments)));
    setTimeout(function () { ok(JSON.parse(JSON.stringify(api[k].apply(null, a)))); }, 250);
  }; });
  return r;
}
window.google = { script: { run: runner() } };
})();
</script>
<script>`;
const html = read('src/Booking.html').replace('<meta charset="utf-8">', '<meta charset="utf-8">\n<title>SheetSlot Demo</title>\n<meta name="description" content="Demo of a free booking page like Calendly. Slide along a ruler of the day to pick a time, introduce yourself in a short letter with your LinkedIn, then move or cancel the booking. Plain black and white, with a made-up calendar.">\n<meta name="viewport" content="width=device-width, initial-scale=1">')
  .replace('<script>\nvar BOOT', () => server + '\nvar BOOT').replace('<?!= boot ?>', 'window.DEMO_BOOT');
fs.writeFileSync(path.join(__dirname, '../docs/index.html'), html);
