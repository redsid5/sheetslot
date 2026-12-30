/** In-memory stand-ins for the Google services SheetSlot uses. For tests and the demo only. */
function makeFakeGoogle(opts) {
  opts = opts || {};
  var zone = opts.zone || 'America/Chicago', sheets = {}, events = {}, mail = [], alerts = [], n = 0;
  var uuid = function () { return 'xxxxxxxx-xxxx-4xxx-axxx-xxxxxxxxxxxx'.replace(/x/g, function () { return Math.floor(Math.random() * 16).toString(16); }); };

  function sheet(name) {
    var data = [];
    return {
      data: data,
      getMaxRows: function () { return 1000; },
      setFrozenRows: function () {},
      getLastRow: function () { return data.length; },
      getDataRange: function () { return { getDisplayValues: function () {
        var w = Math.max.apply(null, data.map(function (r) { return r.length; }).concat(1));
        return data.map(function (r) { return Array.from({ length: w }, function (_, i) { return r[i] == null ? '' : String(r[i]); }); });
      } }; },
      getRange: function (r, c, h, w) {
        var range = {
          setNumberFormat: function () { return range; }, setFontWeight: function () { return range; },
          setValues: function (v) {
            if (v.length !== h || v.some(function (x) { return x.length !== w; })) throw new Error('Range size mismatch');
            v.forEach(function (row, i) { row.forEach(function (x, j) {
              if (/^=/.test(x)) throw new Error('FORMULA INJECTION: ' + x);
              while (data.length < r + i) data.push([]);
              data[r - 1 + i][c - 1 + j] = String(x);
            }); });
            return range;
          }
        };
        return range;
      }
    };
  }
  function parts(ms, tz) {
    var o = {};
    new Intl.DateTimeFormat('en-US', { timeZone: tz, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' })
      .formatToParts(ms).forEach(function (p) { o[p.type] = p.value; });
    return o;
  }
  function formatDate(d, tz, f) {
    var ms = +d, p = parts(ms, tz);
    if (f === 'Z') {
      var off = Math.round((Date.UTC(p.year, p.month - 1, p.day, p.hour, p.minute, p.second) - Math.floor(ms / 1000) * 1000) / 60000), a = Math.abs(off);
      return (off < 0 ? '-' : '+') + String(Math.floor(a / 60)).padStart(2, '0') + String(a % 60).padStart(2, '0');
    }
    if (f === 'yyyy-MM-dd') return p.year + '-' + p.month + '-' + p.day;
    if (f === 'yyyy-MM-dd HH:mm') return p.year + '-' + p.month + '-' + p.day + ' ' + p.hour + ':' + p.minute;
    if (f === "EEEE, MMMM d 'at' h:mm a") {
      return new Intl.DateTimeFormat('en-US', { timeZone: tz, weekday: 'long', month: 'long', day: 'numeric' }).format(ms) + ' at ' +
        new Intl.DateTimeFormat('en-US', { timeZone: tz, hour: 'numeric', minute: '2-digit' }).format(ms);
    }
    throw new Error('Unknown format ' + f);
  }
  function need(id) { if (!events[id]) throw new Error('API call to calendar.events failed with error: Not Found'); return events[id]; }

  var ss = {
    getSheetByName: function (x) { return sheets[x] || null; },
    insertSheet: function (x) { return (sheets[x] = sheet(x)); },
    getSpreadsheetTimeZone: function () { return zone; }, setSpreadsheetTimeZone: function (z) { zone = z; }
  };
  return {
    _: { sheets: sheets, events: events, mail: mail, alerts: alerts, badCalendars: {}, setZone: function (z) { zone = z; } },
    SpreadsheetApp: { getActiveSpreadsheet: function () { return ss; }, flush: function () {},
      getUi: function () { return { alert: function (m) { alerts.push(m); } }; } },
    Calendar: {
      Freebusy: { query: function (q) {
        var a = Date.parse(q.timeMin), b = Date.parse(q.timeMax), out = {}, self = this;
        q.items.forEach(function (i) {
          if (opts.bad && opts.bad[i.id]) { out[i.id] = { errors: [{ reason: 'notFound' }] }; return; }
          out[i.id] = { busy: Object.values(events).filter(function (e) { return e.cal === i.id && Date.parse(e.start.dateTime) < b && Date.parse(e.end.dateTime) > a; })
            .map(function (e) { return { start: e.start.dateTime, end: e.end.dateTime }; }) };
        });
        return { calendars: out };
      } },
      Events: {
        list: function () { return { timeZone: zone }; },
        insert: function (e, cal, o) {
          var id = 'ev' + (++n);
          events[id] = Object.assign({ id: id, cal: cal, status: 'confirmed' }, e, e.conferenceData ? { hangoutLink: 'https://meet.google.com/demo-link' } : {});
          return events[id];
        },
        get: function (cal, id) { return need(id); },
        patch: function (p, cal, id) { return Object.assign(need(id), p); },
        remove: function (cal, id) { need(id); delete events[id]; }
      }
    },
    Utilities: { formatDate: formatDate, getUuid: uuid },
    LockService: { getScriptLock: function () { return { tryLock: function () { return true; }, releaseLock: function () {} }; } },
    MailApp: { sendEmail: function (m) { mail.push(m); }, getRemainingDailyQuota: function () { return 100; } },
    Session: { getEffectiveUser: function () { return { getEmail: function () { return 'host@example.com'; } }; } },
    ScriptApp: {
      getService: function () { return { getUrl: function () { return 'https://example.com/book'; } }; },
      getProjectTriggers: function () { return []; },
      newTrigger: function () { return { timeBased: function () { return { everyHours: function () { return { create: function () {} }; } }; } }; }
    },
    HtmlService: { XFrameOptionsMode: { ALLOWALL: 1 }, createTemplateFromFile: function () {
      var t = { evaluate: function () { var o = { boot: t.boot }; ['setTitle', 'addMetaTag', 'setXFrameOptionsMode'].forEach(function (k) { o[k] = function () { return o; }; }); return o; } };
      return t;
    } }
  };
}
if (typeof module !== 'undefined') module.exports = makeFakeGoogle;
