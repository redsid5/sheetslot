/**
 * SheetSlot: a booking page that lives in a Google Sheet.
 *
 * Every function WITHOUT a trailing underscore can be called by anyone who
 * opens the booking page. Keep new helpers private: end the name with "_".
 */

var TABS_ = {
  settings: 'Settings',
  types: 'Meeting types',
  hours: 'Weekly hours',
  dates: 'Date changes',
  bookings: 'Bookings'
};
var DAYS_ = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
var B_ = { status: 0, type: 1, when: 2, name: 3, email: 4, answer: 5, meet: 6, made: 7,
  tz: 8, reminded: 9, start: 10, end: 11, event: 12, token: 13, linkedin: 14, post: 15 };
var MAX_RANGE_ = 45 * 86400000;

// ---------------------------------------------------------------- Sheet menu

function onOpen() {
  SpreadsheetApp.getUi().createMenu('SheetSlot')
    .addItem('1. Set up this sheet', 'setup')
    .addItem('2. Get my booking links', 'showLinks')
    .addToUi();
}

/** Adds missing tabs and the hourly reminder. Safe to run again. */
function setup() {
  var ui = SpreadsheetApp.getUi(); // throws for web visitors, so only the owner gets past here
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var zone = Calendar.Events.list('primary', { maxResults: 1 }).timeZone;
  var isNew = !ss.getSheetByName(TABS_.settings);
  if (isNew && zone) ss.setSpreadsheetTimeZone(zone);

  addTab_(ss, TABS_.settings, [
    ['Setting', 'Value', 'What it does'],
    ['Your name', 'Your name', 'Shown at the top of your booking page'],
    ['Intro', 'Pick a time that works for you.', 'One line under your name'],
    ['Send new bookings to', Session.getEffectiveUser().getEmail(), 'Blank = no email to you'],
    ['Put bookings on', 'primary', 'Calendar ID. "primary" is your main calendar'],
    ['Also avoid clashes with', '', 'More calendar IDs, separated by commas'],
    ['Reminder hours before', '24', 'Emails the guest. 0 = off'],
    ['Most new bookings per day', '20', 'Stops a spammer filling your calendar'],
    ['Most upcoming per guest', '3', 'Per email address'],
    ['Booking page link', '', 'Leave blank unless your links come out wrong'],
    ['Ask for LinkedIn', 'yes', 'yes = required, optional, or no']
  ]);
  addTab_(ss, TABS_.types, [
    ['Link name', 'Title', 'Minutes', 'Description', 'Where', 'Question for guest', 'Start every (min)',
      'Gap before (min)', 'Gap after (min)', 'Notice (hours)', 'Days ahead', 'Most per day', 'Show', 'Booking link'],
    ['intro', 'Quick intro', '15', 'A short first call.', 'Google Meet', '', '15', '0', '5', '4', '30', '', 'yes', ''],
    ['meeting', 'Meeting', '30', 'Time to go through one topic.', 'Google Meet', 'What would you like to cover?*',
      '30', '0', '10', '12', '45', '4', 'yes', ''],
    ['deep-dive', 'Working session', '60', 'Longer session. Bring what you are working on.', 'Google Meet',
      'What are we working on?*', '30', '10', '10', '24', '45', '2', 'yes', '']
  ]);
  addTab_(ss, TABS_.hours, [
    ['Day', 'From', 'To'],
    ['Monday', '9:00', '12:00'], ['Monday', '13:00', '17:00'],
    ['Tuesday', '9:00', '12:00'], ['Tuesday', '13:00', '17:00'],
    ['Wednesday', '9:00', '12:00'], ['Wednesday', '13:00', '17:00'],
    ['Thursday', '9:00', '12:00'], ['Thursday', '13:00', '17:00'],
    ['Friday', '9:00', '12:00']
  ]);
  addTab_(ss, TABS_.dates, [['Date (YYYY-MM-DD)', 'From (blank = day off)', 'To']]);
  addTab_(ss, TABS_.bookings, [['Status', 'Meeting', 'When', 'Guest', 'Email', 'Answer', 'Meet link', 'Booked at',
    'Guest time zone', 'Reminder', 'Start (ms)', 'End (ms)', 'Event ID', 'Token', 'LinkedIn', 'Post to read']]);

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendReminders') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendReminders').timeBased().everyHours(1).create();

  ui.alert('Ready. Next: fill in Settings, Meeting types and Weekly hours, then in the script editor choose ' +
    'Deploy > New deployment > Web app. Your hours use this time zone: ' + ss.getSpreadsheetTimeZone());
}

/** Writes each booking link next to its meeting type. */
function showLinks() {
  var ui = SpreadsheetApp.getUi();
  var url = pageUrl_();
  if (!url) {
    ui.alert('No booking page yet. In the script editor choose Deploy > New deployment > Web app, then try again.');
    return;
  }
  var sheet = tab_(TABS_.types);
  rows_(TABS_.types).forEach(function (r, i) {
    if (r[0]) sheet.getRange(i + 2, 14, 1, 1).setValues([[url + '?e=' + slug_(r[0])]]);
  });
  ui.alert('Your main link:\n' + url + '\n\nLinks for each meeting type are in the last column of "' + TABS_.types + '".');
}

function addTab_(ss, name, rows) {
  if (ss.getSheetByName(name)) return;
  var sheet = ss.insertSheet(name);
  sheet.getRange(1, 1, sheet.getMaxRows(), rows[0].length).setNumberFormat('@'); // text, so 9:00 stays 9:00
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange(1, 1, 1, rows[0].length).setFontWeight('bold');
  sheet.setFrozenRows(1);
}

// ------------------------------------------------------------- Reading the sheet

function tab_(name) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('Missing tab "' + name + '". Run SheetSlot > Set up this sheet.');
  return sheet;
}

/** Rows under the header as trimmed text. Position i is always sheet row i + 2. */
function rows_(name) {
  return tab_(name).getDataRange().getDisplayValues().slice(1).map(function (r) {
    return r.map(function (c) { return String(c).trim(); });
  });
}

function settings_() {
  var s = {};
  rows_(TABS_.settings).forEach(function (r) { s[r[0]] = r[1] || ''; });
  return s;
}

function slug_(text) {
  return String(text || '').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
}

function num_(text, fallback) {
  var n = parseFloat(text);
  return isFinite(n) && n >= 0 ? n : fallback;
}

function types_() {
  return rows_(TABS_.types).filter(function (r) {
    return slug_(r[0]) && num_(r[2], 0) >= 5 && (r[12] || 'yes').toLowerCase() !== 'no';
  }).map(function (r) {
    var minutes = Math.round(num_(r[2], 30));
    return {
      slug: slug_(r[0]), title: r[1] || r[0], minutes: minutes, description: r[3], where: r[4],
      question: r[5].replace(/\*$/, '').trim(), required: /\*$/.test(r[5]),
      every: Math.max(5, Math.round(num_(r[6], minutes))),
      before: num_(r[7], 0), after: num_(r[8], 0), noticeHours: num_(r[9], 4),
      daysAhead: Math.min(365, num_(r[10], 30)), maxPerDay: Math.floor(num_(r[11], 0)),
      hidden: (r[12] || '').toLowerCase() === 'hidden'
    };
  });
}

function findType_(slug) {
  return types_().filter(function (t) { return t.slug === slug; })[0] || null;
}

/** What a visitor may see about a meeting type. */
function publicType_(t) {
  return { slug: t.slug, title: t.title, minutes: t.minutes, description: t.description, where: t.where,
    question: t.question, required: t.required, daysAhead: t.daysAhead };
}

function window_(from, to) {
  var a = parseTime_(from), b = parseTime_(to);
  return a === null || b === null || b <= a ? null : [a, b];
}

function hours_() {
  var out = {};
  rows_(TABS_.hours).forEach(function (r) {
    var w = window_(r[1], r[2]);
    DAYS_.forEach(function (d, i) {
      if (w && r[0].length > 2 && d.toLowerCase().indexOf(r[0].toLowerCase()) === 0) (out[i] = out[i] || []).push(w);
    });
  });
  return out;
}

function overrides_() {
  var out = {};
  rows_(TABS_.dates).forEach(function (r) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(r[0])) return;
    out[r[0]] = out[r[0]] || [];
    var w = window_(r[1], r[2]);
    if (w) out[r[0]].push(w);
  });
  return out;
}

function zone_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
}

function offsets_(zone) {
  var days = {};
  function look(ms) {
    var z = Utilities.formatDate(new Date(ms), zone, 'Z'); // "-0600"
    return (z.charAt(0) === '-' ? -1 : 1) * (Number(z.slice(1, 3)) * 60 + Number(z.slice(3, 5)));
  }
  return function (ms) {
    var d = Math.floor(ms / DAY_);
    if (!(d in days)) {
      var a = look(d * DAY_);
      days[d] = a === look((d + 1) * DAY_) ? a : null; // null = clocks change that day
    }
    return days[d] === null ? look(ms) : days[d];
  };
}

function bookings_() {
  return rows_(TABS_.bookings).map(function (r, i) {
    return { row: i + 2, status: r[B_.status], type: r[B_.type], name: r[B_.name], email: r[B_.email],
      meet: r[B_.meet], made: r[B_.made], tz: r[B_.tz], reminded: r[B_.reminded], start: Number(r[B_.start]),
      end: Number(r[B_.end]), event: r[B_.event], token: r[B_.token],
      linkedin: r[B_.linkedin] || '', post: r[B_.post] || '' };
  }).filter(function (b) { return b.token; });
}

function findBooking_(token) {
  if (!/^[a-f0-9]{64}$/.test(String(token))) return null;
  return bookings_().filter(function (b) { return b.token === token; })[0] || null;
}

function publicBooking_(b) {
  return { token: b.token, slug: b.type, start: b.start, end: b.end, name: b.name, email: b.email, meet: b.meet,
    status: b.status, linkedin: b.linkedin };
}

// ---------------------------------------------------------------- Availability

function busy_(settings, from, to) {
  var ids = [settings['Put bookings on'] || 'primary']
    .concat((settings['Also avoid clashes with'] || '').split(','))
    .map(function (s) { return s.trim(); })
    .filter(function (s, i, all) { return s && all.indexOf(s) === i; });
  var res = Calendar.Freebusy.query({
    timeMin: new Date(from).toISOString(),
    timeMax: new Date(to).toISOString(),
    items: ids.map(function (id) { return { id: id }; })
  });
  var out = [];
  ids.forEach(function (id) {
    var cal = res.calendars[id];
    // If a calendar can't be read, show no times rather than risk a double booking.
    if (!cal || (cal.errors && cal.errors.length)) throw new Error('Cannot read calendar "' + id + '".');
    (cal.busy || []).forEach(function (b) { out.push([Date.parse(b.start), Date.parse(b.end)]); });
  });
  return out;
}

function openSlots_(type, from, to, settings, ignoreToken) {
  var zone = zone_(), perDay = {};
  bookings_().forEach(function (b) {
    if (b.status !== 'Booked' || b.type !== type.slug || b.token === ignoreToken) return;
    var key = Utilities.formatDate(new Date(b.start), zone, 'yyyy-MM-dd');
    perDay[key] = (perDay[key] || 0) + 1;
  });
  var pad = (type.minutes + type.before + type.after) * MIN_;
  return computeSlots_({
    type: type, from: from, to: to, now: Date.now(), hours: hours_(), overrides: overrides_(),
    busy: busy_(settings, from - pad, to + pad), perDay: perDay, offsetAt: offsets_(zone)
  });
}

// -------------------------------------------------- Called by the booking page

function doGet(e) {
  var p = (e && e.parameter) || {};
  var boot;
  try {
    var s = settings_(), all = types_(), booking = p.manage ? findBooking_(p.manage) : null;
    var slug = booking ? booking.type : slug_(p.e);
    boot = {
      host: s['Your name'], intro: s['Intro'], zone: zone_(), linkedin: askLinkedIn_(s),
      types: all.filter(function (t) { return !t.hidden || t.slug === slug; }).map(publicType_),
      slug: slug, booking: booking && publicBooking_(booking), badLink: !!p.manage && !booking
    };
  } catch (err) {
    console.error(err);
    boot = { host: '', intro: '', types: [], down: true };
  }
  var page = HtmlService.createTemplateFromFile('Booking');
  page.boot = JSON.stringify(boot).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029');
  return page.evaluate()
    .setTitle(boot.host ? 'Book time with ' + boot.host : 'Book a time')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function apiSlots(slug, from, to, token) {
  return safely_(function () {
    var type = findType_(slug);
    if (!type) throw userError_('This meeting type is no longer available.');
    from = Number(from); to = Number(to);
    if (!(to > from) || to - from > MAX_RANGE_) throw userError_('That date range is not valid.');
    return { slots: openSlots_(type, from, to, settings_(), token) };
  });
}

function apiBook(input) {
  return safely_(function () {
    input = input || {};
    var type = findType_(input.slug), start = Number(input.start);
    var name = clean_(input.name, 100).replace(/\s+/g, ' '), email = clean_(input.email, 254).toLowerCase();
    var answer = clean_(input.answer, 1000), tz = guestZone_(input.tz);
    if (input.website) throw userError_('Could not book that time.'); // hidden field that only bots fill in
    if (!type) throw userError_('This meeting type is no longer available.');
    if (!name) throw userError_('Add your name.');
    if (!/^[^\s@<>"',;]+@[^\s@<>"',;]+\.[^\s@<>"',;]+$/.test(email)) throw userError_('Check your email address.');
    var ask = askLinkedIn_(settings_()), linkedin = profileUrl_(input.linkedin), post = postUrl_(input.post);
    if (ask === 'no') linkedin = post = '';
    if (ask !== 'no' && (ask === 'yes' || clean_(input.linkedin, 300)) && !linkedin) throw userError_('Check your LinkedIn. It is the part after linkedin.com/in/ in your profile link.');
    if (ask !== 'no' && clean_(input.post, 500) && !post) throw userError_('The post link should be a linkedin.com link. You can also leave it empty.');
    if (type.question && type.required && !answer) throw userError_('Answer the question to continue.');

    return locked_(function () {
      var s = settings_(), now = Date.now(), zone = zone_();
      var today = Utilities.formatDate(new Date(now), zone, 'yyyy-MM-dd');
      var past = bookings_();
      if (past.filter(function (b) { return b.made.slice(0, 10) === today; }).length >= num_(s['Most new bookings per day'], 20)) {
        throw userError_('No more bookings can be taken today. Please try again tomorrow.');
      }
      if (past.filter(function (b) { return b.status === 'Booked' && b.start > now && b.email === email; }).length >=
          num_(s['Most upcoming per guest'], 3)) {
        throw userError_('You already have the most bookings allowed at once.');
      }
      requireOpen_(type, start, s);

      var token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').toLowerCase();
      var end = start + type.minutes * MIN_, meet = /google meet/i.test(type.where);
      var details = [answer && type.question ? type.question + '\n' + answer : '', linkedin && 'LinkedIn: ' + linkedin,
        post && 'Read first: ' + post, type.description,
        'Change or cancel: ' + pageUrl_() + '?manage=' + token].filter(String).join('\n\n');
      var event = {
        summary: type.title + ': ' + name + ' and ' + s['Your name'],
        description: escape_(details), // Calendar shows descriptions as HTML
        start: { dateTime: new Date(start).toISOString() },
        end: { dateTime: new Date(end).toISOString() },
        attendees: [{ email: email, displayName: name }]
      };
      if (meet) {
        event.conferenceData = { createRequest: { requestId: token.slice(0, 32),
          conferenceSolutionKey: { type: 'hangoutsMeet' } } };
      } else if (type.where) {
        event.location = type.where;
      }
      var cal = s['Put bookings on'] || 'primary';
      var made = Calendar.Events.insert(event, cal, { conferenceDataVersion: 1, sendUpdates: 'all' });

      var row = [];
      row[B_.status] = 'Booked'; row[B_.type] = type.slug; row[B_.when] = stamp_(start, zone);
      row[B_.name] = name; row[B_.email] = email; row[B_.answer] = answer; row[B_.meet] = made.hangoutLink || '';
      row[B_.made] = stamp_(now, zone); row[B_.tz] = tz; row[B_.reminded] = ''; row[B_.start] = start;
      row[B_.end] = end; row[B_.event] = made.id; row[B_.token] = token;
      row[B_.linkedin] = linkedin; row[B_.post] = post;
      try {
        var sheet = tab_(TABS_.bookings);
        sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setNumberFormat('@').setValues([row.map(cell_)]);
        SpreadsheetApp.flush();
      } catch (err) {
        Calendar.Events.remove(cal, made.id, { sendUpdates: 'all' });
        throw err;
      }
      tellHost_(s, 'New booking: ' + name + ', ' + stamp_(start, zone),
        type.title + '\n' + long_(start, zone) + '\n\n' + name + '\n' + email +
        (answer ? '\n\n' + (type.question || 'Answer') + '\n' + answer : '') +
        (linkedin ? '\n\nBefore you meet\nProfile: ' + linkedin + '\nWhat they post: ' + linkedin + '/recent-activity/all/' : '') +
        (post ? '\nThey want you to read: ' + post : ''));
      return { booking: publicBooking_(findBooking_(token)) };
    });
  });
}

function apiReschedule(token, newStart) {
  return safely_(function () {
    return locked_(function () {
      var b = upcoming_(token), type = findType_(b.type), s = settings_(), zone = zone_(), start = Number(newStart);
      if (!type) throw userError_('This meeting type is no longer available.');
      requireOpen_(type, start, s, token);
      var end = start + type.minutes * MIN_;
      Calendar.Events.patch({ start: { dateTime: new Date(start).toISOString() },
        end: { dateTime: new Date(end).toISOString() } }, s['Put bookings on'] || 'primary', b.event, { sendUpdates: 'all' });
      set_(b, 'start', start); set_(b, 'end', end); set_(b, 'when', stamp_(start, zone)); set_(b, 'reminded', '');
      SpreadsheetApp.flush();
      tellHost_(s, 'Moved: ' + b.name + ', now ' + stamp_(start, zone),
        type.title + '\nWas: ' + long_(b.start, zone) + '\nNow: ' + long_(start, zone));
      return { booking: publicBooking_(findBooking_(token)) };
    });
  });
}

function apiCancel(token) {
  return safely_(function () {
    return locked_(function () {
      var b = upcoming_(token), s = settings_();
      try {
        Calendar.Events.remove(s['Put bookings on'] || 'primary', b.event, { sendUpdates: 'all' });
      } catch (err) {
        if (!gone_(err)) throw err; // already deleted in Calendar is fine
      }
      set_(b, 'status', 'Cancelled');
      SpreadsheetApp.flush();
      tellHost_(s, 'Cancelled: ' + b.name + ', ' + stamp_(b.start, zone_()), b.name + ' (' + b.email + ') cancelled.');
      return { booking: publicBooking_(findBooking_(token)) };
    });
  });
}

// ------------------------------------------------------------------ Reminders

/** Runs hourly. Reads the live event first, so moved or deleted meetings are handled. */
function sendReminders() {
  safely_(function () {
    return locked_(function () {
      var s = settings_(), lead = num_(s['Reminder hours before'], 24) * 3600000, now = Date.now(), zone = zone_();
      if (!lead) return {};
      bookings_().forEach(function (b) {
        if (b.status !== 'Booked' || b.reminded || b.end < now || b.start - now > lead) return;
        var ev = null;
        try {
          ev = Calendar.Events.get(s['Put bookings on'] || 'primary', b.event);
        } catch (err) {
          if (!gone_(err)) { console.error(err); return; }
        }
        if (!ev || ev.status === 'cancelled') { set_(b, 'status', 'Cancelled'); return; }
        var start = Date.parse(ev.start.dateTime || ''), end = Date.parse(ev.end.dateTime || '');
        if (start && start !== b.start) {
          set_(b, 'start', start); set_(b, 'end', end); set_(b, 'when', stamp_(start, zone));
          b.start = start;
        }
        if (b.start <= now || b.start - now > lead) return;
        // Booked inside the reminder window: the invite just arrived, so don't email twice.
        if (b.made > stamp_(b.start - lead, zone)) { set_(b, 'reminded', 'not needed'); return; }
        if (MailApp.getRemainingDailyQuota() < 1) return;
        MailApp.sendEmail({
          to: b.email, name: s['Your name'],
          subject: 'Reminder: ' + s['Your name'] + ', ' + long_(b.start, b.tz),
          body: 'Hi ' + b.name + ',\n\nYou are meeting ' + s['Your name'] + ' on ' + long_(b.start, b.tz) + ' (' + b.tz + ').' +
            (b.meet ? '\n\nJoin: ' + b.meet : '') + '\n\nChange or cancel: ' + pageUrl_() + '?manage=' + b.token
        });
        set_(b, 'reminded', 'sent');
      });
      return {};
    });
  });
}

// -------------------------------------------------------------- Small helpers

function pageUrl_() {
  return settings_()['Booking page link'] || ScriptApp.getService().getUrl() || '';
}

function requireOpen_(type, start, settings, token) {
  if (!isFinite(start) || openSlots_(type, start, start + 1, settings, token).indexOf(start) < 0) {
    throw userError_('That time was just taken. Pick another one.');
  }
}

function upcoming_(token) {
  var b = findBooking_(token);
  if (!b) throw userError_('This booking link is not valid.');
  if (b.status !== 'Booked') throw userError_('This booking is already cancelled.');
  if (b.start <= Date.now()) throw userError_('This meeting has already started.');
  return b;
}

function set_(b, column, value) {
  tab_(TABS_.bookings).getRange(b.row, B_[column] + 1, 1, 1).setValues([[cell_(value)]]);
}

/** Text for a cell. A leading space stops guest input being run as a formula. */
function cell_(value) {
  var s = String(value);
  return /^[=+\-@\t\r]/.test(s) ? ' ' + s : s;
}

function clean_(value, max) {
  return String(value == null ? '' : value).replace(/[\u0000-\u0008\u000b-\u001f]/g, ' ').trim().slice(0, max);
}

function escape_(s) {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>');
}

function askLinkedIn_(s) {
  var v = (s['Ask for LinkedIn'] || 'yes').toLowerCase();
  return v === 'no' || v === 'optional' ? v : 'yes';
}

/** Profile link or bare handle -> clean profile link, or ''. */
function profileUrl_(text) {
  var s = clean_(text, 300), m = /^(?:https?:\/\/)?(?:[a-z]{2,3}\.)?linkedin\.com\/in\/([^\/?#\s]+)/i.exec(s);
  var handle = m ? m[1] : s.replace(/^@/, '');
  try { handle = decodeURIComponent(handle); } catch (err) { return ''; }
  return /^[\p{L}\p{N}\p{M}_-]{3,100}$/u.test(handle) ? 'https://www.linkedin.com/in/' + encodeURIComponent(handle) : '';
}

/** Only links to LinkedIn itself, so a booking can't smuggle in another site. */
function postUrl_(text) {
  var m = /^(?:https?:\/\/)?(?:[a-z]{2,3}\.)?linkedin\.com\/((?:posts|feed\/update|pulse)\/[^\s<>"'?#]+)/i.exec(clean_(text, 500));
  return m ? 'https://www.linkedin.com/' + m[1] : '';
}

function guestZone_(tz) {
  return /^[A-Za-z0-9_+\-\/]{1,60}$/.test(String(tz)) ? String(tz) : 'UTC';
}

function stamp_(ms, zone) { return Utilities.formatDate(new Date(ms), zone, 'yyyy-MM-dd HH:mm'); }
function long_(ms, zone) { return Utilities.formatDate(new Date(ms), zone, "EEEE, MMMM d 'at' h:mm a"); }
function gone_(err) { return /not found|deleted|\b404\b|\b410\b/i.test(String(err && err.message)); }

function tellHost_(s, subject, body) {
  var to = s['Send new bookings to'];
  if (!to) return;
  try {
    MailApp.sendEmail({ to: to, subject: subject, body: body });
  } catch (err) {
    console.error(err); // the booking itself is already saved
  }
}

function locked_(work) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw userError_('Busy right now. Try again in a moment.');
  try { return work(); } finally { lock.releaseLock(); }
}

function userError_(message) {
  var e = new Error(message);
  e.forUser = true;
  return e;
}

/** Visitors see our own messages. Anything unexpected is logged, not shown. */
function safely_(work) {
  try {
    var out = work();
    out.ok = true;
    return out;
  } catch (err) {
    if (!err.forUser) console.error(err);
    return { ok: false, error: err.forUser ? err.message : 'Something went wrong. Please try again.' };
  }
}
