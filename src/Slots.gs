/**
 * Slot maths. No Google services in this file, so it runs in plain Node too.
 * Times are epoch milliseconds. Hours are minutes after midnight, host time.
 */

var MIN_ = 60000;
var DAY_ = 86400000;

/** "9:00", "09:00", "5pm", "5:30 PM" -> minutes after midnight, or null. */
function parseTime_(text) {
  var m = /^(\d{1,2})(?::(\d{2}))?(?::\d{2})?\s*([ap])?\.?m?\.?$/i.exec(String(text).trim());
  if (!m) return null;
  var h = Number(m[1]), min = Number(m[2] || 0);
  if (min > 59) return null;
  if (m[3]) {
    if (h < 1 || h > 12) return null;
    h = (h % 12) + (m[3].toLowerCase() === 'p' ? 12 : 0);
  }
  var total = h * 60 + min;
  return total <= 1440 ? total : null;
}

/** Host-local calendar date of an instant, as a UTC-midnight number. */
function localDay_(ms, offsetAt) {
  return Math.floor((ms + offsetAt(ms) * MIN_) / DAY_) * DAY_;
}

function dayKey_(day) {
  return new Date(day).toISOString().slice(0, 10);
}

/** Host wall-clock time -> instant. Null when clocks skip over that time. */
function wallToUtc_(day, minutes, offsetAt) {
  var wall = day + minutes * MIN_;
  var t = wall - offsetAt(wall) * MIN_;
  t = wall - offsetAt(t) * MIN_;
  return t + offsetAt(t) * MIN_ === wall ? t : null;
}

/**
 * Open start times in [from, to).
 *  type      {minutes, every, before, after, noticeHours, daysAhead, maxPerDay}
 *  hours     {0..6: [[startMin, endMin], ...]}   0 = Sunday
 *  overrides {'YYYY-MM-DD': [[startMin, endMin], ...]}   [] = day off
 *  busy      [[startMs, endMs], ...]
 *  perDay    {'YYYY-MM-DD': bookings already made for this type}
 *  offsetAt  (ms) -> host UTC offset in minutes
 */
function computeSlots_(o) {
  var type = o.type, out = {}, length = type.minutes * MIN_;
  var first = Math.max(o.from, o.now + type.noticeHours * 3600000);
  var last = Math.min(o.to, o.now + type.daysAhead * DAY_);
  if (first >= last) return [];

  var endDay = localDay_(last, o.offsetAt);
  for (var day = localDay_(first, o.offsetAt); day <= endDay; day += DAY_) {
    var key = dayKey_(day);
    if (type.maxPerDay && (o.perDay[key] || 0) >= type.maxPerDay) continue;
    var windows = o.overrides[key] || o.hours[new Date(day).getUTCDay()] || [];
    windows.forEach(function (w) {
      for (var m = w[0]; m + type.minutes <= w[1]; m += type.every) {
        var t = wallToUtc_(day, m, o.offsetAt);
        if (t === null || t < first || t >= last) continue;
        var a = t - type.before * MIN_, b = t + length + type.after * MIN_;
        var clash = o.busy.some(function (x) { return x[0] < b && x[1] > a; });
        if (!clash) out[t] = true;
      }
    });
  }
  return Object.keys(out).map(Number).sort(function (x, y) { return x - y; });
}
