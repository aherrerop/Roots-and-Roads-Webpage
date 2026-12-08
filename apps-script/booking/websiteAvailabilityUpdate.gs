/******************************************************
 * WEBSITE AVAILABILITY
 * Lives in the BookingSheet Apps Script project. Serves the website's month
 * availability grid as JSON(P) (doGet ?ym=YYYY-MM), and hosts the project's single
 * doGet() — which also routes the admin remote-run and Viator auto-close endpoints.
 ******************************************************/

const WEBSITE_CONTROL_SPREADSHEET_ID = '1A8RrqIoWw-HpxCLDRGVJLcflja8tSGEOgaXd-2sSkLs';

const WEBSITE_TZ = 'Europe/Madrid';
const WEBSITE_CAPACITY = 20;
// Booking cutoff: an EMPTY tour (nobody signed up yet) stops taking website
// bookings this many hours before it starts — we don't commit to running an
// unstaffed tour for a single last-minute booking. A tour that ALREADY has guests
// is running (a guide is on it), so it keeps taking bookings right up to its start.
const WEBSITE_LEAD_HOURS = 3;

const WEBSITE_ACTIVE_BOOKING_SHEETS = [
  'English Tours',
  'German Tours',
  'Spanish Tours',
  'Italian Tours',
  'French Tours'
];

const WEBSITE_CONTROL_WEEKLY_TAB = 'Weekly_Schedule';
const WEBSITE_CONTROL_EXTRA_TAB = 'Website_Schedule';


// The project's single web-app entry point. Routes the admin + Viator endpoints first, then
// serves the month availability grid for ?ym=YYYY-MM as JSON (or JSONP with ?callback=).
function doGet(e) {
  const callback = String(e?.parameter?.callback || '').trim();
  const ym = String(e?.parameter?.ym || '').trim();

  // ---- ADMIN: remote-run hook for the Mobile Controls block in the ----
  // ---- Control sheet. Requires the ADMIN_KEY script property.       ----
  // GET ?admin=1&key=<ADMIN_KEY>&fn=runBookingSystem|runBookingAudit
  if (String(e?.parameter?.admin || '') === '1') {
    return websiteAdminRun_(e);
  }

  // ---- VIATOR AUTO-CLOSE: read-only, ADMIN_KEY-guarded data for the bot ----
  // GET ?closecheck=1&key=<ADMIN_KEY>[&hours=10]  |  ?viatorcode=1&key=<ADMIN_KEY>
  if (String(e?.parameter?.closecheck || '') === '1' ||
      String(e?.parameter?.viatorcode || '') === '1' ||
      String(e?.parameter?.viatoralert || '') === '1') {
    return viatorRespond_(e);
  }

  let payload;

  try {
    if (!/^\d{4}-\d{2}$/.test(ym)) {
      payload = { error: 'Bad ym. Use YYYY-MM' };
    } else {
      payload = {
        ym,
        days: websiteBuildMonthAvailability_(ym)
      };
    }
  } catch (err) {
    payload = {
      error: String(err?.message || err)
    };
  }

  if (callback) {
    return ContentService
      .createTextOutput(`${callback}(${JSON.stringify(payload)});`)
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}


// Build { "yyyy-MM-dd": [ { language, time, spotsLeft, available, status } ] } for a month:
// every scheduled slot on each day, with spots left (capacity - booked) and whether it is
// still open (not past the empty-tour booking cutoff and not full).
function websiteBuildMonthAvailability_(ym) {
  const scheduleSlots = websiteReadCombinedSchedule_();
  const bookedMap = websiteReadBookedGuestsMap_();

  const [year, month] = ym.split('-').map(Number);
  const daysInMonth = new Date(year, month, 0).getDate();
  const out = {};

  for (let day = 1; day <= daysInMonth; day++) {
    const dateObj = new Date(year, month - 1, day, 12, 0, 0);
    const iso = websiteDateKey_(dateObj);
    const weekday = Utilities.formatDate(dateObj, WEBSITE_TZ, 'EEEE');

    scheduleSlots.forEach(slot => {
      if (slot.day !== weekday) return;
      if (slot.activeFrom && dateObj < slot.activeFrom) return;
      if (slot.activeUntil && dateObj > slot.activeUntil) return;

      const key = websiteAvailabilityKey_(iso, slot.time, slot.language);
      const booked = Number(bookedMap.get(key) || 0);
      const spotsLeft = Math.max(0, WEBSITE_CAPACITY - booked);
      const closed = websiteClosedByCutoff_(dateObj, slot.time, booked);

      if (!out[iso]) out[iso] = [];

      out[iso].push({
        language: slot.language,
        time: slot.displayTime,
        spotsLeft,
        available: !closed && spotsLeft > 0,
        status: (!closed && spotsLeft > 0) ? 'AVAILABLE' : 'CLOSED'
      });
    });
  }

  Object.keys(out).forEach(iso => {
    out[iso].sort((a, b) => {
      const lang = a.language.localeCompare(b.language);
      if (lang !== 0) return lang;
      return websiteTimeToMinutes_(a.time) - websiteTimeToMinutes_(b.time);
    });
  });

  return out;
}


// The combined set of website tour slots: the Weekly_Schedule rules plus any Website_Schedule
// extra rows, as { day, time, displayTime, language, activeFrom, activeUntil }.
function websiteReadCombinedSchedule_() {
  const control = SpreadsheetApp.openById(WEBSITE_CONTROL_SPREADSHEET_ID);
  const slots = new Map();

  websiteReadWeeklyScheduleIntoMap_(control, slots);
  websiteReadWebsiteScheduleIntoMap_(control, slots);

  return Array.from(slots.values());
}


// Resolve the Weekly_Schedule columns by header name (robust to an inserted column like "Tour
// Type"), falling back to the legacy fixed positions.
function websiteWeeklyCols_(header) {
  const find = (re, fb) => {
    for (let i = 0; i < header.length; i++) {
      if (re.test(String(header[i] || '').toLowerCase().trim())) return i;
    }
    return fb;
  };
  const tourType = find(/tour\s*type/, -1);
  const s = tourType > -1 ? 1 : 0;
  return {
    day: find(/^day$/, 0), time: find(/^time$/, 1), language: find(/^language$/, 2),
    tourType: tourType,
    from: find(/active\s*from/, 4 + s), until: find(/active\s*unt/, 5 + s),
    private: find(/^private$/, 8 + s), hideWeb: find(/hide.*(web|site)/, 9 + s)
  };
}

// Add the public Weekly_Schedule tour slots into `slots`, skipping SF (a GYG add-on), private
// rows, and anything flagged "Hide from website".
function websiteReadWeeklyScheduleIntoMap_(control, slots) {
  const sh = control.getSheetByName(WEBSITE_CONTROL_WEEKLY_TAB);
  if (!sh || sh.getLastRow() < 2) return;

  const width = Math.max(sh.getLastColumn(), 11);
  const values = sh.getRange(1, 1, sh.getLastRow(), width).getValues();
  const display = sh.getRange(1, 1, sh.getLastRow(), width).getDisplayValues();
  const C = websiteWeeklyCols_(display[0] || []);

  for (let i = 1; i < display.length; i++) {
    const row = values[i], drow = display[i];
    const day = websiteClean_(drow[C.day]);
    const time = websiteNormalizeTime_(drow[C.time]);
    // SF ("Sagrada Família exterior") is a GetYourGuide add-on, never a public
    // website tour — skip it.
    if (C.tourType > -1 && /^\s*sf\b/i.test(websiteClean_(drow[C.tourType]))) continue;
    // Private rows are guide-availability slots, not bookable group tours, and must
    // never reach the website — skip on the Private flag OR the legacy "Private" label.
    const isPrivate = /^(1|true|yes|y|x)$/i.test(websiteClean_(C.private > -1 ? drow[C.private] : ''))
                      || /^private$/i.test(websiteClean_(drow[C.language]));
    if (isPrivate) continue;
    // "Hide from website": keep a slot on the availability sheet + portal but OFF the website.
    const hideFromWebsite = /^(1|true|yes|y|x|hide)$/i.test(websiteClean_(C.hideWeb > -1 ? drow[C.hideWeb] : ''));
    if (hideFromWebsite) continue;
    const language = websiteNormalizeLanguage_(drow[C.language]);
    if (!day || !time || !language) continue;

    const activeFrom = (C.from > -1 && row[C.from]) ? websiteDateOnly_(new Date(row[C.from])) : null;
    const activeUntil = (C.until > -1 && row[C.until]) ? websiteDateOnly_(new Date(row[C.until])) : null;
    const key = websiteScheduleKey_(day, time, language);
    if (!slots.has(key)) {
      slots.set(key, { day, time, displayTime: websiteDisplayTime_(time), language, activeFrom, activeUntil });
    }
  }
}


// Add the extra Website_Schedule rows (Day/Time/Language) into `slots`, for website-only tours
// that aren't in Weekly_Schedule.
function websiteReadWebsiteScheduleIntoMap_(control, slots) {
  const sh = control.getSheetByName(WEBSITE_CONTROL_EXTRA_TAB);
  if (!sh || sh.getLastRow() < 2) return;

  const display = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues();

  display.forEach(row => {
    const day = websiteClean_(row[0]);
    const time = websiteNormalizeTime_(row[1]);
    const language = websiteNormalizeLanguage_(row[2]);

    if (!day || !time || !language) return;

    const key = websiteScheduleKey_(day, time, language);

    if (!slots.has(key)) {
      slots.set(key, {
        day,
        time,
        displayTime: websiteDisplayTime_(time),
        language,
        activeFrom: null,
        activeUntil: null
      });
    }
  });
}


// Count booked guests per slot across every language Tours tab -> Map("date|H:mm|Language" ->
// total guests). Used both here and by the Viator close-check.
function websiteReadBookedGuestsMap_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const map = new Map();

  WEBSITE_ACTIVE_BOOKING_SHEETS.forEach(sheetName => {
    const sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) return;

    const values = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
    const display = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getDisplayValues();

    values.forEach((row, i) => {
      const guests = Number(row[2] || 0);
      const date = websiteNormalizeDate_(row[3]);
      const time = websiteNormalizeTime_(display[i][4]);
      const language = websiteSheetToLanguage_(sheetName);

      if (!guests || !date || !time || !language) return;

      const iso = websiteDateKey_(date);
      const key = websiteAvailabilityKey_(iso, time, language);

      map.set(key, Number(map.get(key) || 0) + guests);
    });
  });

  return map;
}


// Whether a slot is closed to website bookings: a past/started tour is always closed; a tour
// with guests sells to its start; an EMPTY tour closes WEBSITE_LEAD_HOURS before it starts.
function websiteClosedByCutoff_(dateObj, timeStr, booked) {
  // Build the tour's actual start moment (its day + its time).
  const start = websiteDateOnly_(dateObj);
  start.setHours(0, 0, 0, 0);
  start.setMinutes(websiteTimeToMinutes_(timeStr));

  const now = new Date();
  if (now >= start) return true;                 // started / in the past -> never bookable

  // A tour that already has guests is confirmed running (a guide is on it), so keep
  // selling it right up to the start. An EMPTY tour closes WEBSITE_LEAD_HOURS before
  // it starts, so we never take a lone last-minute booking for an unstaffed tour.
  if (Number(booked) > 0) return false;

  const cutoff = new Date(start.getTime() - WEBSITE_LEAD_HOURS * 60 * 60 * 1000);
  return now >= cutoff;
}


// Key for a schedule slot: "Day|H:mm|Language" (normalised).
function websiteScheduleKey_(day, time, language) {
  return [
    websiteClean_(day),
    websiteNormalizeTime_(time),
    websiteNormalizeLanguage_(language)
  ].join('|');
}


// Key for a dated slot: "yyyy-MM-dd|H:mm|Language" (normalised).
function websiteAvailabilityKey_(iso, time, language) {
  return [
    iso,
    websiteNormalizeTime_(time),
    websiteNormalizeLanguage_(language)
  ].join('|');
}


// Collapse runs of whitespace and trim.
function websiteClean_(v) {
  return String(v || '').replace(/\s+/g, ' ').trim();
}


// Map a language label in any supported spelling (incl. local-language forms) to the canonical
// English name; anything unrecognised falls back to English.
function websiteNormalizeLanguage_(v) {
  const s = websiteClean_(v).toLowerCase();

  if (s.includes('german') || s.includes('deutsch') || s.includes('aleman') || s.includes('alemán')) return 'German';
  if (s.includes('spanish') || s.includes('espanol') || s.includes('español') || s.includes('castellano')) return 'Spanish';
  if (s.includes('italian') || s.includes('italiano') || s.includes('italiana') || s.includes('italien')) return 'Italian';
  if (s.includes('french') || s.includes('français') || s.includes('francais') || s.includes('francese') || s.includes('frances')) return 'French';

  return 'English';
}


// Normalise a time value ("5:00 PM", "17:00", a Date) to 24h "H:mm".
function websiteNormalizeTime_(value) {
  if (value instanceof Date && !isNaN(value)) {
    return Utilities.formatDate(value, WEBSITE_TZ, 'H:mm');
  }

  const s = websiteClean_(value);
  if (!s) return '';

  const ampm = s.match(/^(\d{1,2})(?::(\d{2}))?\s*(AM|PM)$/i);
  if (ampm) {
    let hour = Number(ampm[1]);
    const minute = Number(ampm[2] || 0);
    const suffix = ampm[3].toUpperCase();

    if (suffix === 'PM' && hour !== 12) hour += 12;
    if (suffix === 'AM' && hour === 12) hour = 0;

    return `${hour}:${String(minute).padStart(2, '0')}`;
  }

  const simple = s.match(/^(\d{1,2}):(\d{2})$/);
  if (simple) return `${Number(simple[1])}:${simple[2]}`;

  return s;
}


// Format a time as 12h "h:mm AM/PM" for display.
function websiteDisplayTime_(time) {
  const t = websiteNormalizeTime_(time);
  const m = t.match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return t;

  let hour = Number(m[1]);
  const minute = m[2];
  const suffix = hour >= 12 ? 'PM' : 'AM';

  let h12 = hour % 12;
  if (h12 === 0) h12 = 12;

  return `${h12}:${minute} ${suffix}`;
}


// Minutes-past-midnight for a time (99999 if unparseable, so it sorts last).
function websiteTimeToMinutes_(time) {
  const t = websiteNormalizeTime_(time);
  const m = t.match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return 99999;

  return Number(m[1]) * 60 + Number(m[2]);
}


// Parse a date value (Date or string) to a noon Date, or null if unparseable.
function websiteNormalizeDate_(value) {
  if (value instanceof Date && !isNaN(value)) return websiteDateOnly_(value);

  const s = websiteClean_(value);
  if (!s) return null;

  const d = new Date(s);
  if (isNaN(d)) return null;

  return websiteDateOnly_(d);
}


// The same date pinned to noon (so date-only comparisons never trip over a DST/UTC edge).
function websiteDateOnly_(dateObj) {
  const d = new Date(dateObj);
  d.setHours(12, 0, 0, 0);
  return d;
}


// "yyyy-MM-dd" for a date, in the Madrid timezone.
function websiteDateKey_(dateObj) {
  return Utilities.formatDate(dateObj, WEBSITE_TZ, 'yyyy-MM-dd');
}


// The language a booking Tours tab is for ("German Tours" -> "German").
function websiteSheetToLanguage_(sheetName) {
  if (sheetName === 'German Tours') return 'German';
  if (sheetName === 'Spanish Tours') return 'Spanish';
  if (sheetName === 'Italian Tours') return 'Italian';
  if (sheetName === 'French Tours') return 'French';
  return 'English';
}


// Remote-run endpoint used by the Control sheet's Mobile Controls block. Only the two
// whitelisted booking functions can run, and only with the correct ADMIN_KEY (a Script
// Property in THIS project — set it to the same value as the Control project's ADMIN_KEY).
function websiteAdminRun_(e) {
  let out;
  try {
    const key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
    const given = String(e?.parameter?.key || '');
    const fn = String(e?.parameter?.fn || '');
    // The manual "Run booking audit" button forces a FULL re-read (the owner ran it
    // on purpose), bypassing the once-per-day downgrade that only trims EXTRA
    // scheduled audit firings.
    const allowed = {
      // The manual button must DO something every click — the gated fast poll (runBookingSystem)
      // returns "ok" but often no-ops off-schedule, so a click force-runs a FULL audit + reparse +
      // feed rebuild (same as the audit button), which re-reads every thread (incl. already-Processed
      // modifications) and lands any pending fix immediately.
      runBookingSystem: function () { runBookingAudit(true); return reparseActiveRowsFromEmail(); },
      // The owner's "Run booking audit" button now ALSO re-reads every active row from its
      // own confirmation email and rebuilds the Portal Feed — so a parser fix reaches the
      // portal via the button they already have (no editor, no key). Audit first
      // (recover/reconcile), then reparse (fix counts) which rebuilds the feed.
      runBookingAudit: function () { runBookingAudit(true); return reparseActiveRowsFromEmail(); },
      // Re-read every active row from its own confirmation email and rewrite the rows
      // whose guests/children the email now parses differently (idempotent, preserves
      // manual notes). This is how an existing row picks up a parser fix — e.g. a GYG
      // private that showed 1 person before the "Group up to N (K Persons)" fix.
      reparseActiveRowsFromEmail: reparseActiveRowsFromEmail
    };

    if (!key) out = { ok: false, error: 'ADMIN_KEY not configured' };
    else if (given !== key) out = { ok: false, error: 'Bad key' };
    else if (fn === 'trashBookingConfirmation') {
      // Guide-portal manual removal: trash the source confirmation so the booking
      // cannot be resurrected by reconcile. Takes a bookingId; returns the count.
      const n = trashBookingConfirmationById_(String(e?.parameter?.bookingId || ''));
      out = { ok: true, ran: fn, trashed: n };
    }
    else if (!allowed[fn]) out = { ok: false, error: 'Function not allowed: ' + fn };
    else { const result = allowed[fn](); out = { ok: true, ran: fn, result: result }; }
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}
