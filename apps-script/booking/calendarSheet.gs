/* ============================ SHAREABLE TOURS CALENDAR ============================

   A standalone Google Sheet called "Calendar" — a week-grid of GUESTS PER SHIFT by
   LANGUAGE — that a manager shares (view-only link) with guides to ask availability.

   WHY A SEPARATE SHEET (and not a portal tab):
   • Guides who ask-for-availability do NOT have portal logins. A view-only link is the
     only thing they can open. A portal tab lives behind the token login + would expose
     the manager controls and guest PII.
   • A calendar needs a WIDE horizon (weeks). The portal deliberately loads only ~3 days
     to stay fast, so building weeks live on every open would reintroduce the slowness we
     removed. Pre-building the wide grid in the background keeps that heavy read OFF the
     portal's request path. A portal "Calendar" tab (phase 2) can then just LOAD this.

   ONE-WAY PROJECTION: written here from the Portal Feed (the SAME source the capacity
   alarm reads), NEVER read back by the portal. So it is not a second source of truth —
   if this sheet is wrong or stale, nothing else is affected; the next rebuild fixes it.

   NO GUEST PII — ever. Only date / time / language / head-count go in. That is what
   makes the view-only link safe to share, the same reason the Guide_3h / Guide_SF
   availability sheets are public on purpose.

   RED = FULL. A shift at/over the full-tour cap (fullTourCount_ >= 20, the same rule as
   the portal's red "Full" outline and the 2nd-guide alarm) gets a red cell, so a guide
   scanning the sheet sees which tours already need a second guide.

   SETUP (once): a manager runs setupCalendar() — it creates the sheet, shares it
   view-only, installs a 30-min refresh trigger, builds it once, and returns the link.
   After that it self-updates in the background.
*/

const RNR_CAL = {
  TITLE: 'Roots & Roads — Tours Calendar',
  TAB: 'Calendar',
  HORIZON_DAYS: 14,                 // how many days ahead the grid covers (2 weeks)
  ID_PROP: 'CALENDAR_SHEET_ID',     // Script Property holding the Calendar spreadsheet id
  REFRESH_MIN: 30,                  // background rebuild cadence (a planning calendar is not real-time)
  // The shared R&R Drive folder (same one the cross-account stamp uses) so the Calendar
  // lives beside the rest of the system rather than loose in the account root.
  FOLDER_ID: '1j67tTXm_xvDoxPvfSa4r_7coHgT16Di8',
  // Fixed language order + flag, so rows read the same every rebuild.
  LANG_ORDER: ['English', 'Spanish', 'French', 'German', 'Italian'],
  FLAG: { english: '🇬🇧', spanish: '🇪🇸', french: '🇫🇷', german: '🇩🇪', italian: '🇮🇹' }
};

/* ----- small date/time helpers (local, so this file has no cross-file date deps) ----- */
// Today as yyyy-MM-dd in the script's timezone (matches the feed's date keys).
function calToday_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
// yyyy-MM-dd + n days.
function calAddDays_(key, n) {
  const p = String(key).split('-');
  const d = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
  d.setDate(d.getDate() + Number(n || 0));
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
// A "10:30" / "3:00 PM" time string -> minutes since midnight, for sorting rows.
function calMinutes_(time) {
  const m = String(time).match(/(\d{1,2}):(\d{2})\s*(AM|PM)?/i);
  if (!m) return 0;
  let h = Number(m[1]); const mi = Number(m[2]); const ap = (m[3] || '').toUpperCase();
  if (ap === 'PM' && h < 12) h += 12;
  if (ap === 'AM' && h === 12) h = 0;
  return h * 60 + mi;
}
// Column header for a date key, e.g. "Wed 10/12".
function calDayLabel_(key) {
  const p = String(key).split('-');
  const d = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'EEE d/M');
}

/* PURE grid builder — takes raw Portal Feed value rows (array of arrays, using
   RNR.PORTAL_FEED_HEADERS column order) and returns the matrix pieces the renderer
   needs. Kept pure (no Sheet / Drive calls) so it is unit-testable.
   Returns { dates:[yyyy-MM-dd...], rows:[{key,minutes,language,variant,label}...],
             cell: { rowKey: { dateKey: {people, adults, children} } } }. */
function calendarGridFromRows_(rows, today, horizonDays) {
  const maxKey = calAddDays_(today, horizonDays);
  const cell = {}; const rowMeta = {};
  (rows || []).forEach(r => {
    const type = String(r[15] || '').trim().toLowerCase();
    const dateKey = feedYmd_(r[0]);
    const time = normalizeTime_(r[1]);
    const language = String(r[2] || '').trim();
    if (!dateKey || !time || !language) return;
    if (dateKey < today || dateKey > maxKey) return;
    const source = String(r[7] || '').trim();
    const isSf = bookingIsSfExtSource_(source);
    const isPriv = !isSf && /privat/i.test(String(r[10] || ''));
    if (isPriv) return;                                   // private = its own group, no cap; off the grid
    const variant = isSf ? 'SF' : '3h';
    const minutes = calMinutes_(time);
    const rk = minutes + '|' + language.toLowerCase() + '|' + variant;
    if (!rowMeta[rk]) {
      const flag = RNR_CAL.FLAG[language.toLowerCase()] || '';
      rowMeta[rk] = {
        key: rk, minutes, language, variant,
        label: time + '  ' + (flag ? flag + ' ' : '') + language + (variant === 'SF' ? ' · Sagrada' : '')
      };
    }
    const byDate = cell[rk] || (cell[rk] = {});
    const c = byDate[dateKey] || (byDate[dateKey] = { people: 0, adults: 0, children: 0 });
    // A 0-person 'shift' placeholder marks that the slot EXISTS (so an empty regular
    // slot still shows a cell, = availability to offer) without adding head-count.
    if (type !== 'shift') {
      c.adults += Number(r[5] || 0) || 0;
      c.children += Number(r[6] || 0) || 0;
      c.people = c.adults + c.children;
    }
  });
  // Dates = every day across the horizon (calendar-like; empty days show blank cells).
  const dates = [];
  for (let i = 0; i <= Number(horizonDays); i++) dates.push(calAddDays_(today, i));
  // Rows sorted by time, then the fixed language order, then 3h before SF.
  const langIdx = l => { const i = RNR_CAL.LANG_ORDER.indexOf(l); return i < 0 ? 99 : i; };
  const rows2 = Object.keys(rowMeta).map(k => rowMeta[k]).sort((a, b) =>
    (a.minutes - b.minutes) || (langIdx(a.language) - langIdx(b.language)) ||
    (a.variant === b.variant ? 0 : a.variant === '3h' ? -1 : 1));
  return { dates, rows: rows2, cell };
}

// Read the live Portal Feed and build the grid.
function calendarGrid_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(RNR.SHEETS.PORTAL_FEED);
  const H = RNR.PORTAL_FEED_HEADERS;
  const rows = (sh && sh.getLastRow() >= 2) ? sh.getRange(2, 1, sh.getLastRow() - 1, H.length).getValues() : [];
  return calendarGridFromRows_(rows, calToday_(), RNR_CAL.HORIZON_DAYS);
}

// Create the Calendar spreadsheet if it does not exist yet; remember its id.
function ensureCalendarSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty(RNR_CAL.ID_PROP);
  if (id) { try { SpreadsheetApp.openById(id); return id; } catch (e) { id = ''; } }
  const ss = SpreadsheetApp.create(RNR_CAL.TITLE);
  id = ss.getId();
  try {                                                   // move into the shared R&R folder (best-effort)
    const f = DriveApp.getFileById(id);
    DriveApp.getFolderById(RNR_CAL.FOLDER_ID).addFile(f);
    DriveApp.getRootFolder().removeFile(f);
  } catch (e) { logError_('calendar: move to folder failed', e, ''); }
  props.setProperty(RNR_CAL.ID_PROP, id);
  return id;
}

// Install the background refresh trigger once.
function ensureCalendarTrigger_() {
  const has = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'rebuildCalendarSheet');
  if (!has) ScriptApp.newTrigger('rebuildCalendarSheet').timeBased().everyMinutes(RNR_CAL.REFRESH_MIN).create();
}

/* Rebuild the Calendar sheet from scratch (idempotent): wipe it, write the grid, and
   paint FULL shifts red. Safe to run as often as the trigger likes. */
function rebuildCalendarSheet() {
  const id = ensureCalendarSpreadsheet_();
  const ss = SpreadsheetApp.openById(id);
  let sh = ss.getSheetByName(RNR_CAL.TAB);
  if (!sh) { sh = ss.getSheets()[0]; sh.setName(RNR_CAL.TAB); }
  sh.clear();
  sh.clearFormats();

  const g = calendarGrid_();
  const cap = Number(RNR.TOUR_FULL_THRESHOLD) || 20;
  const nCols = g.dates.length + 1;

  // Title + "updated" + legend (rows 1–2), then a header row, then the grid.
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'EEE d MMM, HH:mm');
  const header = ['Shift \\ Day'].concat(g.dates.map(calDayLabel_));
  const matrix = [header];
  const fullCells = [];                                   // {r,c} (1-based) to paint red
  g.rows.forEach((row, ri) => {
    const line = [row.label];
    g.dates.forEach((dk, ci) => {
      const c = (g.cell[row.key] || {})[dk];
      if (!c) { line.push(''); return; }                 // no shift that day
      line.push(c.people);                               // head-count (adults + children)
      if (fullTourCount_(c.adults, c.children) >= cap) fullCells.push({ r: ri + 2 + 3, c: ci + 2 });
    });
    matrix.push(line);
  });

  // Layout: row1 title, row2 updated/legend, row3 blank, row4 header, row5+ data.
  sh.getRange(1, 1).setValue(RNR_CAL.TITLE + '  —  guests per shift (view only)')
    .setFontSize(13).setFontWeight('bold');
  sh.getRange(2, 1).setValue('Updated ' + stamp + '   ·   red = full (20+, needs a 2nd guide)   ·   number = guests');
  sh.getRange(2, 1).setFontColor('#6b7280');
  const top = 4;                                          // header row index
  sh.getRange(top, 1, matrix.length, nCols).setValues(matrix);
  sh.getRange(top, 1, 1, nCols).setFontWeight('bold').setBackground('#1a2b49').setFontColor('#ffffff');
  sh.getRange(top + 1, 1, Math.max(1, g.rows.length), 1).setFontWeight('bold');   // row labels bold
  // Center the numbers; widen the label column.
  if (g.rows.length) sh.getRange(top + 1, 2, g.rows.length, g.dates.length).setHorizontalAlignment('center');
  sh.setColumnWidth(1, 190);
  for (let c = 2; c <= nCols; c++) sh.setColumnWidth(c, 58);
  // Paint FULL cells red (fill + red border) — matches the portal's red "Full" outline.
  fullCells.forEach(fc => {
    sh.getRange(fc.r, fc.c).setBackground('#fdecec').setFontColor('#c0392b').setFontWeight('bold')
      .setBorder(true, true, true, true, false, false, '#dc2626', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  });
  sh.setFrozenRows(top);
  sh.setFrozenColumns(1);
  return { ok: true, id: id, shifts: g.rows.length, days: g.dates.length, full: fullCells.length };
}

// Spreadsheet menu so a manager sets up / refreshes the Calendar with a tap — no
// script editor. Shows the shareable link in a dialog. The simple onOpen only builds
// the menu (no auth); the heavy work runs on the click (full auth, after approval).
function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('📅 Calendar')
      .addItem('Set up / refresh shareable Calendar', 'setupCalendarUI_')
      .addToUi();
  } catch (e) { /* not a bound context */ }
}
function setupCalendarUI_() {
  const r = setupCalendar();
  try {
    SpreadsheetApp.getUi().alert('Shareable Calendar ready',
      'View-only link (send this to guides):\n\n' + r.url +
      '\n\n' + r.shifts + ' shifts × ' + r.days + ' days. Refreshes automatically every ' +
      RNR_CAL.REFRESH_MIN + ' minutes. No guest names or phones are on it.',
      SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) { /* no UI (ran headless) — link is in the execution log */ }
}

/* ONE-TAP SETUP (a manager runs this once): create the Calendar, share it view-only,
   install the refresh trigger, build it, and return the shareable link. */
function setupCalendar() {
  const id = ensureCalendarSpreadsheet_();
  // Share: anyone with the link can VIEW (no guest PII on the sheet, so this is safe).
  try { DriveApp.getFileById(id).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
  catch (e) { logError_('calendar: setSharing failed', e, ''); }
  ensureCalendarTrigger_();
  const built = rebuildCalendarSheet();
  const url = 'https://docs.google.com/spreadsheets/d/' + id + '/edit';
  Logger.log('Calendar ready → ' + url + '  (view-only link; ' + built.shifts + ' shifts × ' + built.days + ' days)');
  return { ok: true, url: url, sharing: 'anyone with link: view', shifts: built.shifts, days: built.days };
}
