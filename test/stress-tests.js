/* ===== STRESS TEST — try to BREAK the portal =====
   Adversarial sequences against the REAL functions: double-taps, stale /
   cross-device saves, undo->re-checkin, malformed feed rows, private/regular
   collisions, garbage inputs. Bundled with mock.js + control/*.gs. If any of
   these fails, we found a real bug. */
let pass = 0, fail = 0;
const check = (l, c, g) => { if (c) { pass++; console.log('PASS  ' + l); } else { fail++; console.log('FAIL  ' + l + '  (got: ' + JSON.stringify(g) + ')'); } };
const dayKey = o => { const d = new Date(); d.setDate(d.getDate() + o); return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); };
const BOOK_ID = PORTAL.BOOKING_SHEET_ID;
const DATE = dayKey(0);

// --- Control: guides across languages (Albert manager) + empty weekly.
const control = new __mock.MockSS('control'); SpreadsheetApp._active = control;
control.insertSheet('Guides').getRange(1, 1, 5, 11).setValues([
  ['Guide', 'Active?', 'Seniority', 'English', 'German', 'Spanish', 'French', 'Italian', 'Manager', 'Email', 'Password'],
  ['Albert', true, 2, true, false, false, false, false, true, 'a@x.com', 'pw'],
  ['Carlos', true, 1, true, false, false, false, false, false, 'c@x.com', 'pw'],
  ['Francesca', true, 2, false, false, false, false, true, false, 'f@x.com', 'pw'],
  ['Inactive', false, 9, true, false, false, false, false, false, 'i@x.com', 'pw']]);
control.insertSheet('Weekly_Schedule').getRange(1, 1, 1, 7).setValues([
  ['Day', 'Time', 'Language', 'Guides needed', 'Active from', 'Active until', 'Guide']]);

// --- BookingSheet with a Portal Feed (16 cols) + English tab.
const booking = new __mock.MockSS('booking'); __mock.SS_BY_ID[BOOK_ID] = booking;
const FH = ['Date', 'Time', 'Language', 'Name', 'Phone', 'Adults', 'Children', 'Source', 'Income', 'Booking ID', 'Notes', 'Manager note', 'Checked-in', 'Check-in time', 'Guide', 'Type'];
const feed = booking.insertSheet('Portal Feed');
feed.getRange(1, 1, 1, 16).setValues([FH]);
feed.getRange(2, 1, 4, 16).setValues([
  [DATE, '10:00 AM', 'English', 'Alice', '+1', 2, 0, 'GetYourGuide', 30, 'B-A', '', '', '', '', '', 'booking'],
  [DATE, '10:00 AM', 'English', 'Bob', '+1', 1, 0, 'Guruwalk', 6, 'B-B', '', '', '', '', '', 'booking'],
  [DATE, '5:00 PM', 'English', 'Vip', '+1', 4, 0, 'GetYourGuide', 99.98, 'B-P', 'Private', '', '', '', '', 'booking'],
  [DATE, '5:00 PM', 'English', 'Reg', '+1', 2, 0, 'GetYourGuide', 30, 'B-R', '', '', '', '', '', 'booking']]);

// --- Ledger with Rates.
const ledger = new __mock.MockSS('ledger'); __mock.SS_BY_ID['LEDSTRESS'] = ledger; __mock.PROPS['LEDGER_ID'] = 'LEDSTRESS';
ledger.insertSheet('Rates').getRange(1, 1, 6, 2).setValues([
  ['Setting', 'Value'],
  ['Paid tour — we owe guide (€ per checked-in person)', 10],
  ['Free tour — guide owes us (€ per checked-in person)', 6],
  ['Paid sources (comma separated)', 'Viator, GetYourGuide, Airbnb'],
  ['Free tour commission — guruwalk (€ per checked-in person)', 4.7],
  ['Paid private - we owe guide (€ per private tour)', 75]]);

const token = makeToken_('Albert');
const save = (bId, lang, time, guests, guide, priv, source) => apiSave_({ token: token, data: JSON.stringify({
  dateKey: DATE, time: time, timeLabel: time, day: '', language: lang, guide: guide || 'Carlos',
  bookings: [{ bookingId: bId, source: source || 'GetYourGuide', name: bId, phone: '+1', guests: guests, children: 0, income: 30, isPrivate: !!priv, manualNote: '', checked: true, checkedIn: guests }] }) });
const tours = () => apiTours_({ token: token, days: 45 });
const bookingOf = (r, time, id) => { const s = (r.allTours || []).find(x => x.dateKey === DATE && x.time === time && x.language === 'English' && (time === '17:00' ? true : true)); return null; };
const findBk = (r, time, id, priv) => {
  const ss = (r.allTours || []).filter(x => x.dateKey === DATE && x.time === time && x.language === 'English' && (priv === undefined || !!x.isPrivate === !!priv));
  for (const s of ss) { const b = (s.bookings || []).find(b => b.bookingId === id); if (b) return b; }
  return null;
};

console.log('=== STRESS: check-in durability ===');
__RRX = {};
// 1. Double-tap: same booking checked in twice.
save('B-A', 'English', '10:00', 2);
save('B-A', 'English', '10:00', 2);
let led = readLedgerForGuides_(['Carlos']);
check('double-tap check-in makes ONE ledger row (no duplicate)', Object.keys(led.checkins).filter(k => k.indexOf('B-A') !== -1).length === 1, Object.keys(led.checkins));

// 2. Stale cross-device save omits B-A -> must NOT wipe it.
apiSave_({ token: token, data: JSON.stringify({ dateKey: DATE, time: '10:00', language: 'English', guide: 'Carlos',
  bookings: [{ bookingId: 'B-B', source: 'Guruwalk', name: 'Bob', phone: '+1', guests: 1, children: 0, income: 6, isPrivate: false, checked: true, checkedIn: 1 }] }) });
led = readLedgerForGuides_(['Carlos']);
check('a save that omits an earlier check-in does NOT wipe it', Object.keys(led.checkins).some(k => k.indexOf('B-A') !== -1), Object.keys(led.checkins));
check('the later check-in is also there', Object.keys(led.checkins).some(k => k.indexOf('B-B') !== -1), Object.keys(led.checkins));

// 3. The feed-only portal shows both check-ins.
__RRX = {};
let r = tours();
check('portal (feed-only) shows B-A checked in', (findBk(r, '10:00', 'B-A') || {}).checked === true, findBk(r, '10:00', 'B-A'));
check('portal shows B-B checked in', (findBk(r, '10:00', 'B-B') || {}).checked === true, findBk(r, '10:00', 'B-B'));

// 4. Undo B-A, then re-check-in -> works, still one row.
apiUncheckin_({ token: token, bookingId: 'B-A' });
led = readLedgerForGuides_(['Carlos']);
check('undo removes B-A from the ledger', !Object.keys(led.checkins).some(k => k.indexOf('B-A') !== -1), Object.keys(led.checkins));
__RRX = {}; r = tours();
check('portal shows B-A NOT checked after undo', (findBk(r, '10:00', 'B-A') || {}).checked === false, findBk(r, '10:00', 'B-A'));
save('B-A', 'English', '10:00', 2);
led = readLedgerForGuides_(['Carlos']);
check('re-check-in after undo works, still ONE row', Object.keys(led.checkins).filter(k => k.indexOf('B-A') !== -1).length === 1, Object.keys(led.checkins));

// 5. SAFETY NET (cannot-miss), feed-authoritative model: the manager read no longer
//    unions the live ledger on every poll (that was the ~3s cost). The feed carries
//    every check-in (apiSave_ writes M/N), so the normal poll is feed-only. If the feed
//    ever LOSES a check-in (a dropped/overwritten feed write), it is not shown on the very
//    next poll — but the hourly reconcilePortalFeed_ (ledger -> feed) re-adds it. Prove
//    BOTH halves: the loss is not masked, AND reconcile recovers it.
__RRX = {};
apiAssign_({ token: token, dateKey: DATE, time: '10:00', language: 'English', isPrivate: '', guide: 'Carlos', force: '1' });
save('B-A', 'English', '10:00', 2, 'Carlos');
writeFeedUncheckin_('B-A');                 // simulate the feed transiently losing the check-in
__RRX = {}; r = tours();
check('a feed that lost a check-in is feed-authoritative on the next poll (no per-load ledger union)', (findBk(r, '10:00', 'B-A') || {}).checked === false, findBk(r, '10:00', 'B-A'));
reconcilePortalFeed_();                     // the net: the periodic ledger -> feed reconcile
__RRX = {}; r = tours();
check('reconcilePortalFeed_ re-adds the ledger check-in to the feed (cannot-miss net recovers it)', (findBk(r, '10:00', 'B-A') || {}).checked === true, findBk(r, '10:00', 'B-A'));
// clean up: unassign so later sections start neutral
apiAssign_({ token: token, dateKey: DATE, time: '10:00', language: 'English', isPrivate: '', guide: '', force: '1' });

console.log('=== STRESS: one multi-guest save mirrors EVERY check-in to the feed (batch write) ===');
__RRX = {};
apiSave_({ token: token, data: JSON.stringify({ dateKey: DATE, time: '10:00', timeLabel: '10:00', language: 'English', guide: 'Carlos',
  bookings: [
    { bookingId: 'B-A', source: 'GetYourGuide', name: 'Alice', phone: '+1', guests: 2, children: 0, income: 30, isPrivate: false, checked: true, checkedIn: 2 },
    { bookingId: 'B-B', source: 'Guruwalk', name: 'Bob', phone: '+1', guests: 1, children: 0, income: 6, isPrivate: false, checked: true, checkedIn: 1 }
  ] }) });
__RRX = {}; r = tours();
check('both bookings from ONE save read back checked-in via the feed',
  (findBk(r, '10:00', 'B-A') || {}).checked === true && (findBk(r, '10:00', 'B-B') || {}).checked === true,
  [findBk(r, '10:00', 'B-A'), findBk(r, '10:00', 'B-B')]);
check('the batch keeps each guest\'s own checked-in count',
  (findBk(r, '10:00', 'B-A') || {}).checkedIn === 2 && (findBk(r, '10:00', 'B-B') || {}).checkedIn === 1,
  [(findBk(r, '10:00', 'B-A') || {}).checkedIn, (findBk(r, '10:00', 'B-B') || {}).checkedIn]);

console.log('=== STRESS: private vs regular at the same slot ===');
__RRX = {};
apiAssign_({ token: token, dateKey: DATE, time: '17:00', language: 'English', isPrivate: '1', guide: 'Albert', force: '1' });
apiAssign_({ token: token, dateKey: DATE, time: '17:00', language: 'English', isPrivate: '', guide: 'Carlos', force: '1' });
__RRX = {}; r = tours();
const priv17 = (r.allTours || []).find(x => x.dateKey === DATE && x.time === '17:00' && x.isPrivate);
const reg17 = (r.allTours || []).find(x => x.dateKey === DATE && x.time === '17:00' && !x.isPrivate);
check('private 17:00 is its own shift assigned to Albert', priv17 && (priv17.assigned || []).indexOf('Albert') !== -1, priv17 && priv17.assigned);
check('regular 17:00 is a separate shift assigned to Carlos', reg17 && (reg17.assigned || []).indexOf('Carlos') !== -1, reg17 && reg17.assigned);
check('private shift shows only the private booking', priv17 && priv17.bookings.length === 1 && priv17.bookings[0].bookingId === 'B-P', priv17 && priv17.bookings.map(b => b.bookingId));
check('regular shift shows only the regular booking', reg17 && reg17.bookings.length === 1 && reg17.bookings[0].bookingId === 'B-R', reg17 && reg17.bookings.map(b => b.bookingId));
// check in the private -> flat 75, separate from regular
save('B-P', 'English', '17:00', 4, 'Albert', true);
save('B-R', 'English', '17:00', 2, 'Carlos', false);
const ledA = readLedgerForGuides_(['Albert']).reservations, ledC = readLedgerForGuides_(['Carlos']).reservations;
check('private + regular check-ins land in different guide tabs (no wipe)',
  Object.keys(ledA).length >= 0 && Object.keys(readLedgerForGuides_(['Albert']).checkins).some(k => k.indexOf('B-P') !== -1) &&
  Object.keys(readLedgerForGuides_(['Carlos']).checkins).some(k => k.indexOf('B-R') !== -1), null);

console.log('=== STRESS: a PRIVATE card only shows when someone is signed up ===');
__RRX = {};
// A private guide pre-assigned to an EMPTY slot (no private booking) must NOT
// surface a card — private tours appear only once booked.
apiAssign_({ token: token, dateKey: DATE, time: '12:00', language: 'English', isPrivate: '1', guide: 'Albert', force: '1' });
__RRX = {}; r = tours();
check('an empty private slot (assigned, no booking) shows NO card',
  !(r.allTours || []).some(x => x.dateKey === DATE && x.time === '12:00' && x.isPrivate), null);
// The regular 17:00 private DOES show (B-P is a real private booking).
check('a private slot WITH a booking still shows', (r.allTours || []).some(x => x.dateKey === DATE && x.time === '17:00' && x.isPrivate), null);
apiAssign_({ token: token, dateKey: DATE, time: '12:00', language: 'English', isPrivate: '1', guide: '', force: '1' });   // cleanup
PropertiesService.getScriptProperties().deleteProperty('PORTAL_CLEARED_SLOTS');

console.log('=== STRESS: TWO private tours at the same slot -> TWO separate cards ===');
__RRX = {};
// A SECOND private booking at the SAME slot as B-P (17:00 English).
feed.getRange(feed.getLastRow() + 1, 1, 1, 16).setValues([
  [DATE, '5:00 PM', 'English', 'Vip2', '+1', 3, 0, 'GetYourGuide', 60, 'B-P2', 'Private', '', '', '', '', 'booking']]);
const b2row = feed.getLastRow();
__RRX = {}; r = tours();
const privs17 = (r.allTours || []).filter(x => x.dateKey === DATE && x.time === '17:00' && x.isPrivate);
check('two private bookings at one slot make TWO private cards', privs17.length === 2, privs17.map(p => p.id));
check('the two private cards have DISTINCT ids (P1 vs P2)', privs17.length === 2 && privs17[0].id !== privs17[1].id, privs17.map(p => p.id));
check('each private card holds ONLY its own booking (B-P, B-P2)',
  privs17.length === 2 && privs17.every(p => p.bookings.length === 1) &&
  privs17.map(p => p.bookings[0].bookingId).sort().join() === 'B-P,B-P2',
  privs17.map(p => p.bookings.map(b => b.bookingId)));
check('the two private cards carry their own people counts (B-P=4, B-P2=3)',
  privs17.length === 2 && privs17.map(p => p.bookedGuests).sort((a, b) => a - b).join() === '3,4',
  privs17.map(p => p.bookedGuests));
// Remove the 2nd private -> collapse back to a single private card.
feed.getRange(b2row, 1, 1, 16).clearContent();
__RRX = {}; r = tours();
check('removing the 2nd private returns to a single private card',
  (r.allTours || []).filter(x => x.dateKey === DATE && x.time === '17:00' && x.isPrivate).length === 1, null);

console.log('=== STRESS: malformed feed rows must not crash the read ===');
__RRX = {};
feed.getRange(6, 1, 3, 16).setValues([
  ['', '10:00 AM', 'English', 'NoDate', '+1', 1, 0, 'GetYourGuide', 10, 'B-BAD1', '', '', '', '', '', 'booking'],
  [DATE, '', '', 'NoTimeLang', '+1', -5, 0, 'GetYourGuide', 10, 'B-BAD2', '', '', '', '', '', 'booking'],
  [DATE, '10:00 AM', 'English', 'HugeGroup', '+1', 9999, 0, 'GetYourGuide', 10, 'B-BAD3', '', '', '', '', '', 'booking']]);
let crashed = false, r2 = null;
try { __RRX = {}; r2 = tours(); } catch (e) { crashed = true; }
check('a malformed feed (blank date/lang, negative/huge guests) does NOT crash the read', !crashed && r2 && r2.ok === true, crashed);
check('the blank-date row does not become a phantom shift', !(r2.allTours || []).some(s => s.bookings.some(b => b.bookingId === 'B-BAD1')), null);
check('the huge-group booking still appears (no silent drop)', !!findBk(r2, '10:00', 'B-BAD3'), null);
// clean up the malformed rows
feed.deleteRow(8); feed.deleteRow(7); feed.deleteRow(6);

console.log('=== STRESS: assign / unassign / delete / reopen lifecycle ===');
__RRX = {};
// bare assign (no booking) -> a placeholder appears
apiAssign_({ token: token, dateKey: DATE, time: '11:00', language: 'English', isPrivate: '', guide: 'Carlos', force: '1' });
__RRX = {}; r = tours();
const bare = (r.allTours || []).find(x => x.dateKey === DATE && x.time === '11:00' && x.language === 'English');
check('a bare assignment shows as an empty shift with the guide', bare && (bare.assigned || []).indexOf('Carlos') !== -1 && bare.bookings.length === 0, bare && [bare && bare.assigned, bare && bare.bookings.length]);
// unassign it -> placeholder gone
apiAssign_({ token: token, dateKey: DATE, time: '11:00', language: 'English', isPrivate: '', guide: '', force: '1' });
__RRX = {}; r = tours();
check('unassigning the bare slot removes the empty shift', !(r.allTours || []).some(x => x.dateKey === DATE && x.time === '11:00' && x.language === 'English'), null);

console.log('=== STRESS: an inactive / wrong-language guide cannot be assigned ===');
__RRX = {};
const badLang = apiAssign_({ token: token, dateKey: DATE, time: '10:00', language: 'English', isPrivate: '', guide: 'Francesca', force: '1' });
check('a guide who does not speak the language is rejected', badLang && badLang.ok === false, badLang);
const inactive = apiAssign_({ token: token, dateKey: DATE, time: '10:00', language: 'English', isPrivate: '', guide: 'Inactive', force: '1' });
check('an inactive guide is rejected', inactive && inactive.ok === false, inactive);

console.log('=== STRESS: a weekly default must NOT block reassigning that guide (flexibility) ===');
__RRX = {};
// 10:00 English was unassigned (cleared) earlier as cleanup; reset the cleared
// marker so it is a NEUTRAL slot for the default test below.
PropertiesService.getScriptProperties().deleteProperty('PORTAL_CLEARED_SLOTS');
// Albert is the weekly default for 10:00 English on DATE's weekday.
control.getSheetByName('Weekly_Schedule').getRange(2, 1, 1, 7).setValues([[dayNameFromKey_(DATE), '10:00', 'English', 1, '', '', 'Albert']]);
__RRX = {}; let rw = tours();
let s10 = (rw.allTours || []).find(x => x.dateKey === DATE && x.time === '10:00' && x.language === 'English' && !x.isPrivate);
check('the 10:00 shift shows Albert by weekly default', s10 && (s10.assigned || []).indexOf('Albert') !== -1, s10 && s10.assigned);
// Assign Albert to the adjacent 11:00 WITHOUT force -> the conflict check must
// NOT count his 10:00 DEFAULT as a hard clash.
const asg11 = apiAssign_({ token: token, dateKey: DATE, time: '11:00', language: 'English', isPrivate: '', guide: 'Albert' });
check('a guide defaulted onto 10:00 CAN be assigned to the adjacent 11:00 (no phantom conflict)', asg11 && asg11.ok === true, asg11);
__RRX = {}; rw = tours();
s10 = (rw.allTours || []).find(x => x.dateKey === DATE && x.time === '10:00' && x.language === 'English' && !x.isPrivate);
const s11 = (rw.allTours || []).find(x => x.dateKey === DATE && x.time === '11:00' && x.language === 'English');
check('Albert is really assigned to 11:00', s11 && (s11.assigned || []).indexOf('Albert') !== -1, s11 && s11.assigned);
check('the 10:00 default YIELDS to his real 11:00 (no double-book)', s10 && (s10.assigned || []).indexOf('Albert') === -1, s10 && s10.assigned);

console.log('=== STRESS: a manager "Not assigned" STICKS over a weekly default (unassign sticks) ===');
// Now that 10:00 English has a weekly default (Albert), an explicit clear must
// still win — the feed path must not silently re-fill it. (This is the regression
// fix: manager clears are recorded and overlaid before applyWeeklyDefaults_.)
apiAssign_({ token: token, dateKey: DATE, time: '10:00', language: 'English', isPrivate: '', guide: '', force: '1' });
__RRX = {}; rw = tours();
s10 = (rw.allTours || []).find(x => x.dateKey === DATE && x.time === '10:00' && x.language === 'English' && !x.isPrivate);
check('a cleared 10:00 stays Not assigned DESPITE the weekly default', s10 && (s10.assigned || []).length === 0, s10 && s10.assigned);
apiAssign_({ token: token, dateKey: DATE, time: '10:00', language: 'English', isPrivate: '', guide: 'Albert', force: '1' });
__RRX = {}; rw = tours();
s10 = (rw.allTours || []).find(x => x.dateKey === DATE && x.time === '10:00' && x.language === 'English' && !x.isPrivate);
check('re-assigning drops the clear (slot holds a guide again)', s10 && (s10.assigned || []).indexOf('Albert') !== -1, s10 && s10.assigned);
// reset for the following sections
apiAssign_({ token: token, dateKey: DATE, time: '10:00', language: 'English', isPrivate: '', guide: '', force: '1' });
PropertiesService.getScriptProperties().deleteProperty('PORTAL_CLEARED_SLOTS');

console.log('=== STRESS: a 0-guest check-in flags a PAID tour as a no-show (do not miss reporting) ===');
__RRX = {};
const yday = dayKey(-1);
const cl = booking.insertSheet('Completed Log');
cl.getRange(1, 1, 2, 12).setValues([
  ['Date', 'Time', 'Language', 'Name', 'Phone', 'Adults', 'Children', 'Source', 'Income', 'Booking ID', 'Notes', 'Logged'],
  [yday, '10:00', 'English', 'NoShow Guy', '+1', 2, 0, 'Viator', 23, 'BR-NOSHOW1', '', '']]);
// Guide checked them in with ZERO guests (nobody showed).
apiSave_({ token: token, data: JSON.stringify({ dateKey: yday, time: '10:00', language: 'English', guide: 'Carlos',
  bookings: [{ bookingId: 'BR-NOSHOW1', source: 'Viator', name: 'NoShow Guy', phone: '+1', guests: 2, children: 0, income: 23, isPrivate: false, checked: true, checkedIn: 0 }] }) });
try { ensureQueueTabs_(ledgerSS_()); } catch (e) { try { ensureQueueTabs_(); } catch (e2) {} }
updateNoShowQueues_();
const vsh = ledger.getSheetByName(QUEUE_TABS.VIATOR_NOSHOW);
const vrows = (vsh && vsh.getLastRow() >= 1) ? vsh.getRange(1, 1, vsh.getLastRow(), NOSHOW_HEADERS.length).getValues() : [];
check('a Viator booking checked in with 0 guests IS flagged as a no-show', vrows.some(r => String(r[4] || '') === 'BR-NOSHOW1'), vrows.map(r => r[4]).filter(Boolean));

console.log('=== STRESS: a non-manager cannot assign / undo ===');
const gtok = makeToken_('Carlos');
check('a guide cannot assign', apiAssign_({ token: gtok, dateKey: DATE, time: '10:00', language: 'English', guide: 'Carlos' }).ok === false, null);
check('a guide cannot undo a check-in', apiUncheckin_({ token: gtok, bookingId: 'B-A' }).ok === false, null);
check('a bad token is rejected everywhere', apiTours_({ token: 'garbage.sig' }).ok === false, null);

console.log('=== STRESS: manager moves — time, language, and BOTH at once ===');
__RRX = {};
// Language Tours tabs the move code reads, plus clean bookings dedicated to the
// move tests (so the check-in stress above can't interfere) — in the feed too.
const AH = ['Name', 'Phone', 'Number of Guests', 'Tour date', 'Time', 'Source', 'Income', 'Booking ID', 'Notes'];
const enT = booking.insertSheet('English Tours');
enT.getRange(1, 1, 1, 9).setValues([AH]);
enT.getRange(2, 1, 2, 9).setValues([
  ['MoveA', '+1', 2, DATE, '10:00 AM', 'GetYourGuide', 30, 'B-M1', ''],
  ['MoveB', '+1', 1, DATE, '10:00 AM', 'GetYourGuide', 20, 'B-M2', '']]);
const esT = booking.insertSheet('Spanish Tours');
esT.getRange(1, 1, 1, 9).setValues([AH]);
feed.getRange(feed.getLastRow() + 1, 1, 2, 16).setValues([
  [DATE, '10:00 AM', 'English', 'MoveA', '+1', 2, 0, 'GetYourGuide', 30, 'B-M1', '', '', '', '', '', 'booking'],
  [DATE, '10:00 AM', 'English', 'MoveB', '+1', 1, 0, 'GetYourGuide', 20, 'B-M2', '', '', '', '', '', 'booking']]);
const anyBk = (rr, id) => { for (const s of (rr.allTours || [])) { const b = (s.bookings || []).find(b => b.bookingId === id); if (b) return { tour: s, b }; } return null; };

// -- Time move --------------------------------------------------------------
let mr = apiMoveBookingTime_({ token: token, bookingId: 'B-M1', language: 'English', toTime: '4:30 PM' });
check('time move ok + moved', mr.ok === true && mr.moved === true, mr);
let mt1 = anyBk(tours(), 'B-M1');
check('B-M1 now shows at 16:30 (feed regrouped on the next poll)', mt1 && mt1.tour.time === '16:30' && mt1.tour.language === 'English', mt1 && [mt1.tour.language, mt1.tour.time]);
check('English Tours tab time cell is 4:30 PM (so the rebuild keeps it)', String(enT.getRange(2, 5).getValue()) === '4:30 PM', enT.getRange(2, 5).getValue());
check('re-moving to the same time is a no-op', apiMoveBookingTime_({ token: token, bookingId: 'B-M1', language: 'English', toTime: '16:30' }).moved === false, null);
check('garbage time is rejected', apiMoveBookingTime_({ token: token, bookingId: 'B-M1', language: 'English', toTime: 'nope' }).ok === false, null);
check('B-M1 still at 16:30 after a rejected move', anyBk(tours(), 'B-M1').tour.time === '16:30', null);
check('a non-manager cannot move a time', apiMoveBookingTime_({ token: gtok, bookingId: 'B-M1', language: 'English', toTime: '11:00' }).ok === false, null);
check('an unknown booking id is rejected', apiMoveBookingTime_({ token: token, bookingId: 'GHOST', language: 'English', toTime: '11:00' }).ok === false, null);

// -- Combined move: language + time in ONE call (no intermediate tour) -------
let mc = apiMoveBooking_({ token: token, bookingId: 'B-M2', fromLanguage: 'English', toLanguage: 'Spanish', toTime: '11:00' });
check('combined move ok + moved', mc.ok === true && mc.moved === true, mc);
let mt2 = anyBk(tours(), 'B-M2');
check('B-M2 now Spanish 11:00 in one step', mt2 && mt2.tour.language === 'Spanish' && mt2.tour.time === '11:00', mt2 && [mt2.tour.language, mt2.tour.time]);
check('B-M2 row physically in the Spanish Tours tab at 11:00 AM', esT.getRange(2, 1, Math.max(1, esT.getLastRow() - 1), 9).getValues().some(x => String(x[7]) === 'B-M2' && String(x[4]) === '11:00 AM'), esT.getDataRange().getValues());
check('B-M2 removed from the English Tours tab (not duplicated)', !enT.getRange(2, 1, enT.getLastRow() - 1, 9).getValues().some(x => String(x[7]) === 'B-M2'), null);
check('combined move to the same language + time is a no-op', apiMoveBooking_({ token: token, bookingId: 'B-M2', fromLanguage: 'Spanish', toLanguage: 'Spanish', toTime: '11:00' }).moved === false, null);
check('a non-manager cannot do a combined move', apiMoveBooking_({ token: gtok, bookingId: 'B-M2', fromLanguage: 'Spanish', toLanguage: 'English', toTime: '10:00' }).ok === false, null);

// -- A moved booking must NOT carry its old tour's guide into the new tour ---
enT.getRange(enT.getLastRow() + 1, 1, 1, 9).setValues([['MoveC', '+1', 2, DATE, '10:00 AM', 'GetYourGuide', 30, 'B-M3', '']]);
feed.getRange(feed.getLastRow() + 1, 1, 1, 16).setValues([[DATE, '10:00 AM', 'English', 'MoveC', '+1', 2, 0, 'GetYourGuide', 30, 'B-M3', '', '', '', '', 'Carlos', 'booking']]);
check('sanity: B-M3 starts assigned to Carlos (its feed Guide)', (function () { const x = anyBk(tours(), 'B-M3'); return x && (x.tour.assigned || []).indexOf('Carlos') !== -1; })(), null);
apiMoveBookingTime_({ token: token, bookingId: 'B-M3', language: 'English', toTime: '3:00 PM' });
const m3 = anyBk(tours(), 'B-M3');
check('a moved booking lands in an UNASSIGNED tour (old guide dropped)', m3 && m3.tour.time === '15:00' && (!m3.tour.assigned || m3.tour.assigned.length === 0), m3 && [m3.tour.time, m3.tour.assigned]);

console.log('=== STRESS: SF exterior tour is its OWN shift at a shared slot ===');
__RRX = {};
// A Sagrada-exterior (GYG-SF) booking AND a regular 3h booking at the SAME
// date/time/language must render as TWO distinct cards, each with its own guide,
// bookings and ledger rate. SF is never merged into the 3h tour.
feed.getRange(feed.getLastRow() + 1, 1, 2, 16).setValues([
  [DATE, '3:30 PM', 'English', 'SfGuest', '+1', 2, 0, 'GYG-SF', 16, 'B-SF', 'SF', '', '', '', '', 'booking'],
  [DATE, '3:30 PM', 'English', 'RegGuest', '+1', 3, 0, 'GetYourGuide', 45, 'B-3H', '', '', '', '', '', 'booking']]);
__RRX = {}; r = tours();
const sfCard = (r.allTours || []).find(x => x.dateKey === DATE && x.time === '15:30' && x.sfExt);
const h3Card = (r.allTours || []).find(x => x.dateKey === DATE && x.time === '15:30' && !x.sfExt && !x.isPrivate);
check('SF booking makes its OWN card (sfExt=true, tourName SF)', !!sfCard && sfCard.tourName === 'SF', sfCard && [sfCard.sfExt, sfCard.tourName]);
check('the 3h booking is a SEPARATE card at the same slot (tourName 3h)', !!h3Card && h3Card.tourName === '3h', h3Card && [h3Card.sfExt, h3Card.tourName]);
check('SF card holds ONLY the SF booking', !!sfCard && sfCard.bookings.length === 1 && sfCard.bookings[0].bookingId === 'B-SF', sfCard && sfCard.bookings.map(b => b.bookingId));
check('3h card holds ONLY the regular booking', !!h3Card && h3Card.bookings.length === 1 && h3Card.bookings[0].bookingId === 'B-3H', h3Card && h3Card.bookings.map(b => b.bookingId));
// Each gets its OWN guide (SF -> Carlos, 3h -> Albert) — no cross-assignment.
apiAssign_({ token: token, dateKey: DATE, time: '15:30', language: 'English', sfExt: '1', guide: 'Carlos', force: '1' });
apiAssign_({ token: token, dateKey: DATE, time: '15:30', language: 'English', sfExt: '', isPrivate: '', guide: 'Albert', force: '1' });
__RRX = {}; r = tours();
const sfCard2 = (r.allTours || []).find(x => x.dateKey === DATE && x.time === '15:30' && x.sfExt);
const h3Card2 = (r.allTours || []).find(x => x.dateKey === DATE && x.time === '15:30' && !x.sfExt && !x.isPrivate);
check('SF card is assigned to Carlos', !!sfCard2 && (sfCard2.assigned || []).indexOf('Carlos') !== -1, sfCard2 && sfCard2.assigned);
check('3h card keeps its OWN guide Albert (SF assign did not bleed over)', !!h3Card2 && (h3Card2.assigned || []).indexOf('Albert') !== -1, h3Card2 && h3Card2.assigned);
check('the two cards carry DIFFERENT guides at the same slot', !!sfCard2 && !!h3Card2 && (sfCard2.assigned || [])[0] !== (h3Card2.assigned || [])[0], [sfCard2 && sfCard2.assigned, h3Card2 && h3Card2.assigned]);
// Check-in the SF booking -> ledger Type 'SF Exterior', its OWN rate (3€/pax).
apiSave_({ token: token, data: JSON.stringify({ dateKey: DATE, time: '15:30', timeLabel: '3:30 PM', language: 'English', guide: 'Carlos',
  bookings: [{ bookingId: 'B-SF', source: 'GYG-SF', name: 'SfGuest', phone: '+1', guests: 2, children: 0, income: 16, isPrivate: false, checked: true, checkedIn: 2 }] }) });
const carlosTab = ledger.getSheetByName('Carlos');
const carlosRows = carlosTab && carlosTab.getLastRow() >= 2 ? carlosTab.getRange(2, 1, carlosTab.getLastRow() - 1, LEDGER_HEADERS.length).getValues() : [];
const sfLed = carlosRows.find(x => String(x[LEDGER_BOOKINGID_COL]) === 'B-SF');
check('SF check-in writes a ledger row tagged Type "SF Exterior"', !!sfLed && String(sfLed[13]) === 'SF Exterior', sfLed && sfLed[13]);
check('SF ledger row carries the SF source (cross-reference)', !!sfLed && String(sfLed[LEDGER_SOURCE_COL]) === 'GYG-SF', sfLed && sfLed[LEDGER_SOURCE_COL]);
check('SF ledger pays its OWN rate (2 pax x 3€ = 6€ we owe)', !!sfLed && Number(sfLed[10]) === 6, sfLed && sfLed[10]);

console.log('=== STRESS: SF assignments live in their OWN grid tab (Schedule_SF_<lang>) ===');
// The SF assign above (Carlos) must land in Schedule_SF_English, NOT the 3h grid;
// the 3h assign (Albert) must stay in Schedule_English. Dedicated per-language SF grids.
const sfTab = control.getSheetByName('Schedule_SF_English');
const h3Tab = control.getSheetByName('Schedule_English');
const tabText = sh => { if (!sh || sh.getLastRow() < 1) return ''; return sh.getRange(1,1,sh.getLastRow(),Math.max(1,sh.getLastColumn())).getDisplayValues().map(r=>r.join(' ')).join(' '); };
check('a dedicated Schedule_SF_English tab was created', !!sfTab, control.getSheets().map(s=>s.getName()).filter(n=>/Schedule_/.test(n)));
check('Carlos (SF) is written in the SF grid', /Carlos/.test(tabText(sfTab)), tabText(sfTab));
check('the 3h grid no longer carries ANY SF column (SF lives only in its own tab)', !/·\s*SF/.test(tabText(h3Tab)), tabText(h3Tab));
check('the SF grid IS all SF columns', /·\s*SF/.test(tabText(sfTab)), tabText(sfTab));
check('Albert (3h) is written in the 3h grid', /Albert/.test(tabText(h3Tab)), tabText(h3Tab));
check('the SF grid round-trips back to an SF-assigned card (Schedule_SF read path)',
  (function(){ __RRX={}; const rr=tours(); const c=(rr.allTours||[]).find(x=>x.dateKey===DATE&&x.time==='15:30'&&x.sfExt); return !!c && (c.assigned||[]).indexOf('Carlos')!==-1; })(), null);
// Helper round-trip (shared across the control project).
check('scheduleTabName_/parseScheduleTabName_ agree on SF + language',
  scheduleTabName_('English', true) === 'Schedule_SF_English' &&
  parseScheduleTabName_('Schedule_SF_English').isSf === true &&
  parseScheduleTabName_('Schedule_SF_English').language === 'English' &&
  parseScheduleTabName_('Schedule_English').isSf === false, null);

console.log('=== STRESS: auto-scheduler only staffs a tour type with guides who run it ===');
// A 3h-only guide must never be auto-picked for an SF shift, nor an SF-only guide
// for a 3h shift (Guides tab "Tour" column, read by assignShifts.readGuides_).
const sfG = { active:true, languages:{English:true}, tourTypes:{threeH:false, sf:true},  name:'SfOnly',   vacations:[] };
const h3G = { active:true, languages:{English:true}, tourTypes:{threeH:true,  sf:false}, name:'H3Only',   vacations:[] };
const oldG= { active:true, languages:{English:true}, name:'NoTourCol', vacations:[] }; // no tourTypes -> defaults 3h
const everyone = ['SfOnly','H3Only','NoTourCol'];   // all marked available, so the type gate is the only filter
const sfShift = { sfExt:true,  language:'English', dateText:'2026-11-02', dateTimeObj:new Date('2026-11-02T11:00:00'), lockedGuides:[], guidesNeeded:1, availableGuides:everyone };
const h3Shift = { sfExt:false, language:'English', dateText:'2026-11-02', dateTimeObj:new Date('2026-11-02T10:00:00'), lockedGuides:[], guidesNeeded:1, availableGuides:everyone };
const poolG = [sfG, h3G, oldG];
const byNameG = { sfonly:sfG, h3only:h3G, notourcol:oldG };
const sfElig = pickAutoEligible_(sfShift, true, poolG, byNameG, {}).map(g=>g.name);
const h3Elig = pickAutoEligible_(h3Shift, true, poolG, byNameG, {}).map(g=>g.name);
check('SF shift auto-pool = SF-capable only (SfOnly)', sfElig.join()==='SfOnly', sfElig);
check('3h shift auto-pool excludes the SF-only guide, includes 3h + blank-default', h3Elig.slice().sort().join()==='H3Only,NoTourCol', h3Elig);
// SF is a short, stackable add-on: a guide already on a NEARBY SF slot stays
// eligible for the next SF slot (the 5h separation is the 3h rule). This is why
// Amalia must get 9/11/13/15, not just the 6h-apart pair — the bug staffed only
// 9 & 15 and left 11 & 13 "Not assigned".
const sfBusy = { SfOnly:[ new Date('2026-11-02T09:00:00') ] };   // already on the 9:00 SF slot
const sfElig2 = pickAutoEligible_(sfShift, true, poolG, byNameG, sfBusy).map(g=>g.name);
check('SF guide STAYS eligible for 11:00 despite a 9:00 SF assignment (stackable)', sfElig2.join()==='SfOnly', sfElig2);
// A 3h guide on a nearby 3h tour is still blocked by the 5h separation (unchanged).
const h3Busy = { H3Only:[ new Date('2026-11-02T09:00:00') ], NoTourCol:[ new Date('2026-11-02T09:00:00') ] };
const h3Elig2 = pickAutoEligible_(h3Shift, true, poolG, byNameG, h3Busy).map(g=>g.name);
check('3h guide on a nearby 3h tour is NOT eligible (5h separation kept)', h3Elig2.join()==='', h3Elig2);

console.log('=== STRESS: data-subject access (export) + erasure across all stores ===');
const exHits = exportClientData('B-M1');
check('export finds the booking across tabs (feed + Tours)', exHits.length >= 2 && exHits.every(function (h) { return /B-M1/i.test(h.data); }), exHits.map(function (h) { return h.tab; }));
check('erase requires an exact id (guards mass-delete by name)', (function () { try { eraseClientData('a'); return false; } catch (e) { return true; } })(), null);
const erased = eraseClientData('B-M1');
check('erase removes every matching row and reports a count', erased >= 2, erased);
check('after erasure nothing references the id anywhere', exportClientData('B-M1').length === 0, null);
check('an unrelated booking is untouched by the erase', exportClientData('B-M3').length >= 1, null);

console.log('=== STRESS: Ledger History — booking-driven roster (all guests, unassigned too) ===');
if (typeof __RRX === 'undefined' || !__RRX) __RRX = {};
// historyTab_ creates the 9-col header (upgrading an old one in place).
const histSS = new __mock.MockSS('ledger-hist');
const _oldH = histSS.insertSheet('History'); _oldH.getRange(1,1,1,7).setValues([['Date','Day','Time','Language','Guide','Guests','Guest names']]); // old 7-col
const _ht = historyTab_(histSS);
check('History header upgraded in place to 9 cols incl Type + Sources',
  _ht.getRange(1,1,1,9).getValues()[0].join('|')==='Date|Day|Time|Language|Type|Guide|Guests|Guest names|Sources', _ht.getRange(1,1,1,9).getValues()[0]);
// ledgerHistoryRows_: all booked guests (adults+children), unassigned tours kept, names + sources, future excluded.
const _dkH='2026-11-02';
const bkR=(name,src,g,ch)=>({name:name, source:src, guests:g, children:ch||0, note:'', rowType:'booking', bookingId:name});
const feedH={};
feedH[shiftKey_(_dkH,10*60+30,'English')]=[bkR('Smith','GetYourGuide',2,0), bkR('Lopez','Guruwalk',3,1)];
feedH[shiftKey_(_dkH,16*60,'Italian')]=[bkR('Rossi','Viator',2,0)];
feedH[shiftKey_('2099-01-01',10*60,'English')]=[bkR('Future','GetYourGuide',2,0)];
const schedH=[
  {dateKey:_dkH,minutes:10*60+30,timeLabel:'10:30 AM',time:'10:30',day:'Monday',language:'English',sfExt:false,private:false,privIndex:1,assigned:['Albert']},
  {dateKey:_dkH,minutes:16*60,timeLabel:'4:00 PM',time:'16:00',day:'Monday',language:'Italian',sfExt:false,private:false,privIndex:1,assigned:[]},
  {dateKey:'2099-01-01',minutes:10*60,timeLabel:'10:00 AM',time:'10:00',day:'X',language:'English',sfExt:false,private:false,privIndex:1,assigned:['Carlos']}
];
const _rowsH=ledgerHistoryRows_(schedH, feedH, _dkH);
const _kEng=historyKey_(_dkH,'10:30 AM','English','3h');
check('History: row lists ALL booked guests (adults+children=6) with guide + names + sources',
  _rowsH[_kEng] && _rowsH[_kEng][5]==='Albert' && _rowsH[_kEng][6]===6 && _rowsH[_kEng][7]==='Smith | Lopez' && _rowsH[_kEng][8]==='GetYourGuide | Guruwalk', _rowsH[_kEng]);
const _kIt=historyKey_(_dkH,'4:00 PM','Italian','3h');
check('History: an UNASSIGNED tour is kept with names + sources', _rowsH[_kIt] && _rowsH[_kIt][5]==='Not assigned' && _rowsH[_kIt][7]==='Rossi' && _rowsH[_kIt][8]==='Viator', _rowsH[_kIt]);
check('History: FUTURE tours are excluded (not history yet)', Object.keys(_rowsH).filter(k=>/2099/.test(k)).length===0, Object.keys(_rowsH));

console.log('=== STRESS: combined 20-cap across a guide\'s OVERLAPPING tours ===');
const _dk = '2026-11-02';
const bk = g => [{ guests:g, children:0, source:'GetYourGuide', note:'', rowType:'booking', bookingId:'b'+g }];
const sh = (mins, guide) => ({ dateKey:_dk, minutes:mins, language:'English', sfExt:false, private:false, privIndex:1, assigned:guide?[guide]:[] });
const _s10 = sh(10*60,'Albert'), _s1030 = sh(10*60+30,'Albert'), _s1530 = sh(15*60+30,'Carlos');
const _bbk = {};
_bbk[shiftKey_(_dk,10*60,'English')]    = bk(12);
_bbk[shiftKey_(_dk,10*60+30,'English')] = bk(10);
_bbk[shiftKey_(_dk,15*60+30,'English')] = bk(8);
const _ov = overloadedShiftKeys_([_s10,_s1030,_s1530], _bbk);
check('overlap cap: 10:00 (12) + 10:30 (10) same guide -> BOTH full (combined 22)',
  !!_ov[shiftKeyFull_(_s10)] && !!_ov[shiftKeyFull_(_s1030)], Object.keys(_ov));
check('overlap cap: a non-overlapping 15:30 (8) is NOT full', !_ov[shiftKeyFull_(_s1530)], null);
const _s1030b = sh(10*60+30,'Mario');   // different guide on 10:30
const _ov2 = overloadedShiftKeys_([_s10,_s1030b], _bbk);
check('overlap cap: DIFFERENT guides on 10:00/10:30 -> neither alone is full (12, 10)',
  !_ov2[shiftKeyFull_(_s10)] && !_ov2[shiftKeyFull_(_s1030b)], Object.keys(_ov2));
const _s9 = sh(9*60, '');   // lone, unassigned
const _bbk3 = {}; _bbk3[shiftKey_(_dk,9*60,'English')] = bk(20);
check('overlap cap: a lone unassigned 20-guest tour is full on its own',
  !!overloadedShiftKeys_([_s9], _bbk3)[shiftKeyFull_(_s9)], null);

// SF slots are short + stackable (9/11/13/15 run back-to-back, not at once), so a
// guide's consecutive SF slots must NOT be combined toward the 20 cap.
const bkSF = g => [{ guests:g, children:0, source:'GYG-SF', note:'', rowType:'booking', bookingId:'sf'+g }];
const shSF = (mins, guide) => ({ dateKey:_dk, minutes:mins, language:'English', sfExt:true, private:false, privIndex:1, assigned:guide?[guide]:[] });
const _sf9 = shSF(9*60,'Amalia'), _sf11 = shSF(11*60,'Amalia');   // same guide, 2h apart (inside the 3h window)
const _bbkSF = {};
_bbkSF[shiftKey_(_dk,9*60,'English')]  = bkSF(12);
_bbkSF[shiftKey_(_dk,11*60,'English')] = bkSF(12);
const _ovSF = overloadedShiftKeys_([_sf9,_sf11], _bbkSF);
check('overlap cap: sequential SF slots (same guide) are NOT combined -> 12 each stays under 20',
  !_ovSF[shiftKeyFull_(_sf9)] && !_ovSF[shiftKeyFull_(_sf11)], Object.keys(_ovSF));
const _bbkSF2 = {}; _bbkSF2[shiftKey_(_dk,9*60,'English')] = bkSF(20);
check('overlap cap: a lone SF slot that alone hits 20 is still full',
  !!overloadedShiftKeys_([shSF(9*60,'Amalia')], _bbkSF2)[shiftKeyFull_(shSF(9*60,'Amalia'))], null);

// --- Rates > Summary roll-up: sum guide tabs' K/L, skip non-guide tabs --------
(function () {
  const led = new __mock.MockSS('ledger');
  const grow = (k, l) => { const r = new Array(LEDGER_HEADERS.length).fill(''); r[10] = k; r[11] = l; return r; };
  const guide = (name, rows) => {
    const sh = led.insertSheet(name);
    sh.getRange(1, 1, 1, LEDGER_HEADERS.length).setValues([LEDGER_HEADERS]);
    if (rows.length) sh.getRange(2, 1, rows.length, LEDGER_HEADERS.length).setValues(rows);
  };
  // Rates tab with the manager's Summary labels in column A.
  const rates = led.insertSheet('Rates');
  rates.getRange(1, 1, 1, 2).setValues([['Setting', 'Value']]);
  rates.getRange(13, 1, 3, 1).setValues([['Owed to guides'], ['Owed by guides'], ['Balance']]);
  // Two real guide tabs.
  guide('Nicol', [grow(10, 0), grow(30, 6)]);     // owe 40, owed 6
  guide('Amalia', [grow(75, 0)]);                 // owe 75
  // Non-guide tabs that must be IGNORED.
  guide('Unassigned', [grow(999, 999)]);
  guide('no-shows', [grow(500, 500)]);
  led.insertSheet('History').getRange(1, 1, 1, LEDGER_HISTORY_HEADERS.length).setValues([LEDGER_HISTORY_HEADERS]);
  // Manager tabs (Albert, Carlos) must be EXCLUDED — the summary is guides only.
  guide('Albert', [grow(200, 50)]);
  guide('Carlos', [grow(300, 70)]);

  const r = writeRatesSummary_(led);
  check('rates summary: owed to guides sums only guide tabs (K)', r.owedTo === 115, r);
  check('rates summary: owed by guides sums only guide tabs (L)', r.owedBy === 6, r);
  check('rates summary: balance = owedTo - owedBy (we-owe positive)', r.balance === 109, r);
  check('rates summary: Unassigned / no-shows / History are excluded', r.owedTo === 115 && r.owedBy === 6, r);
  check('rates summary: the managers Albert & Carlos are excluded', r.owedTo === 115 && r.owedBy === 6, r);

  // A guide tab missing the trailing "Note" column (16 cols, not 17) must STILL be counted —
  // only columns K and L need to exist. (This is what dropped Aldo/Polina from the live total.)
  const H16 = LEDGER_HEADERS.slice(0, 16);
  const grow16 = (k, l) => { const a = new Array(16).fill(''); a[10] = k; a[11] = l; return a; };
  const sh16 = led.insertSheet('Shorty16');
  sh16.getRange(1, 1, 1, 16).setValues([H16]);
  sh16.getRange(2, 1, 2, 16).setValues([grow16(30, 0), grow16(0, 9)]);
  const r16 = writeRatesSummary_(led);
  check('rates summary: a 16-column guide tab (no Note col) is still counted',
    r16.owedTo === 145 && r16.owedBy === 15, r16);   // 115+30 owed to, 6+9 owed by
  sh16.getRange(1, 1, 2, 16).clearContent();         // remove it...
  writeRatesSummary_(led);                           // ...and restore B13:B15 to the baseline totals
  check('rates summary: values are written next to their labels (found by column A)',
    rates.getRange(13, 2).getValue() === 115 && rates.getRange(14, 2).getValue() === 6 && rates.getRange(15, 2).getValue() === 109,
    [rates.getRange(13, 2).getValue(), rates.getRange(14, 2).getValue(), rates.getRange(15, 2).getValue()]);

  // Click-to-refresh box: ticking it recomputes; an untick / other cell is a no-op.
  ensureRatesRefreshBox_(led);
  const box = rates.getRange(RATES_REFRESH_ROW, RATES_REFRESH_COL);
  led.getSheetByName('Amalia').getRange(3, 1, 1, LEDGER_HEADERS.length).setValues([grow(25, 0)]);  // Amalia 75->100, owedTo should become 140
  box.setValue(true);
  onLedgerEdit_({ source: led, range: box, value: 'TRUE' });
  check('refresh box: ticking it recomputes the totals', rates.getRange(13, 2).getValue() === 140, rates.getRange(13, 2).getValue());
  check('refresh box: it clears itself after running (ready for next click)', box.getValue() === false, box.getValue());
  rates.getRange(13, 2).setValue(0);
  onLedgerEdit_({ source: led, range: box, value: 'FALSE' });            // an untick must NOT recompute
  check('refresh box: an untick (FALSE) is a no-op', rates.getRange(13, 2).getValue() === 0, rates.getRange(13, 2).getValue());
  onLedgerEdit_({ source: led, range: rates.getRange(5, 2), value: 'TRUE' });   // a tick on another cell
  check('refresh box: an edit on another cell is a no-op', rates.getRange(13, 2).getValue() === 0, rates.getRange(13, 2).getValue());
})();

console.log('=================================');
console.log('RESULT: ' + pass + ' passed, ' + fail + ' failed');
process.exit(fail ? 1 : 0);
