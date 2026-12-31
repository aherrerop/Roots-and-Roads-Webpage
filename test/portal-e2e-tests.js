/* ===== Guide-portal END-TO-END =====
   Drives the REAL portal API — apiTours_ / apiAssign_ / apiSave_ — against the
   stateful Sheets mock, exactly as the phone does over JSONP. Proves the whole
   decision chain that kept breaking in production:
     a booking surfaces as a shift  ->  a manager assigns a guide  ->  the
     assignment STICKS on the next read with a SINGLE grid row (no revert, no
     duplicate)  ->  a check-in saves and PERSISTS with the right count + time
     ->  reassigning swaps the guide, still one row.
   Bundled with mock.js + control/*.gs. */
let pass = 0, fail = 0;
const check = (l, c, g) => { if (c) { pass++; console.log('PASS  ' + l); } else { fail++; console.log('FAIL  ' + l + '  (got: ' + JSON.stringify(g) + ')'); } };

// DETERMINISTIC CLOCK: this suite seeds "today" tours (e.g. a 10:00 AM tour) and
// checks they surface. Left to the real wall clock the suite passed in the morning
// but FAILED every afternoon, because a 10:00 tour is legitimately "over" by then
// and the portal correctly hides it. Freeze "now" to today at 08:00 so upcoming-
// today tours are always upcoming — the suite is time-of-day independent. Only the
// no-arg `new Date()`/`Date.now()` are frozen; every explicit date still parses.
(function () {
  const RealDate = Date;
  const FIXED = (function () { const d = new RealDate(); d.setHours(8, 0, 0, 0); return d.getTime(); })();
  function FakeDate(...a) { return a.length ? new RealDate(...a) : new RealDate(FIXED); }
  FakeDate.now = () => FIXED;
  FakeDate.parse = RealDate.parse; FakeDate.UTC = RealDate.UTC;
  FakeDate.prototype = RealDate.prototype;
  // eslint-disable-next-line no-global-assign
  Date = FakeDate;
})();

const BOOK_ID = '1rGCfe138BeRXrcyvx6H-9y7IGg-BTCi_-N1-AEM0BCw';
const dayKey = o => { const d = new Date(); d.setDate(d.getDate() + o); return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); };

// --- Control spreadsheet: guides (a manager + a guide) + an empty offer table.
const control = new __mock.MockSS('control'); SpreadsheetApp._active = control;
control.insertSheet('Guides').getRange(1, 1, 4, 11).setValues([
  ['Guide', 'Active?', 'Seniority', 'English', 'German', 'Spanish', 'French', 'Italian', 'Manager', 'Email', 'Password'],
  ['Albert', true, 2, true, false, false, false, false, true, 'a@x.com', 'pw'],
  ['Carlos', true, 1, true, false, false, false, false, false, 'c@x.com', 'pw'],
  ['Diana', true, 1, true, false, false, false, false, false, 'd@x.com', 'pw']]);
control.insertSheet('Weekly_Schedule').getRange(1, 1, 1, 6).setValues([
  ['Day', 'Time', 'Language', 'Guides needed', 'Active from', 'Active until']]);

// --- BookingSheet (read by the portal via its id): one upcoming English booking.
const booking = new __mock.MockSS('booking'); __mock.SS_BY_ID[BOOK_ID] = booking;
const DATE = dayKey(0);                         // TODAY — the day tours run and check-ins happen
const en = booking.insertSheet('English Tours');
en.getRange(1, 1, 2, 9).setValues([
  ['Name', 'Phone', 'Number of Guests', 'Tour date', 'Time', 'Source', 'Income', 'Booking ID', 'Notes'],
  ['Dana Ortiz', '+34600111222', 2, new Date(DATE + 'T12:00:00'), '10:00 AM', 'GetYourGuide', 30, 'GYGE2E001', '']]);

const token = makeToken_('Albert');
const findShift = r => (r.allTours || []).filter(s => s.dateKey === DATE && s.time === '10:00' && s.language === 'English');

console.log('--- The booking surfaces as an (unassigned) shift with its reservation ---');
let r = apiTours_({ token: token });
check('apiTours_ returns ok for the manager', r && r.ok === true && r.manager === true, r && r.error);
let sh = findShift(r);
check('the booking appears as exactly one shift', sh.length === 1, sh.map(s => s.time));
check('the shift carries the reservation (Dana Ortiz, 2)', sh.length === 1 && sh[0].bookings.some(b => b.bookingId === 'GYGE2E001' && b.guests === 2), sh[0] && sh[0].bookings);
check('the shift starts UNASSIGNED', sh.length === 1 && (sh[0].assigned || []).length === 0, sh[0] && sh[0].assigned);

console.log('--- Manager assigns Carlos; it STICKS on reload, single row, no revert ---');
let a = apiAssign_({ token: token, dateKey: DATE, time: '10:00', language: 'English', guide: 'Carlos', force: '1' });
check('apiAssign_ returns Carlos', a && a.ok === true && a.assigned === 'Carlos', a);
r = apiTours_({ token: token }); sh = findShift(r);
check('after reload there is STILL exactly one shift (no duplicate)', sh.length === 1, sh.length);
check('the shift is assigned to Carlos', sh.length === 1 && (sh[0].assigned || []).map(x => x.toLowerCase()).indexOf('carlos') !== -1, sh[0] && sh[0].assigned);
// The grid itself has a single dated row for this slot.
const gv = control.getSheetByName('Schedule_English').getDataRange().getDisplayValues();
const label = Utilities.formatDate(new Date(DATE + 'T12:00:00'), Session.getScriptTimeZone(), 'EEE MMM d');
check('the grid has a SINGLE row for the date', gv.filter((row, i) => i >= 2 && row[0] === label).length === 1, gv.map(x => x[0]));

console.log('--- A check-in saves and PERSISTS with the right count and a time ---');
const data = {
  dateKey: DATE, time: '10:00', timeLabel: '10:00 AM', day: dayNameFromKey_(DATE),
  language: 'English', guide: 'Carlos', walkins: [],
  bookings: [{ bookingId: 'GYGE2E001', source: 'GetYourGuide', name: 'Dana Ortiz', phone: '+34600111222',
               guests: 2, income: 30, isPrivate: false, manualNote: '', checked: true, checkedIn: 2 }]
};
const s1 = apiSave_({ token: token, data: JSON.stringify(data) });
check('apiSave_ (check-in) returns ok', s1 && s1.ok === true, s1);
r = apiTours_({ token: token }); sh = findShift(r);
const bk = sh.length ? sh[0].bookings.find(b => b.bookingId === 'GYGE2E001') : null;
check('the check-in persisted (checked, 2 in)', bk && bk.checked === true && bk.checkedIn === 2, bk);
check('the check-in TIME is present (HH:mm)', bk && /^\d{1,2}:\d{2}$/.test(bk.checkedAt || ''), bk && bk.checkedAt);
check('the shift total reflects 2 checked in', sh.length === 1 && sh[0].checkedGuests === 2, sh[0] && sh[0].checkedGuests);

console.log('--- Reassigning to Albert swaps the guide, still a single row ---');
apiAssign_({ token: token, dateKey: DATE, time: '10:00', language: 'English', guide: 'Albert', force: '1' });
r = apiTours_({ token: token }); sh = findShift(r);
check('reassigned to Albert', sh.length === 1 && (sh[0].assigned || []).map(x => x.toLowerCase()).indexOf('albert') !== -1, sh[0] && sh[0].assigned);
check('Carlos is gone (not merged in)', sh.length === 1 && (sh[0].assigned || []).map(x => x.toLowerCase()).indexOf('carlos') === -1, sh[0] && sh[0].assigned);
const gv2 = control.getSheetByName('Schedule_English').getDataRange().getDisplayValues();
check('still a single grid row after reassign', gv2.filter((row, i) => i >= 2 && row[0] === label).length === 1, gv2.map(x => x[0]));

console.log('--- Check-in reads only the assigned guide tab, and records children ---');
// A second English booking at 12:00, assigned to Carlos, checked in as Carlos.
// The manager view must reflect it (reading only the ASSIGNED guide tab, which
// is where the check-in lives — not sweeping every guide's tab).
en.getRange(3, 1, 1, 9).setValues([
  ['Ivan Petrov', '+34600333444', 3, new Date(DATE + 'T12:00:00'), '12:00 PM', 'GetYourGuide', 45, 'GYGE2E002', '']]);
apiAssign_({ token: token, dateKey: DATE, time: '12:00', language: 'English', guide: 'Carlos', force: '1' });
const data2 = {
  dateKey: DATE, time: '12:00', timeLabel: '12:00 PM', day: dayNameFromKey_(DATE),
  language: 'English', guide: 'Carlos', walkins: [],
  bookings: [{ bookingId: 'GYGE2E002', source: 'GetYourGuide', name: 'Ivan Petrov', phone: '+34600333444',
               guests: 3, children: 2, income: 45, isPrivate: false, manualNote: '', checked: true, checkedIn: 3 }]
};
apiSave_({ token: token, data: JSON.stringify(data2) });
r = apiTours_({ token: token });
const sh12 = (r.allTours || []).filter(s => s.dateKey === DATE && s.time === '12:00' && s.language === 'English');
const bk12 = sh12.length ? sh12[0].bookings.find(b => b.bookingId === 'GYGE2E002') : null;
check('the 12:00 shift is assigned to Carlos', sh12.length === 1 && (sh12[0].assigned || []).map(x => x.toLowerCase()).indexOf('carlos') !== -1, sh12[0] && sh12[0].assigned);
check('manager sees the check-in (read from the assigned guide tab)', bk12 && bk12.checked === true && bk12.checkedIn === 3, bk12);
check('the check-in carries its time', bk12 && /^\d{1,2}:\d{2}$/.test(bk12.checkedAt || ''), bk12 && bk12.checkedAt);
// The ledger row records the children count sent by the client.
const carlosTab = ledgerSS_().getSheetByName('Carlos');
const carlosRows = carlosTab ? carlosTab.getRange(2, 1, Math.max(0, carlosTab.getLastRow() - 1), LEDGER_HEADERS.length).getValues() : [];
const ivanRow = carlosRows.find(x => String(x[LEDGER_BOOKINGID_COL] || '') === 'GYGE2E002');
check('the ledger records the children count from the save payload', ivanRow && Number(ivanRow[8]) === 2, ivanRow && ivanRow[8]);

console.log('--- FULL (20+) tour: red-outline signal + needs-2nd-guide flag ---');
// Run BEFORE the feed-only stage below (which creates the Portal Feed); here the
// portal still builds from the booking tabs, so a new en-tab booking surfaces.
en.getRange(en.getLastRow() + 1, 1, 1, 9).setValues([
  ['Big Group', '+34600999000', 20, new Date(DATE + 'T12:00:00'), '2:00 PM', 'GetYourGuide', 300, 'GYGFULL20', '']]);
const rFull = apiTours_({ token: token });
const shFull = (rFull.allTours || []).find(s => s.dateKey === DATE && s.time === '14:00' && s.language === 'English');
check('a 20-guest group tour is flagged full (red outline)', shFull && shFull.full === true, shFull && [shFull && shFull.bookedGuests, shFull && shFull.full]);
check('a full tour with <2 guides flags needsSecondGuide', shFull && shFull.needsSecondGuide === true, shFull && shFull.needsSecondGuide);
// RED OUTLINE rule: a 20+ tour is flagged (understaffed) ONLY until it has enough guides for
// "max 20 guests per guide" = ceil(people/20). guidesNeededFor_ is that bar (differs from
// guidesWantedFor_, which wants a 2nd guide the instant a tour reaches 20).
check('guidesNeededFor_ = ceil(people/20) capped at 4 (20->1, 40->2, 60->3)',
  guidesNeededFor_(19) === 1 && guidesNeededFor_(20) === 1 && guidesNeededFor_(21) === 2 && guidesNeededFor_(40) === 2 && guidesNeededFor_(41) === 3 && guidesNeededFor_(60) === 3 && guidesNeededFor_(85) === 4,
  [guidesNeededFor_(19), guidesNeededFor_(20), guidesNeededFor_(21), guidesNeededFor_(40), guidesNeededFor_(41), guidesNeededFor_(60), guidesNeededFor_(85)]);
check('a full tour with no guide yet is understaffed (gets the red outline)', shFull && shFull.full === true && shFull.understaffed === true, shFull && [(shFull.assigned || []).length, shFull.understaffed]);
// The headline case: a 20-guest tour with ONE guide is AT capacity (max 20 per guide), so it
// is still "full" but NOT understaffed -> the red outline is gone. Only short-staffed big tours
// stay red. (Fresh 16:00 slot so this doesn't depend on the 14:00 tour's split-save state.)
en.getRange(en.getLastRow() + 1, 1, 1, 9).setValues([
  ['Cap Twenty', '+34600222000', 20, new Date(DATE + 'T12:00:00'), '4:00 PM', 'GetYourGuide', 300, 'GYGCAP20', '']]);
apiAssign_({ token: token, dateKey: DATE, time: '16:00', language: 'English', guide: 'Carlos', force: '1' });
const shCap = (apiTours_({ token: token }).allTours || []).find(s => s.dateKey === DATE && s.time === '16:00' && s.language === 'English');
check('a 20-guest tour with ONE guide is full but NOT understaffed (20/guide = at capacity, no red)',
  shCap && shCap.full === true && (shCap.assigned || []).length === 1 && shCap.understaffed === false,
  shCap && [shCap.bookedGuests, (shCap.assigned || []).length, shCap.full, shCap.understaffed]);
apiAssign_({ token: token, dateKey: DATE, time: '16:00', language: 'English', guide: '', force: '1' });   // release Carlos so later weekly-default tests see him free
const shSmall = (rFull.allTours || []).find(s => s.dateKey === DATE && s.time === '12:00' && s.language === 'English');
check('a small (<20) group tour is NOT full', shSmall && shSmall.full === false, shSmall && [shSmall && shSmall.bookedGuests, shSmall && shSmall.full]);
// Children are FREE up to 5: 19 adults + 5 children = 19 toward the cap -> NOT full.
en.getRange(en.getLastRow() + 1, 1, 1, 9).setValues([
  ['Kids Group', '+34600777000', 19, new Date(DATE + 'T12:00:00'), '9:00 AM', 'GetYourGuide', 285, 'GYGKIDS19', 'Family · 5 children']]);
const rKids = apiTours_({ token: token });
const shKids = (rKids.allTours || []).find(s => s.dateKey === DATE && s.time === '9:00' && s.language === 'English');
check('children are counted and shown (bookedChildren=5)', shKids && shKids.bookedChildren === 5, shKids && [shKids && shKids.bookedGuests, shKids && shKids.bookedChildren]);
check('19 adults + 5 children is NOT full (<=5 kids are free)', shKids && shKids.full === false, shKids && [shKids && shKids.bookedGuests, shKids && shKids.bookedChildren, shKids && shKids.full]);
// MORE than 5 children: each counts as HALF an adult, so a child-heavy group IS full
// even below 20 adults. 17 + 13*0.5 = 23.5 (the reported 17+13 case). Portal must
// agree with the capacity email (both use fullTourCount_).
en.getRange(en.getLastRow() + 1, 1, 1, 9).setValues([
  ['Big Kids Group', '+34600555000', 17, new Date(DATE + 'T12:00:00'), '5:00 PM', 'GetYourGuide', 255, 'GYGKIDS17', '13 children']]);
const rBigKids = apiTours_({ token: token });
const shBigKids = (rBigKids.allTours || []).find(s => s.dateKey === DATE && s.time === '17:00' && s.language === 'English');
check('17 adults + 13 children IS full (17 + 13*0.5 = 23.5 >= 20)', shBigKids && shBigKids.full === true, shBigKids && [shBigKids && shBigKids.bookedGuests, shBigKids && shBigKids.bookedChildren, shBigKids && shBigKids.full]);

console.log('--- Second guide (B): a portal overlay, never touches grid/feed/scheduler ---');
const aSg = apiAssign_({ token: token, dateKey: DATE, time: '14:00', language: 'English', guide: 'Albert', slot: 2 });
check('apiAssign_ slot 2 returns ok', aSg && aSg.ok === true && aSg.slot === 2, aSg);
const rSg = apiTours_({ token: token });
const shSg = (rSg.allTours || []).find(s => s.dateKey === DATE && s.time === '14:00' && s.language === 'English');
check('the 2nd guide shows as secondGuide + joins assigned', shSg && shSg.secondGuide === 'Albert' && (shSg.assigned || []).indexOf('Albert') !== -1, shSg && [shSg && shSg.secondGuide, shSg && shSg.assigned]);
check('the 2nd-guide assign is overlay-only (did NOT create the feed; still grid mode)', rSg.timings && rSg.timings.sched !== undefined, rSg.timings);
// The co-guide SEES the tour in their own My-tours (assigned includes them).
const rAlbert = apiTours_({ token: makeToken_('Albert') });
check('the second guide sees the full tour in their own tours', (rAlbert.tours || []).some(s => s.dateKey === DATE && s.time === '14:00' && s.language === 'English'), (rAlbert.tours || []).map(s => s.time));
// Private tours have a single guide — slot 2 is refused.
const rPrivSg = apiAssign_({ token: token, dateKey: DATE, time: '14:00', language: 'English', guide: 'Albert', slot: 2, isPrivate: '1' });
check('a 2nd guide is refused on a private tour', rPrivSg && rPrivSg.ok === false, rPrivSg);
// Clearing the 2nd guide (empty) removes it.
apiAssign_({ token: token, dateKey: DATE, time: '14:00', language: 'English', guide: '', slot: 2 });
const shSg0 = (apiTours_({ token: token }).allTours || []).find(s => s.dateKey === DATE && s.time === '14:00' && s.language === 'English');
check('clearing the 2nd guide removes secondGuide', shSg0 && !shSg0.secondGuide, shSg0 && shSg0.secondGuide);

console.log('--- Split check-in (C): each guide paid for who THEY check in ---');
apiAssign_({ token: token, dateKey: DATE, time: '14:00', language: 'English', guide: 'Albert', slot: 2 });   // 2nd guide = Albert
en.getRange(en.getLastRow() + 1, 1, 1, 9).setValues([
  ['Split Pair', '+34600888000', 2, new Date(DATE + 'T12:00:00'), '2:00 PM', 'GetYourGuide', 30, 'GYGSPLIT2', '']]);
// GYGFULL20 -> guide 1 (Carlos); GYGSPLIT2 -> guide 2 (Albert).
const splitSave = { dateKey: DATE, time: '14:00', timeLabel: '2:00 PM', day: dayNameFromKey_(DATE),
  language: 'English', guide: 'Carlos', secondGuide: 'Albert', bookings: [
    { bookingId: 'GYGFULL20', source: 'GetYourGuide', name: 'Big Group', guests: 20, income: 300, isPrivate: false, checked: true, checkedIn: 20, guideIndex: 1 },
    { bookingId: 'GYGSPLIT2', source: 'GetYourGuide', name: 'Split Pair', guests: 2, income: 30, isPrivate: false, checked: true, checkedIn: 2, guideIndex: 2 } ] };
const rSplit = apiSave_({ token: token, data: JSON.stringify(splitSave) });
check('apiSave_ split returns ok (2 rows written)', rSplit && rSplit.ok === true && rSplit.saved === 2, rSplit);
const idsIn = n => { const sh = ledgerSS_().getSheetByName(n); return sh ? sh.getRange(2, 1, Math.max(0, sh.getLastRow() - 1), LEDGER_HEADERS.length).getValues().map(r => String(r[LEDGER_BOOKINGID_COL] || '')) : []; };
check('guide 1 (Carlos) ledger has ONLY his guest', idsIn('Carlos').indexOf('GYGFULL20') !== -1 && idsIn('Carlos').indexOf('GYGSPLIT2') === -1, idsIn('Carlos'));
check('guide 2 (Albert) ledger has ONLY his guest', idsIn('Albert').indexOf('GYGSPLIT2') !== -1 && idsIn('Albert').indexOf('GYGFULL20') === -1, idsIn('Albert'));
const shSplit = (apiTours_({ token: token }).allTours || []).find(s => s.dateKey === DATE && s.time === '14:00' && s.language === 'English');
const bFull = shSplit && shSplit.bookings.find(b => b.bookingId === 'GYGFULL20');
const bPair = shSplit && shSplit.bookings.find(b => b.bookingId === 'GYGSPLIT2');
check('the card marks each guest under the right guide (1 vs 2)', bFull && bFull.guideIndex === 1 && bPair && bPair.guideIndex === 2, [bFull && bFull.guideIndex, bPair && bPair.guideIndex]);
// Undo clears the guide-2 marker AND removes the ledger row from guide 2's tab.
apiUncheckin_({ token: token, bookingId: 'GYGSPLIT2' });
const bPair2 = ((apiTours_({ token: token }).allTours || []).find(s => s.dateKey === DATE && s.time === '14:00' && s.language === 'English') || {}).bookings;
const bP2 = bPair2 && bPair2.find(b => b.bookingId === 'GYGSPLIT2');
check('undo clears the guide-2 marker + removes the ledger row', bP2 && bP2.guideIndex === 1 && idsIn('Albert').indexOf('GYGSPLIT2') === -1, [bP2 && bP2.guideIndex, idsIn('Albert')]);
// Co-guide fix: a slot-1 guest is paid to the PRIMARY guide (d.guide), even when a
// NON-manager co-guide (slot 2) is the one saving — not the saver's own tab.
const coSave = { dateKey: DATE, time: '14:00', timeLabel: '2:00 PM', day: dayNameFromKey_(DATE),
  language: 'English', guide: 'Albert', secondGuide: 'Carlos', bookings: [
    { bookingId: 'GYGCO1', source: 'GetYourGuide', name: 'Primary Guest', guests: 2, income: 30, isPrivate: false, checked: true, checkedIn: 2, guideIndex: 1 } ] };
apiSave_({ token: makeToken_('Carlos'), data: JSON.stringify(coSave) });   // Carlos (non-manager co-guide) saves
check('a slot-1 guest is credited to the PRIMARY guide, not the saver', idsIn('Albert').indexOf('GYGCO1') !== -1 && idsIn('Carlos').indexOf('GYGCO1') === -1, [idsIn('Albert').indexOf('GYGCO1'), idsIn('Carlos').indexOf('GYGCO1')]);

console.log('--- Escalation (3rd/4th guide): slots 3/4 overlay + N-way ledger split ---');
// A 3rd guide (slot 3) stores in the same overlay as extraGuides[1] and joins assigned.
const a3 = apiAssign_({ token: token, dateKey: DATE, time: '14:00', language: 'English', guide: 'Diana', slot: 3 });
check('apiAssign_ slot 3 returns ok (slot:3)', a3 && a3.ok === true && a3.slot === 3, a3);
const sh3 = (apiTours_({ token: token }).allTours || []).find(s => s.dateKey === DATE && s.time === '14:00' && s.language === 'English');
check('slot 3 shows as extraGuides[1] (Diana) and joins assigned',
  sh3 && (sh3.extraGuides || [])[1] === 'Diana' && (sh3.assigned || []).indexOf('Diana') !== -1,
  sh3 && [sh3 && sh3.extraGuides, sh3 && sh3.assigned]);
check('a 5th guide (slot 5) is refused (max four guides)',
  (apiAssign_({ token: token, dateKey: DATE, time: '14:00', language: 'English', guide: 'Diana', slot: 5 }) || {}).ok === false, null);
// The guest checked in under guide 3 needs a real booking row (so apiTours_ surfaces it on reload).
en.getRange(en.getLastRow() + 1, 1, 1, 9).setValues([
  ['Third-guide Guest', '+34600999000', 3, new Date(DATE + 'T12:00:00'), '2:00 PM', 'GetYourGuide', 45, 'GYG3WAY', '']]);
// A 3-way split save: the guest under guide 3 (Diana) is paid to DIANA's tab only.
const split3 = { dateKey: DATE, time: '14:00', timeLabel: '2:00 PM', day: dayNameFromKey_(DATE),
  language: 'English', guide: 'Carlos', secondGuide: 'Albert', extraGuides: ['Albert', 'Diana'], bookings: [
    { bookingId: 'GYG3WAY', source: 'GetYourGuide', name: 'Third-guide Guest', guests: 3, income: 45, isPrivate: false, checked: true, checkedIn: 3, guideIndex: 3 } ] };
const rSplit3 = apiSave_({ token: token, data: JSON.stringify(split3) });
check('apiSave_ 3-way split returns ok', rSplit3 && rSplit3.ok === true, rSplit3);
check('guide 3 (Diana) ledger has the guideIndex-3 guest', idsIn('Diana').indexOf('GYG3WAY') !== -1, idsIn('Diana'));
check('guides 1 & 2 do NOT get the guide-3 guest', idsIn('Carlos').indexOf('GYG3WAY') === -1 && idsIn('Albert').indexOf('GYG3WAY') === -1, [idsIn('Carlos').indexOf('GYG3WAY'), idsIn('Albert').indexOf('GYG3WAY')]);
// The guide-3 marker survives a reload (the card remembers the guest under guide 3, not 2).
const sh3ck = (apiTours_({ token: token }).allTours || []).find(s => s.dateKey === DATE && s.time === '14:00' && s.language === 'English');
const b3 = sh3ck && sh3ck.bookings.find(b => b.bookingId === 'GYG3WAY');
check('the card remembers the guest under guide 3 (guideIndex survives reload)', b3 && b3.guideIndex === 3, b3 && b3.guideIndex);
// Clear slot 3 so it doesn't affect later assertions on this tour.
apiAssign_({ token: token, dateKey: DATE, time: '14:00', language: 'English', guide: '', slot: 3 });
const sh3c = (apiTours_({ token: token }).allTours || []).find(s => s.dateKey === DATE && s.time === '14:00' && s.language === 'English');
check('clearing slot 3 drops Diana (slots 1 & 2 untouched)', sh3c && (sh3c.extraGuides || []).indexOf('Diana') === -1, sh3c && sh3c.extraGuides);

console.log('--- Full no-show (D): flat €10 to the guide when nobody shows ---');
en.getRange(en.getLastRow() + 1, 1, 1, 9).setValues([
  ['Ghost Group', '+34600777000', 4, new Date(DATE + 'T12:00:00'), '4:00 PM', 'GetYourGuide', 60, 'GYGNOS1', '']]);
const nsOk = apiNoShow_({ token: token, dateKey: DATE, time: '16:00', language: 'English', guide: 'Carlos' });
check('apiNoShow_ returns ok (paying Carlos)', nsOk && nsOk.ok === true && nsOk.guide === 'Carlos', nsOk);
const nsRows = () => { const sh = ledgerSS_().getSheetByName('Carlos'); return sh ? sh.getRange(2, 1, Math.max(0, sh.getLastRow() - 1), LEDGER_HEADERS.length).getValues().filter(r => /^NOSHOW\|/.test(String(r[LEDGER_BOOKINGID_COL] || ''))) : []; };
check('a flat €10 "No-show" ledger line is written to the guide', (function () { const rs = nsRows(); return rs.length === 1 && Number(rs[0][10]) === 10 && String(rs[0][13]) === 'No-show'; })(), nsRows().map(r => [r[10], r[13]]));
const nsView = (apiTours_({ token: token }).allTours || []).find(s => s.dateKey === DATE && s.time === '16:00' && s.language === 'English');
check('the card shows the no-show state + guide', nsView && nsView.noShow === true && nsView.noShowGuide === 'Carlos', nsView && [nsView && nsView.noShow, nsView && nsView.noShowGuide]);
apiNoShow_({ token: token, dateKey: DATE, time: '16:00', language: 'English', guide: 'Carlos' });   // re-flag
check('re-flagging does NOT duplicate the €10 line (once per tour)', nsRows().length === 1, nsRows().length);
const nsDeny = apiNoShow_({ token: makeToken_('Carlos'), dateKey: DATE, time: '16:00', language: 'English', guide: 'Albert' });
check('a non-manager cannot flag a no-show paying ANOTHER guide', nsDeny && nsDeny.ok === false, nsDeny);
apiNoShow_({ token: token, dateKey: DATE, time: '16:00', language: 'English', clear: '1' });
const nsCleared = (apiTours_({ token: token }).allTours || []).find(s => s.dateKey === DATE && s.time === '16:00' && s.language === 'English');
check('clearing a no-show removes the line + the state', nsRows().length === 0 && nsCleared && !nsCleared.noShow, [nsRows().length, nsCleared && nsCleared.noShow]);

console.log('--- Per-phase timings + seniority-ordered eligible list ---');
const rt = apiTours_({ token: token });
check('response reports per-phase timings (sched/book/ledger)', rt.timings && typeof rt.timings.sched === 'number' && typeof rt.timings.book === 'number' && typeof rt.timings.ledger === 'number', rt.timings);
// Carlos is seniority 1, Albert seniority 2 -> Carlos must sort first, even though
// "Albert" is alphabetically earlier. Proves seniority beats alphabetical.
check('English eligible list is most-senior-first (Carlos before Albert)', (rt.guidesByLanguage.English || [])[0] === 'Carlos', rt.guidesByLanguage.English);

console.log('--- Assign dropdown: per-guide availability status dots (info only, still assignable) ---');
// Direct unit of guideStatusesForShift_ using the real helpers. Target: DATE 12:00 English.
const gbl = { English: ['Carlos', 'Albert', 'Polina'] };
const bm = {
  carlos: [{ ms: shiftStartMs_(DATE, 720), k: 'someother|12:00' }],   // SAME time (12:00) -> busy
  albert: [{ ms: shiftStartMs_(DATE, 840), k: 'someother|14:00' }]    // 2h later, within 5h -> overlap
  // Polina: no tours -> free (once she is confirmed available)
};
// FAIL-SAFE: 'free'/'overlap' require a CONFIRMED availability tick. Seed availability so the
// clash dots are exercised on genuinely-available guides (12:00 -> AM bucket).
__RRX.availBySlot = { fromKey: DATE, toKey: DATE, bySlot: { [DATE + '|AM']: { carlos: true, albert: true, polina: true } } };
const st = guideStatusesForShift_({ dateKey: DATE, minutes: 720, language: 'English' }, gbl, bm);
const byName = {}; st.forEach(s => { byName[s.name] = s.status; });
check('a guide with a SAME-time tour is busy (red)', byName.Carlos === 'busy', byName);
check('a guide with a tour within the 5h window is overlap (yellow)', byName.Albert === 'overlap', byName);
check('an available guide with no clash is free (green)', byName.Polina === 'free', byName);
check('EVERY language guide is listed (assignable regardless of status)', st.length === 3, st.map(s => s.name));
// FAIL-SAFE: with NO availability data for a date, a guide is NOT shown available — grey
// 'unavailable', never green. This is the exact bug that scheduled guides onto days nobody marked.
__RRX.availBySlot = { fromKey: '', toKey: '', bySlot: {} };
const stNoData = guideStatusesForShift_({ dateKey: DATE, minutes: 720, language: 'English' }, { English: ['Polina'] }, {});
check('no availability data for a date -> unavailable (fail-safe, never free)', stNoData[0].status === 'unavailable', stNoData);
// A guide's OWN assignment on THIS shift must not mark them busy against themselves.
const selfKey = shiftKeyFull_({ dateKey: DATE, minutes: 720, language: 'English' });
__RRX.availBySlot = { fromKey: DATE, toKey: DATE, bySlot: { [DATE + '|AM']: { carlos: true } } };
const selfSt = guideStatusesForShift_({ dateKey: DATE, minutes: 720, language: 'English' },
  { English: ['Carlos'] }, { carlos: [{ ms: shiftStartMs_(DATE, 720), k: selfKey }] });
check('a guide assigned to THIS shift is NOT marked busy by their own assignment', selfSt[0].status === 'free', selfSt);
__RRX.availBySlot = null;   // clear the injected memo so later tests recompute availability normally
// Dots are now LAZY: the tours payload no longer computes them for every card (that was the
// 4-6s mgrOpts cost); each card carries guideOptions = [] and its eligible list, and the
// on-demand action=guideopts returns the dots for ONE shift when a manager opens its dropdown.
const someTour = (rt.allTours || [])[0];
check('tours payload no longer eager-computes dots (guideOptions empty, eligible present)',
  !!someTour && Array.isArray(someTour.guideOptions) && someTour.guideOptions.length === 0 && Array.isArray(someTour.eligible),
  someTour && { go: someTour.guideOptions, el: someTour.eligible });
const goResp = apiGuideOpts_({ token: token, dateKey: someTour.dateKey, time: someTour.time,
  language: someTour.language, sfExt: someTour.sfExt ? 1 : '', isPrivate: someTour.isPrivate ? 1 : '', privIndex: someTour.privIndex || 1 });
check('action=guideopts returns [{name,status}] dots for ONE shift on demand',
  goResp && goResp.ok && Array.isArray(goResp.guideOptions) &&
  goResp.guideOptions.every(o => o.name && ['free','overlap','busy','unavailable','vacation'].indexOf(o.status) !== -1),
  goResp && goResp.guideOptions);
check('action=guideopts is manager-only (a bad token is rejected)', apiGuideOpts_({ token: 'nope' }).ok === false, null);

console.log('--- Manager window: near tours load first, far tours behind "Load more" ---');
const FAR = dayKey(40);
en.getRange(4, 1, 1, 9).setValues([
  ['Far Future', '+34600555000', 2, new Date(FAR + 'T12:00:00'), '10:00 AM', 'GetYourGuide', 30, 'GYGE2EFAR', '']]);
const rw = apiTours_({ token: token });                       // default near window
check('response carries a freshness timestamp (HH:mm:ss)', /^\d{1,2}:\d{2}:\d{2}$/.test(rw.now || ''), rw.now);
check('default load window is 3 days (both roles)', rw.windowDays === 3, rw.windowDays);
check('a 40-day-out tour is NOT in the default window', !(rw.allTours || []).some(s => s.dateKey === FAR), FAR);
check('hasMore flags there are tours beyond the window', rw.hasMore === true, rw.hasMore);
const rw2 = apiTours_({ token: token, days: 45 });            // "Load more"
check('Load more (days=45) brings the far tour in', (rw2.allTours || []).some(s => s.dateKey === FAR), FAR);
check('with the full window there is nothing more to load', rw2.hasMore === false, rw2.hasMore);

console.log('--- Timing: each real portal operation is bounded, and repeats do not grow the grid ---');
const time = fn => { const t = Date.now(); fn(); return Date.now() - t; };
const p95 = a => { const s = a.slice().sort((x, y) => x - y); return s[Math.min(s.length - 1, Math.ceil(0.95 * s.length) - 1)]; };
const toursMs = [], assignMs = [], saveMs = [];
for (let i = 0; i < 6; i++) toursMs.push(time(() => apiTours_({ token: token })));
for (let i = 0; i < 6; i++) assignMs.push(time(() => apiAssign_({ token: token, dateKey: DATE, time: '10:00', language: 'English', guide: (i % 2 ? 'Carlos' : 'Albert'), force: '1' })));
for (let i = 0; i < 6; i++) saveMs.push(time(() => apiSave_({ token: token, data: JSON.stringify(data) })));
console.log('  apiTours_  p95=' + p95(toursMs) + 'ms max=' + Math.max.apply(null, toursMs) + 'ms');
console.log('  apiAssign_ p95=' + p95(assignMs) + 'ms max=' + Math.max.apply(null, assignMs) + 'ms');
console.log('  apiSave_   p95=' + p95(saveMs) + 'ms max=' + Math.max.apply(null, saveMs) + 'ms');
// In node these are ~instant; a hard cap catches a runaway loop / O(n^2) blow-up.
check('apiTours_ does bounded work (no runaway)', Math.max.apply(null, toursMs) < 2000, Math.max.apply(null, toursMs));
check('apiAssign_ does bounded work', Math.max.apply(null, assignMs) < 2000, Math.max.apply(null, assignMs));
check('apiSave_ does bounded work', Math.max.apply(null, saveMs) < 2000, Math.max.apply(null, saveMs));
// The real regression guard: 6 more assigns must NOT accumulate grid rows.
const gv3 = control.getSheetByName('Schedule_English').getDataRange().getDisplayValues();
check('after many repeated assigns the grid STILL has a single row', gv3.filter((row, i) => i >= 2 && row[0] === label).length === 1, gv3.map(x => x[0]));

console.log('--- Weekly recurring default guide fills an unassigned slot ---');
const wsheet = control.getSheetByName('Weekly_Schedule');
wsheet.getRange(1, 7).setValue('Guide');
wsheet.getRange(2, 1, 1, 7).setValues([[dayNameFromKey_(DATE), '17:00', 'English', 1, '', '', 'Carlos']]);
const rWeekly = apiTours_({ token: token, days: 45 });
const wshift = (rWeekly.allTours || []).filter(s => s.dateKey === DATE && s.time === '17:00' && s.language === 'English');
check('the weekly default (Carlos) fills the unassigned 17:00 English slot', wshift.length === 1 && (wshift[0].assigned || []).indexOf('Carlos') !== -1, wshift[0] && wshift[0].assigned);
// A manual assignment on that date must OVERRIDE the weekly default.
apiAssign_({ token: token, dateKey: DATE, time: '17:00', language: 'English', guide: 'Albert', force: '1' });
const rOverride = apiTours_({ token: token, days: 45 });
const oshift = (rOverride.allTours || []).filter(s => s.dateKey === DATE && s.time === '17:00' && s.language === 'English');
check('a manual assignment overrides the weekly default (Albert wins that day)', oshift.length === 1 && (oshift[0].assigned || []).indexOf('Albert') !== -1 && (oshift[0].assigned || []).indexOf('Carlos') === -1, oshift[0] && oshift[0].assigned);

console.log('--- Delete a tour: frees the guide (clears the grid cell); column prune is DEFERRED ---');
const DEL = dayKey(6);   // an isolated slot nothing else touches
apiAssign_({ token: token, dateKey: DEL, time: '19:00', language: 'English', guide: 'Carlos', force: '1' });
let gEng = control.getSheetByName('Schedule_English').getDataRange().getDisplayValues();
const delColIdx = gEng[1].findIndex(h => /(^|\D)19:00|7:00 PM/.test(String(h)));
check('assigning created a 19:00 column', delColIdx > -1, gEng[1]);
// The date row for DEL, before the close: Carlos is in the 19:00 cell.
const delRowIdx = gEng.findIndex((row, i) => i >= 2 && gridLabelToKey_(String(row[0] || '').trim(),
  gridAnchor_(String(control.getSheetByName('Schedule_English').getRange(1, 1).getDisplayValue() || ''))) === DEL);
check('the 19:00 cell held the assigned guide before close', delRowIdx > -1 && /Carlos/.test(String(gEng[delRowIdx][delColIdx] || '')), delRowIdx > -1 ? gEng[delRowIdx][delColIdx] : null);
apiCloseShift_({ token: token, id: shiftKey_(DEL, 19 * 60, 'english') });
gEng = control.getSheetByName('Schedule_English').getDataRange().getDisplayValues();
// The ESSENTIAL effect: the guide is cleared from the cell (freed). The empty
// column is NOT pruned synchronously any more — that cosmetic housekeeping was
// moved off closeShift's locked path (it cost ~20s and stalled the whole portal);
// the weekly makeSchedule prunes + restyles instead. So we assert the CELL is
// empty, not that the column is gone.
check('after close the guide is cleared from the 19:00 cell (freed)', delRowIdx === -1 || String(gEng[delRowIdx][delColIdx] || '').trim() === '', delRowIdx > -1 ? gEng[delRowIdx][delColIdx] : '(row gone)');
const rDel = apiTours_({ token: token, days: 45 });
check('the deleted tour no longer appears (no bookings -> gone)', !(rDel.allTours || []).some(s => s.dateKey === DEL && s.time === '19:00' && s.language === 'English'), null);

console.log('--- Portal Feed: the portal reads reservations from one tab (with check-in cols for Phase 2) ---');
// (All earlier assertions ran with NO feed tab -> they exercised the fallback
//  to the per-language read, proving the fallback works.)
const feed = booking.insertSheet('Portal Feed');
feed.getRange(1, 1, 1, 14).setValues([['Date', 'Time', 'Language', 'Name', 'Phone', 'Adults', 'Children',
  'Source', 'Income', 'Booking ID', 'Notes', 'Manager note', 'Checked-in', 'Check-in time']]);
feed.getRange(2, 2, 1, 1).setNumberFormat('@'); feed.getRange(2, 10, 1, 1).setNumberFormat('@'); feed.getRange(2, 14, 1, 1).setNumberFormat('@');
feed.getRange(2, 1, 1, 14).setValues([[DATE, '10:00 AM', 'English', 'Dana Ortiz', '+34600111222', 2, 0,
  'GetYourGuide', 30, 'GYGE2E001', '', 'hello note', 2, '10:03']]);
const fx = readPortalFeed_();
const fk = shiftKey_(DATE, 600, 'english');
check('readPortalFeed_ indexes the booking by shift', !!(fx && fx[fk] && fx[fk][0].bookingId === 'GYGE2E001'), fx && Object.keys(fx));
check('feed carries the manager note', fx[fk][0].manualNote === 'hello note', fx[fk][0].manualNote);
check('feed carries the check-in for Phase 2 (feedCheckedIn=2, at 10:03)', fx[fk][0].feedCheckedIn === 2 && fx[fk][0].feedCheckedAt === '10:03', [fx[fk][0].feedCheckedIn, fx[fk][0].feedCheckedAt]);

console.log('--- Check-in on the feed: write mirrors to the feed, union read shows it ---');
// writeFeedCheckin_ upserts the feed row's own columns (M/N) by booking id. A
// later write may RAISE the count but must KEEP the first check-in time — the
// same no-reset guarantee as the ledger (so a re-save never collapses times).
const wrote = writeFeedCheckin_('GYGE2E001', 3, '10:09');
const feedRow = feed.getRange(2, 1, 1, 14).getValues()[0];
check('writeFeedCheckin_ raises the count but KEEPS the first time (M=3, N=10:03)', wrote === true && Number(feedRow[12]) === 3 && String(feedRow[13]) === '10:03', [feedRow[12], feedRow[13]]);
// The union read surfaces a check-in that lives ONLY in the feed (no ledger row).
const rUnion = apiTours_({ token: token, days: 45 });
const uShift = (rUnion.allTours || []).filter(s => s.dateKey === DATE && s.time === '10:00' && s.language === 'English');
const uBk = uShift.length ? uShift[0].bookings.find(b => b.bookingId === 'GYGE2E001') : null;
check('the portal shows the feed check-in via the union read', uBk && uBk.checked === true && uBk.checkedIn === 3, uBk);
check('the feed keeps the ORIGINAL check-in time (10:03, not reset to 10:09)', uBk && uBk.checkedAt === '10:03', uBk && uBk.checkedAt);
check('the feed-present poll does NOT open the ledger (the ~3s win; feed is authoritative)', rUnion.timings && typeof rUnion.timings.ledger === 'undefined', rUnion.timings);

console.log('--- Correct a check-in count DOWN: the feed + union read follow the save (a group that was not full) ---');
// A feed row for a booking we will check in, then correct down (not capped).
const feedDownRow = feed.getLastRow() + 1;
feed.getRange(feedDownRow, 2, 1, 1).setNumberFormat('@'); feed.getRange(feedDownRow, 10, 1, 1).setNumberFormat('@');
feed.getRange(feedDownRow, 1, 1, 14).setValues([[DATE, '10:00 AM', 'English', 'Partial Group', '+1', 4, 0, 'GetYourGuide', 40, 'GYGDOWN1', '', '', '', '']]);
const saveCount = (n) => apiSave_({ token: token, data: JSON.stringify({ dateKey: DATE, time: '10:00', timeLabel: '10:00 AM', day: '', language: 'English', guide: 'Carlos',
  bookings: [{ bookingId: 'GYGDOWN1', source: 'GetYourGuide', name: 'Partial Group', phone: '+1', guests: 4, children: 0, income: 40, isPrivate: false, manualNote: '', checked: true, checkedIn: n, guideIndex: 1 }] }) });
const readDown = () => { const bk = ((apiTours_({ token: token, days: 45 }).allTours || []).find(s => s.dateKey === DATE && s.time === '10:00' && s.language === 'English') || {}).bookings || []; return bk.find(b => b.bookingId === 'GYGDOWN1'); };
saveCount(4); const upRow = readDown();
check('checks in at the full count (4)', upRow && upRow.checked === true && upRow.checkedIn === 4, upRow);
saveCount(2); const downRow = readDown();
check('a correction DOWN persists through the union read (2, not capped at the earlier 4)', downRow && downRow.checked === true && downRow.checkedIn === 2, downRow);
check('the feed row itself was lowered to 2 (M column)', Number(feed.getRange(feedDownRow, 13, 1, 1).getValue()) === 2, feed.getRange(feedDownRow, 13, 1, 1).getValue());

console.log('--- Stage 4: the poll builds shifts FROM THE FEED (no schedule-grid read) ---');
writeFeedGuide_(DATE, '10:00', 'English', false, 'Carlos');       // assign via the feed Guide column
ensureFeedShiftRow_(DATE, '15:00', 'English', false, 'Albert');   // an EMPTY assignable shift (no weekly rule at 15:00)
const rs4 = apiTours_({ token: token, days: 45 });
check('feed-only: the poll did NOT read the schedule grid (no sched phase)', rs4.timings && rs4.timings.sched === undefined, rs4.timings);
const s10 = (rs4.allTours || []).find(s => s.dateKey === DATE && s.time === '10:00' && s.language === 'English');
check('a shift with bookings takes its guide from the FEED (Carlos)', s10 && (s10.assigned || []).indexOf('Carlos') !== -1, s10 && s10.assigned);
check('the guest list excludes the shift placeholder (real bookings only)', s10 && s10.bookings.length >= 1 && s10.bookings.every(b => b.bookingId), s10 && s10.bookings.map(b => b.bookingId));
const s15 = (rs4.allTours || []).find(s => s.dateKey === DATE && s.time === '15:00' && s.language === 'English');
check('an EMPTY shift shows from its placeholder row, assigned to Albert', s15 && (s15.assigned || []).indexOf('Albert') !== -1 && s15.bookings.length === 0, s15 && [s15 && s15.assigned, s15 && s15.bookings.length]);
removeFeedShiftRow_(DATE, '15:00', 'English', false);
const rs4b = apiTours_({ token: token, days: 45 });
check('removing the placeholder drops the empty shift', !(rs4b.allTours || []).some(s => s.dateKey === DATE && s.time === '15:00' && s.language === 'English'), null);

console.log('--- Manager UNDO check-in: clears the ledger row + feed M/N atomically ---');
// Seed a check-in in BOTH stores for a fresh booking, then undo it.
apiSave_({ token: token, data: JSON.stringify({ dateKey: DATE, time: '10:00', timeLabel: '10:00 AM', day: '', language: 'English', guide: 'Carlos',
  bookings: [{ bookingId: 'GYGUNDO1', source: 'GetYourGuide', name: 'Undo Me', phone: '+1', guests: 2, children: 0, income: 30, isPrivate: false, manualNote: '', checked: true, checkedIn: 2 }] }) });
const undoBefore = readLedgerForGuides_(['Carlos']).checkins;
check('the seeded check-in is in the ledger', Object.keys(undoBefore).some(k => k.indexOf('GYGUNDO1') !== -1), Object.keys(undoBefore));
const feedVerBeforeUndo = String(__mock.PROPS['PORTAL_FEED_VER'] || '0');
const rUn = apiUncheckin_({ token: token, bookingId: 'GYGUNDO1' });
check('apiUncheckin_ ok + removed a ledger row', rUn && rUn.ok === true && rUn.removed >= 1, rUn);
const undoAfter = readLedgerForGuides_(['Carlos']).checkins;
check('the ledger no longer has that check-in', !Object.keys(undoAfter).some(k => k.indexOf('GYGUNDO1') !== -1), Object.keys(undoAfter));
check('undo bumps the feed version so the portal reflects it next load', String(__mock.PROPS['PORTAL_FEED_VER'] || '0') !== feedVerBeforeUndo, [feedVerBeforeUndo, __mock.PROPS['PORTAL_FEED_VER']]);
check('a non-manager cannot undo (managers only)', (function(){ const r = apiUncheckin_({ token: makeToken_('Carlos'), bookingId: 'X' }); return r && r.ok === false && /manager/i.test(r.error || ''); })(), null);

console.log('--- Save reports write timings + refreshes ONLY the feed cache (freshness) ---');
const feedVerBefore = String(__mock.PROPS['PORTAL_FEED_VER'] || '0');
const globalVerBefore = String(__mock.PROPS['PORTAL_CACHE_VER'] || '0');
const rSave = apiSave_({ token: token, data: JSON.stringify(data) });
check('apiSave_ returns per-phase write timings (ledger/feed/flush)', rSave.ok && rSave.timings && ('ledger' in rSave.timings) && ('feed' in rSave.timings) && ('flush' in rSave.timings), rSave.timings);
check('a check-in bumps the FEED cache version -> next load reads it (Up to date is true)', String(__mock.PROPS['PORTAL_FEED_VER'] || '0') !== feedVerBefore, [feedVerBefore, __mock.PROPS['PORTAL_FEED_VER']]);
check('a check-in does NOT bump the global cache (schedule/guides/weekly stay warm)', String(__mock.PROPS['PORTAL_CACHE_VER'] || '0') === globalVerBefore, [globalVerBefore, __mock.PROPS['PORTAL_CACHE_VER']]);

console.log('--- Private tours: "Paid private" rate + private/regular kept separate in the ledger ---');
const ratesSheet = ledgerSS_().getSheetByName('Rates');
ratesSheet.getRange(ratesSheet.getLastRow() + 1, 1, 1, 2).setValues([['Paid private - we owe guide (€ per private tour)', 80]]);
check('readRates_ reads the "Paid private" label (80)', readRates_().privatePay === 80, readRates_().privatePay);
// The owner's live label style: "Paid SF tour - we owe guide (€ per checked-in
// person)" (no platform named) must set EVERY SF source, even though it says
// neither "exterior" nor "sagrada".
ratesSheet.getRange(ratesSheet.getLastRow() + 1, 1, 1, 2).setValues([['Paid SF tour - we owe guide (€ per checked-in person)', 3]]);
const sfR = readRates_();
check('readRates_ reads a plain "Paid SF tour" label for GYG-SF', sfR.sfPay['GYG-SF'] === 3, sfR.sfPay);
check('… and applies the same generic SF rate to Viator-SF', sfR.sfPay['Viator-SF'] === 3, sfR.sfPay);
// A platform-specific row overrides just that platform.
ratesSheet.getRange(ratesSheet.getLastRow() + 1, 1, 1, 2).setValues([['SF exterior (Viator) - we owe guide (€ per checked-in person)', 5]]);
const sfR2 = readRates_();
check('a "(Viator)" SF row overrides only Viator-SF', sfR2.sfPay['Viator-SF'] === 5 && sfR2.sfPay['GYG-SF'] === 3, sfR2.sfPay);
// A private and a regular tour at the SAME slot must not wipe each other in the ledger.
const lrow = (bid, type, we) => makeLedgerRow_({ dateKey: DATE, day: 'x', timeLabel: '4:00 PM', language: 'English',
  bookingName: bid, phone: '', source: 'GetYourGuide', guests: 1, children: 0, checkedIn: 1, weOwe: we, theyOwe: 0, rrMakes: 0, type: type, bookingId: bid, note: '' });
writeGuideLedger_('Carlos', DATE, '16:00', 'English', [lrow('REG1', 'Paid', 10)]);
writeGuideLedger_('Carlos', DATE, '16:00', 'English', [lrow('PRIV1', 'Private', 80)]);   // same slot, private
const carLedger = ledgerSS_().getSheetByName('Carlos').getDataRange().getValues();
check('the private check-in does NOT wipe the regular one at the same slot',
  carLedger.some(r => String(r[LEDGER_BOOKINGID_COL]) === 'REG1') && carLedger.some(r => String(r[LEDGER_BOOKINGID_COL]) === 'PRIV1'),
  carLedger.map(r => r[LEDGER_BOOKINGID_COL]).filter(Boolean));

console.log('--- Data retention (GDPR): clears OLD guest name+phone, keeps recent + counts ---');
const drs = control.insertSheet('DR_Test');
drs.getRange(1, 1, 3, 4).setValues([
  ['Name', 'Phone', 'Guests', 'Tour date'],
  ['Old Guest', '+34600000001', 2, '2023-01-15'],   // > 12 months ago -> should clear
  ['Recent Guest', '+34600000002', 3, dayKey(-5)]]); // 5 days ago -> should keep
const drCut = dataRetentionCutoffKey_();
const drDry = purgeSheetPII_(drs, 3, [0, 1], drCut, true);
check('dry run flags exactly the 1 old record', drDry === 1, drDry);
check('dry run changes NOTHING (old name still present)', drs.getRange(2, 1).getValue() === 'Old Guest', drs.getRange(2, 1).getValue());
const drPurge = purgeSheetPII_(drs, 3, [0, 1], drCut, false);
check('purge clears exactly the 1 old record', drPurge === 1, drPurge);
check('old guest NAME is cleared', drs.getRange(2, 1).getValue() === '', drs.getRange(2, 1).getValue());
check('old guest PHONE is cleared', drs.getRange(2, 2).getValue() === '', drs.getRange(2, 2).getValue());
check('old row KEEPS its anonymized count (2)', Number(drs.getRange(2, 3).getValue()) === 2, drs.getRange(2, 3).getValue());
check('recent guest is UNTOUCHED', drs.getRange(3, 1).getValue() === 'Recent Guest', drs.getRange(3, 1).getValue());
check('a second purge is a no-op (idempotent)', purgeSheetPII_(drs, 3, [0, 1], drCut, false) === 0, null);

console.log('--- MANAGER HISTORY: last 2 days from Past2Days (mark no-shows, undo check-ins) ---');
const YDAY = dayKey(-1);
const past = booking.insertSheet('Past2Days');
past.getRange(1, 1, 1, 16).setValues([['Date', 'Time', 'Language', 'Name', 'Phone', 'Adults', 'Children',
  'Source', 'Income', 'Booking ID', 'Notes', 'Manager note', 'Checked-in', 'Check-in time', 'Guide', 'Type']]);
past.getRange(2, 2, 3, 1).setNumberFormat('@'); past.getRange(2, 10, 3, 1).setNumberFormat('@'); past.getRange(2, 14, 3, 1).setNumberFormat('@');
past.getRange(2, 1, 3, 16).setValues([
  [YDAY, '10:00 AM', 'English', 'Hist One', '+34600000010', 3, 0, 'GetYourGuide', 45, 'HIST001', '', '', 3, '10:05', 'Carlos', 'booking'],
  [YDAY, '03:00 PM', 'English', 'Hist Two', '+34600000011', 4, 0, 'Guruwalk', 0, 'HIST002', '', '', '', '', 'Carlos', 'booking'],
  [YDAY, '05:00 PM', 'English', 'Hist Three', '+34600000012', 2, 0, 'GetYourGuide', 30, 'HIST003', '', '', 2, '17:05', 'Albert', 'booking']]);
let rHist = apiHistory_({ token: token });
check('apiHistory_ ok for a manager, flagged history, current month editable', rHist && rHist.ok === true && rHist.history === true && rHist.editable === true && /^\d{4}-\d{2}$/.test(rHist.month || '') && Array.isArray(rHist.months), rHist && rHist.error);
const h1 = (rHist.tours || []).find(t => t.dateKey === YDAY && t.time === '10:00' && t.language === 'English');
const h2 = (rHist.tours || []).find(t => t.dateKey === YDAY && t.time === '15:00' && t.language === 'English');
check('a past tour surfaces with its guide (Carlos) from the snapshot', h1 && (h1.assigned || []).indexOf('Carlos') !== -1, h1 && h1.assigned);
check('the past tour shows its check-in from the snapshot M/N', h1 && h1.bookings.some(b => b.bookingId === 'HIST001' && b.checked === true && b.checkedIn === 3), h1 && h1.bookings);
check('the un-checked past tour shows its guest as not checked in', h2 && h2.bookings.some(b => b.bookingId === 'HIST002' && b.checked === false), h2 && h2.bookings);
check('a MANAGER sees ALL guides\' past tours (incl. Albert\'s)', (rHist.tours || []).some(t => t.dateKey === YDAY && t.time === '17:00' && (t.assigned || []).indexOf('Albert') !== -1), (rHist.tours || []).map(t => t.time));
// GUIDE history: Carlos can open it, flagged non-manager, and sees ONLY his own tours.
const rGuide = apiHistory_({ token: makeToken_('Carlos') });
check('a GUIDE can open history (not managers-only), flagged manager:false', rGuide && rGuide.ok === true && rGuide.history === true && rGuide.manager === false, rGuide && rGuide.error);
check('the guide sees their OWN past tours (HIST001/HIST002)', (rGuide.tours || []).some(t => t.bookings.some(b => b.bookingId === 'HIST001')) && (rGuide.tours || []).some(t => t.bookings.some(b => b.bookingId === 'HIST002')), (rGuide.tours || []).map(t => t.time));
check('the guide does NOT see another guide\'s tour (Albert\'s HIST003) or its guests', !(rGuide.tours || []).some(t => (t.bookings || []).some(b => b.bookingId === 'HIST003')), (rGuide.tours || []).map(t => t.time));
// Mark the un-checked past tour as a total no-show (the guide is still paid).
const nsPast = apiNoShow_({ token: token, dateKey: YDAY, time: '15:00', language: 'English', guide: 'Carlos' });
check('apiNoShow_ accepts a PAST tour (history window)', nsPast && nsPast.ok === true, nsPast);
rHist = apiHistory_({ token: token });
const h2b = (rHist.tours || []).find(t => t.dateKey === YDAY && t.time === '15:00' && t.language === 'English');
check('the past no-show shows on the history card (paid to Carlos)', h2b && h2b.noShow === true && h2b.noShowGuide === 'Carlos', h2b && [h2b && h2b.noShow, h2b && h2b.noShowGuide]);
// MANAGER REMOVES the past no-show -> it disappears from the history card.
const nsClear = apiNoShow_({ token: token, dateKey: YDAY, time: '15:00', language: 'English', guide: 'Carlos', clear: '1' });
check('apiNoShow_ clear ok for a manager on a PAST tour', nsClear && nsClear.ok === true && nsClear.cleared === true, nsClear);
rHist = apiHistory_({ token: token });
const h2c = (rHist.tours || []).find(t => t.dateKey === YDAY && t.time === '15:00' && t.language === 'English');
check('removing the no-show clears it from the history card', h2c && !h2c.noShow, h2c && h2c.noShow);
// Undo the past check-in: clears the snapshot's M/N, so history shows it un-checked.
const unPast = apiUncheckin_({ token: token, bookingId: 'HIST001' });
check('apiUncheckin_ ok for a past-tour check-in', unPast && unPast.ok === true, unPast);
rHist = apiHistory_({ token: token });
const h1b = (rHist.tours || []).find(t => t.dateKey === YDAY && t.time === '10:00' && t.language === 'English');
check('undo clears the past check-in in the history view (snapshot M/N cleared)', h1b && h1b.bookings.some(b => b.bookingId === 'HIST001' && b.checked === false), h1b && h1b.bookings);

// REGRESSION: a past tour whose check-in lives ONLY in the ledger (no Past2Days
// snapshot row) must still show the check-in + the guide who ran it — the whole
// point of History. Seed the Completed Log (roster) + a ledger check-in, NO snapshot.
const clog = booking.insertSheet('Completed Log');
clog.getRange(1, 1, 1, 12).setValues([['Date', 'Time', 'Language', 'Name', 'Phone', 'Adults', 'Children', 'Source', 'Income', 'Booking ID', 'Notes', 'Logged']]);
clog.getRange(2, 2, 1, 1).setNumberFormat('@'); clog.getRange(2, 10, 1, 1).setNumberFormat('@');
clog.getRange(2, 1, 1, 12).setValues([[new Date(YDAY + 'T12:00:00'), '11:00 AM', 'English', 'Ledger Only', '+34600000020', 2, 0, 'Guruwalk', 0, 'HISTLED1', '', '']]);
writeGuideLedger_('Carlos', YDAY, '11:00', 'English', [makeLedgerRow_({ dateKey: YDAY, day: dayNameFromKey_(YDAY), timeLabel: '11:00 AM', language: 'English',
  bookingName: 'Ledger Only', phone: '+34600000020', source: 'Guruwalk', guests: 2, children: 0, checkedIn: 2, weOwe: 0, theyOwe: 10, rrMakes: 10, type: 'Free', bookingId: 'HISTLED1', note: '' })]);
rHist = apiHistory_({ token: token });
const hL = (rHist.tours || []).find(t => t.dateKey === YDAY && t.time === '11:00' && t.language === 'English');
check('a ledger-only past tour surfaces (roster from Completed Log)', hL && hL.bookings.some(b => b.bookingId === 'HISTLED1'), hL && hL.bookings);
check('its check-in shows from the LEDGER even with no snapshot row', hL && hL.bookings.some(b => b.bookingId === 'HISTLED1' && b.checked === true && b.checkedIn === 2), hL && hL.bookings);
check('the tour guide is recovered from the ledger (Carlos)', hL && (hL.assigned || []).indexOf('Carlos') !== -1, hL && hL.assigned);

// ===== A: a SPLIT past tour shows ALL the guides who ran it, not just one =====
// A 22-guest group ran with TWO guides; each checked in part of it, so each guest sits in a
// DIFFERENT guide's ledger tab. Last-wins used to collapse this to one guide (and then wrongly
// flagged the tour understaffed). History must now union both.
console.log('--- History A: a two-guide past tour shows BOTH guides (ledger union) ---');
clog.getRange(clog.getLastRow() + 1, 1, 2, 12).setValues([
  [new Date(YDAY + 'T12:00:00'), '11:30 AM', 'English', 'Split A', '+34600000030', 10, 0, 'Guruwalk', 0, 'HISTSPLITA', '', ''],
  [new Date(YDAY + 'T12:00:00'), '11:30 AM', 'English', 'Split B', '+34600000031', 12, 0, 'Guruwalk', 0, 'HISTSPLITB', '', '']]);
writeGuideLedger_('Carlos', YDAY, '11:30', 'English', [makeLedgerRow_({ dateKey: YDAY, day: dayNameFromKey_(YDAY), timeLabel: '11:30 AM', language: 'English',
  bookingName: 'Split A', phone: '+34600000030', source: 'Guruwalk', guests: 10, children: 0, checkedIn: 10, weOwe: 0, theyOwe: 0, rrMakes: 0, type: 'Free', bookingId: 'HISTSPLITA', note: '' })]);
writeGuideLedger_('Albert', YDAY, '11:30', 'English', [makeLedgerRow_({ dateKey: YDAY, day: dayNameFromKey_(YDAY), timeLabel: '11:30 AM', language: 'English',
  bookingName: 'Split B', phone: '+34600000031', source: 'Guruwalk', guests: 12, children: 0, checkedIn: 12, weOwe: 0, theyOwe: 0, rrMakes: 0, type: 'Free', bookingId: 'HISTSPLITB', note: '' })]);
rHist = apiHistory_({ token: token });
const hSplit = (rHist.tours || []).find(t => t.dateKey === YDAY && t.time === '11:30' && t.language === 'English');
check('a SPLIT past tour shows BOTH guides from the ledger (not last-wins)', hSplit && (hSplit.assigned || []).indexOf('Carlos') !== -1 && (hSplit.assigned || []).indexOf('Albert') !== -1, hSplit && hSplit.assigned);
check('the split tour exposes the full guide set as coGuides', hSplit && (hSplit.coGuides || []).length === 2, hSplit && hSplit.coGuides);
check('a 22-guest/2-guide past tour is FULL but NOT understaffed (A fixes the mis-fire)', hSplit && hSplit.full === true && hSplit.understaffed === false, hSplit && [hSplit && hSplit.full, hSplit && hSplit.understaffed, hSplit && hSplit.assigned]);
// Each co-guide still sees the tour as theirs — Carlos no longer vanishes from his own co-run tour.
const rCsplit = apiHistory_({ token: makeToken_('Carlos') });
const rAsplit = apiHistory_({ token: makeToken_('Albert') });
check('Carlos still sees the co-run tour (his slice HISTSPLITA)', (rCsplit.tours || []).some(t => t.time === '11:30' && t.bookings.some(b => b.bookingId === 'HISTSPLITA')), (rCsplit.tours || []).map(t => t.time));
check('Albert also sees the co-run tour (his slice HISTSPLITB)', (rAsplit.tours || []).some(t => t.time === '11:30' && t.bookings.some(b => b.bookingId === 'HISTSPLITB')), (rAsplit.tours || []).map(t => t.time));

console.log('--- Manager REMOVE a booking: row + feed gone, bridge trashes the source email ---');
// A cancellation that never arrived automatically. Seed a fresh booking in BOTH
// the language tab and the feed, then remove it.
en.getRange(en.getLastRow() + 1, 1, 1, 9).setValues([
  ['Cancel Me', '+34600999000', 2, new Date(DATE + 'T12:00:00'), '10:00 AM', 'GetYourGuide', 30, 'GYGKILL1', '']]);
feed.getRange(feed.getLastRow() + 1, 1, 1, 14).setValues([
  [DATE, '10:00 AM', 'English', 'Cancel Me', '+34600999000', 2, 0, 'GetYourGuide', 30, 'GYGKILL1', '', '', '', '']]);
// The admin bridge must be configured + reachable for the durable (email-trash) path.
PropertiesService.getScriptProperties().setProperty('BOOKING_WEBAPP_URL', 'https://example.com/exec');
PropertiesService.getScriptProperties().setProperty('ADMIN_KEY', 'testkey');
let bridgeCall = null;
const _fetch = UrlFetchApp.fetch;
UrlFetchApp.fetch = (u) => { bridgeCall = String(u); return { getResponseCode: () => 200, getContentText: () => '{"ok":true,"trashed":1}' }; };
const inTab = () => en.getRange(2, 1, Math.max(1, en.getLastRow() - 1), 9).getValues().some(r => String(r[7]) === 'GYGKILL1');
const inFeed = () => feed.getRange(2, 1, Math.max(1, feed.getLastRow() - 1), 14).getValues().some(r => String(r[9]) === 'GYGKILL1');
check('the booking is present before removal (tab + feed)', inTab() && inFeed(), [inTab(), inFeed()]);
const feedVerBeforeRm = String(__mock.PROPS['PORTAL_FEED_VER'] || '0');
const rRm = apiRemoveBooking_({ token: token, bookingId: 'GYGKILL1', language: 'English' });
UrlFetchApp.fetch = _fetch;
check('apiRemoveBooking_ ok + durable (bridge trashed the email)', rRm && rRm.ok === true && rRm.removed === true && rRm.durable === true, rRm);
check('the booking row is gone from the language tab', !inTab(), inTab());
check('the booking row is gone from the Portal Feed', !inFeed(), inFeed());
const cx = ledgerSS_().getSheetByName('Cancellations');
check('a Cancellations tab is created in the ledger', !!cx, null);
const cxRows = cx ? cx.getRange(1, 1, cx.getLastRow(), 12).getValues() : [];
check('the cancellation row keeps full info (id, name, guests, who, language)',
  cxRows.some(r => String(r[10]) === 'GYGKILL1' && String(r[5]) === 'Cancel Me' &&
    Number(r[7]) === 2 && String(r[1]) === 'Albert' && String(r[4]) === 'English'),
  cxRows.slice(1));
check('removal called the bridge with fn=trashBookingConfirmation + the id', /fn=trashBookingConfirmation/.test(bridgeCall || '') && /GYGKILL1/.test(bridgeCall || ''), bridgeCall);
check('removal bumps the feed version so the portal reflects it next load', String(__mock.PROPS['PORTAL_FEED_VER'] || '0') !== feedVerBeforeRm, [feedVerBeforeRm, __mock.PROPS['PORTAL_FEED_VER']]);
check('a non-manager cannot remove a booking', (function () { const r = apiRemoveBooking_({ token: makeToken_('Carlos'), bookingId: 'GYGE2E001', language: 'English' }); return r && r.ok === false && /manager/i.test(r.error || ''); })(), null);
check('removing an unknown id fails cleanly (not found, nothing deleted)', (function () { const r = apiRemoveBooking_({ token: token, bookingId: 'NOPE999', language: 'English' }); return r && r.ok === false; })(), null);

console.log('--- Self-test fix: a created Testing booking surfaces via the FEED (was FAIL in prod), then cleans up ---');
// The live portal reads the Portal Feed, so createTestBookingRow_ must also write
// a feed row + bump the cache — else the "surfaces as a shift" step fails on feed lag.
const stDate = dayKey(2);
createTestBookingRow_('English', stDate, '1:37 PM', 'Testing English', 'TEST-ENGLISH-ST1', 2);
const stShift = (apiTours_({ token: token, days: 10 }).allTours || []).find(s =>
  s.dateKey === stDate && s.time === '13:37' && s.language === 'English' &&
  (s.bookings || []).some(b => b.bookingId === 'TEST-ENGLISH-ST1'));
check('a just-created Testing booking surfaces as a shift via the portal (feed)', !!stShift, stShift && stShift.bookings.map(b => b.bookingId));
// SF self-test leg: createTestBookingRow_(…, isSf) must surface as its OWN SF card.
createTestBookingRow_('English', stDate, '1:37 PM', 'Testing SF', 'TEST-SF-ST1', 2, true);
const stSf = (apiTours_({ token: token, days: 10 }).allTours || []).find(s =>
  s.dateKey === stDate && s.time === '13:37' && s.language === 'English' && s.sfExt &&
  (s.bookings || []).some(b => b.bookingId === 'TEST-SF-ST1'));
check('a Testing SF (GYG-SF) booking surfaces as its OWN SF card (sfExt)', !!stSf && stSf.tourName === 'SF', stSf && [stSf.sfExt, stSf.tourName]);
deleteSelfTestArtifacts_({ time24: '13:37', langs: ['English'] });
const stGone = !(apiTours_({ token: token, days: 10 }).allTours || []).some(s =>
  (s.bookings || []).some(b => b.bookingId === 'TEST-ENGLISH-ST1' || b.bookingId === 'TEST-SF-ST1'));
check('cleanup removes the Testing bookings (3h + SF) from the portal + feed', stGone, null);

console.log('--- Near-future Portal feed: portal reads the pre-built tab (fast path), falls back live ---');
const nfBuild = rebuildNearFuturePortalFeed_();
check('rebuildNearFuturePortalFeed_ builds a non-empty tab (sheet-only)', nfBuild && nfBuild.ok === true && nfBuild.n > 0, nfBuild);
check('the "near-future Portal feed" tab exists in the BookingSheet', (function () { const t = booking.getSheetByName('near-future Portal feed'); return !!t && t.getLastRow() > 1; })(), null);
const nfTours = apiTours_({ token: token, days: 10 });
const nfShift = (nfTours.allTours || []).find(s => s.dateKey === DATE && s.time === '10:00' && s.language === 'English' && (s.bookings || []).some(b => b.bookingId === 'GYGE2E001'));
check('apiTours_ surfaces the booking via the pre-built tab', !!nfShift, nfShift && nfShift.bookings.map(b => b.bookingId));
check('the FAST path was used (nfpf timing set, no cold asm.build)', nfTours.timings && typeof nfTours.timings.nfpf === 'number' && nfTours.timings['asm.build'] === undefined, nfTours.timings);
// A change bumps the global version. The snapshot is NOT discarded now: its STRUCTURE is
// reused and assignments are re-derived from the fresh feed (reapplySnapshotMutations_), so
// the change shows at once WITHOUT a cold assemble. The tour still returns correct.
bumpCacheVersion_();
const nfTours2 = apiTours_({ token: token, days: 10 });
const nfShift2 = (nfTours2.allTours || []).find(s => s.dateKey === DATE && s.time === '10:00' && s.language === 'English' && (s.bookings || []).some(b => b.bookingId === 'GYGE2E001'));
check('after a change the snapshot is self-corrected (not discarded); the tour still returns', !!nfShift2, nfShift2 && nfShift2.bookings.map(b => b.bookingId));
check('a change is reflected via reapply on the fast path, with NO cold rebuild', nfTours2.timings && typeof nfTours2.timings['nfpf.reapply'] === 'number' && nfTours2.timings['asm.build'] === undefined, nfTours2.timings);
// PLAN A Stage 2b: a NEW booking on a slot the snapshot LACKS is now BUILT IN on the fast
// path instead of forcing a full cold rebuild. Add a booking at a brand-new time the snapshot
// (built above) doesn't have, bump the version (asm miss, like a real mutation), then load —
// it must appear with NO cold asm.build (the OLD code returned false here -> cold build).
createTestBookingRow_('English', DATE, '6:45 PM', 'NewBooking 2b', 'GYG2BNEW1', 2, false);
bumpCacheVersion_();
const nf2b = apiTours_({ token: token, days: 10 });
const nf2bShift = (nf2b.allTours || []).find(s => s.dateKey === DATE && s.time === '18:45' && s.language === 'English' && (s.bookings || []).some(b => b.bookingId === 'GYG2BNEW1'));
check('Stage 2b: a NEW booking the snapshot lacks is BUILT IN (it appears)', !!nf2bShift, nf2bShift && nf2bShift.bookings.map(b => b.bookingId));
check('Stage 2b: it used the FAST path — no cold asm.build (old code would cold-rebuild here)', nf2b.timings && nf2b.timings['asm.build'] === undefined && typeof nf2b.timings['nfpf.reapply'] === 'number', nf2b.timings);
check('Stage 2b: the built-in shift matches a cold build (English 3h, Not assigned, carries its booking)', nf2bShift && nf2bShift.language === 'English' && !nf2bShift.sfExt && !nf2bShift.private && (nf2bShift.assigned || []).length === 0, nf2bShift && [nf2bShift.language, nf2bShift.sfExt, nf2bShift.private, nf2bShift.assigned]);
deleteSelfTestArtifacts_({ time24: '18:45', langs: ['English'] });
// KILL-SWITCH: with Script Property PLANA_BUILDIN=OFF the fast path must NOT build a new slot
// in — it bails to a full cold rebuild (asm.build present). The booking STILL appears (cannot
// miss it); only the code path differs. This is the instant, no-deploy rollback of Stage 2b.
PropertiesService.getScriptProperties().setProperty('PLANA_BUILDIN', 'OFF');
createTestBookingRow_('English', DATE, '7:15 PM', 'KillSwitch', 'GYGKILL1', 2, false);
bumpCacheVersion_();
const nfKill = apiTours_({ token: token, days: 10 });
const nfKillShift = (nfKill.allTours || []).find(s => s.dateKey === DATE && s.time === '19:15' && s.language === 'English' && (s.bookings || []).some(b => b.bookingId === 'GYGKILL1'));
check('kill-switch OFF: the new booking STILL appears (never missed)', !!nfKillShift, nfKillShift && nfKillShift.bookings.map(b => b.bookingId));
check('kill-switch OFF: it took the COLD path (asm.build present — build-in was bypassed)', nfKill.timings && typeof nfKill.timings['asm.build'] === 'number', nfKill.timings);
PropertiesService.getScriptProperties().setProperty('PLANA_BUILDIN', 'ON');
deleteSelfTestArtifacts_({ time24: '19:15', langs: ['English'] });

console.log('--- Static read path (Stage 2): action=guests fetches ONE shift\'s guests on demand ---');
createTestBookingRow_('English', DATE, '8:15 PM', 'Guest Lazy', 'GYGLAZY1', 4, false);
bumpCacheVersion_();
const lz = apiShiftGuests_({ token: token, dateKey: DATE, time: '20:15', language: 'English' });
const lzG = lz.guests && lz.guests.find(g => g.bookingId === 'GYGLAZY1');
check('guests: returns the shift\'s guest with name + count (for the opened card)', lz.ok && !!lzG && lzG.name === 'Guest Lazy' && Number(lzG.guests) === 4, lz.guests);
check('guests: a shift with no bookings returns an empty list, not an error', (function () { const e = apiShiftGuests_({ token: token, dateKey: DATE, time: '20:15', language: 'German' }); return e.ok && Array.isArray(e.guests) && e.guests.length === 0; })(), null);
check('guests: a bad token is rejected (no guest data leaks)', apiShiftGuests_({ token: 'NOPE', dateKey: DATE, time: '20:15', language: 'English' }).ok === false, null);
deleteSelfTestArtifacts_({ time24: '20:15', langs: ['English'] });

console.log('--- Unstaffed-tour alarm: a tour tomorrow with guests but NO guide emails management (subject only) ---');
const TOM = dayKey(1);
// Append tomorrow rows to the Portal Feed (16 cols incl. O=Guide, P=Type). 13:00 is not a
// standard tour time, so no Weekly_Schedule default fills it — the Italian one is truly unstaffed.
const feedNext = feed.getLastRow() + 1;
feed.getRange(feedNext, 2, 2, 1).setNumberFormat('@'); feed.getRange(feedNext, 10, 2, 1).setNumberFormat('@');
feed.getRange(feedNext, 1, 2, 16).setValues([
  [TOM, '1:00 PM', 'Italian', 'Guest A', '+34600000001', 3, 1, 'GetYourGuide', 60, 'E2EUNSTAFF1', '', '', '', '', '', 'booking'],   // 4 people, NO guide
  [TOM, '1:00 PM', 'German',  'Guest B', '+34600000002', 3, 0, 'GetYourGuide', 45, 'E2ESTAFF1',   '', '', '', '', 'Miguel', 'booking']  // has a guide
]);
const _realSend = MailApp.sendEmail; const _sent = [];
MailApp.sendEmail = (o) => { _sent.push(o); };
let alertN;
try { alertN = alertUnstaffedToursTomorrow(); } finally { /* keep override for the idempotency check below */ }
check('exactly ONE unstaffed tour was alerted (the Italian 13:00; the staffed German one was not)',
  alertN === 1 && _sent.length === 1, [alertN, _sent.map(m => m.subject)]);
check('subject = Language, Time, Date, Guests without a guide (no body)',
  _sent[0] && _sent[0].subject === 'Italian, 1:00 PM, ' + prettyDate_(TOM) + ', 4 guests without a guide' &&
  (_sent[0].body === '' || _sent[0].body == null), _sent[0] && _sent[0].subject);
// Idempotent: a second run (e.g. a manual re-run) does not re-send the same alarm.
const alertN2 = alertUnstaffedToursTomorrow();
check('a re-run does not double-send (fire-once per tour)', alertN2 === 0 && _sent.length === 1, [alertN2, _sent.length]);
MailApp.sendEmail = _realSend;

console.log('--- Pre-flight watchdog: detects a duplicate active booking id (data corruption) ---');
const pf1 = preflightCheck_();
const dupCheck = (r) => (r.checks || []).find(c => c.name === 'no duplicate active booking ids');
check('pre-flight runs and returns a checks list + criticalFails', pf1 && Array.isArray(pf1.checks) && Array.isArray(pf1.criticalFails), pf1 && Object.keys(pf1));
check('with clean data the duplicate-id check passes', dupCheck(pf1) && dupCheck(pf1).ok === true, dupCheck(pf1));
// Inject a duplicate of an existing feed booking id (GYGE2E001 lives at DATE 10:00 English).
const dupRow = feed.getLastRow() + 1;
feed.getRange(dupRow, 2, 1, 1).setNumberFormat('@'); feed.getRange(dupRow, 10, 1, 1).setNumberFormat('@');
feed.getRange(dupRow, 1, 1, 14).setValues([[DATE, '10:00 AM', 'English', 'Dana Ortiz (dupe)', '+34600111222', 2, 0, 'GetYourGuide', 30, 'GYGE2E001', '', '', '', '']]);
const pf2 = preflightCheck_();
check('the watchdog flags the duplicate booking id as a CRITICAL failure',
  dupCheck(pf2) && dupCheck(pf2).ok === false && dupCheck(pf2).critical === true && pf2.criticalFails.some(c => c.name === 'no duplicate active booking ids'),
  dupCheck(pf2));
feed.deleteRow(dupRow);   // clean up so later state is unaffected
check('removing the duplicate clears the flag', dupCheck(preflightCheck_()).ok === true, null);

console.log('--- Whole-response cache: an unchanged repeat poll is served from cache, any change rebuilds ---');
__mock.installRealCache();
bumpCacheVersion_(); bumpFeedCacheVersion_();                 // clean slate -> first call is a miss
const rc1 = apiTours_({ token: token, days: 10 });
check('first load builds (not a cache hit)', rc1.timings && rc1.timings.cache === undefined, rc1.timings);
const rc2 = apiTours_({ token: token, days: 10 });
check('an identical repeat poll is served from the whole-response cache', rc2.timings && rc2.timings.cache === 1, rc2.timings);
check('the cached response returns the SAME tours (correct data)', JSON.stringify(rc2.allTours) === JSON.stringify(rc1.allTours), null);
check('the cached response re-stamps a fresh now (freshness stays honest)', typeof rc2.now === 'string' && rc2.now.length > 0, rc2.now);
bumpFeedCacheVersion_();                                      // a check-in
check('a check-in (feed version bump) invalidates it -> rebuild', apiTours_({ token: token, days: 10 }).timings.cache === undefined, null);
bumpCacheVersion_();                                          // an assign
apiTours_({ token: token, days: 10 });                        // miss (rebuild)
check('an assign (global version bump) also invalidates it', apiTours_({ token: token, days: 10 }).timings.cache === 1, null);
__mock.removeRealCache();

console.log('--- Managers-only Calendar: columns from Weekly_Schedule, GuruWalk grid, no PII ---');
// Put Weekly_Schedule in a KNOWN state (earlier weekly-default tests left their own rows):
// 10:30 + 15:30 English group slots for today's weekday are the operative columns.
const calDay = dayNameFromKey_(DATE);
const wsSheet = control.getSheetByName('Weekly_Schedule');
const wsLast = wsSheet.getLastRow();
if (wsLast > 1) wsSheet.getRange(2, 1, wsLast - 1, Math.max(6, wsSheet.getLastColumn())).clearContent();
control.getSheetByName('Guides').getRange(3, 5, 1, 1).setValue(true);   // Carlos also speaks German (this block runs last)
wsSheet.getRange(2, 1, 3, 7).setValues([
  [calDay, '10:30', 'English', 1, '', '', ''],
  [calDay, '15:30', 'English', 1, '', '', ''],
  [calDay, '15:30', 'German', 1, '', '', 'Carlos']]);   // col 7 = guide: a German 15:30 lead -> full-tile guide count
// The calendar reads bookings straight from the BOOKING SHEET language tabs (no horizon cap).
// Seed a German tab with a 3:30 PM (5) and a 4:00 PM (3) booking TODAY to prove the off-
// schedule 4 PM folds into the 3:30 column and the counts add up (8). German (no other test
// uses it) keeps the 15:30 count deterministic. One far-future row proves the booking sheet
// is read beyond the old 45-day window.
let deTab = booking.getSheetByName('German Tours') || booking.insertSheet('German Tours');
deTab.getRange(1, 1, 1, 10).setValues([['Name', 'Phone', 'Number of Guests', 'Tour date', 'Time', 'Source', 'Income', 'Booking ID', 'Notes', 'Mgr note']]);
const farKey = dayKey(80);   // ~11 weeks ahead — beyond the old 45-day cap
deTab.getRange(2, 1, 3, 10).setValues([
  ['A', '+3460', 20, new Date(DATE + 'T12:00:00'), '3:30 PM', 'GetYourGuide', 50, 'CAL330', '', ''],
  ['B', '+3461', 3, new Date(DATE + 'T12:00:00'), '4:00 PM', 'GetYourGuide', 30, 'CAL400', '', ''],
  ['C', '+3462', 4, new Date(farKey + 'T12:00:00'), '10:30 AM', 'GetYourGuide', 40, 'CALFAR', '', '']]);
__RRX = {}; bumpCacheVersion_(); __mock.removeRealCache();

const cal = apiCalendar_({ token: token, from: 0, days: 41 });
check('apiCalendar_ returns ok for the manager', !!cal && cal.ok === true && cal.calendar === true, cal && cal.error);
const tilesAt = (min, dk) => ((cal.grid && cal.grid[min]) || {})[dk] || [];
check('columns come from Weekly_Schedule — EXACTLY 10:30 and 15:30', (cal.slots || []).length === 2 && cal.slots[0].minutes === 630 && cal.slots[1].minutes === 930, (cal.slots || []).map(s => s.label));
check('no legacy 10:00 (600) or 4 PM (960) column is created', !(cal.slots || []).some(s => s.minutes === 600 || s.minutes === 960), (cal.slots || []).map(s => s.minutes));
// The off-schedule 10:00 booking (English Tours) folds into the 10:30 column.
const calEn10 = tilesAt(630, DATE).find(t => t.lang === 'English');
check('the off-schedule 10:00 booking folds into the 10:30 column', !!calEn10 && typeof calEn10.people === 'number' && calEn10.people >= 2, tilesAt(630, DATE));
check('a tile carries the language FLAG and no guest PII', !!calEn10 && calEn10.flag === '🇬🇧' && !('name' in calEn10) && !('phone' in calEn10), calEn10);
// The fold: German 3:30 (20) + 4:00 (3) = 23 on the 15:30 column, one merged tile (also FULL).
const calDe1530 = tilesAt(930, DATE).find(t => t.lang === 'German');
check('4 PM guests fold into 3:30 PM: 20 + 3 = 23 on the 15:30 column', !!calDe1530 && calDe1530.people === 23 && calDe1530.flag === '🇩🇪', calDe1530);
// A FULL (red) tile reports the assigned-guide count: the weekly lead (Carlos) = 1.
check('a full tile reports the number of assigned guides (lead = 1)', !!calDe1530 && calDe1530.full === true && calDe1530.guides === 1, calDe1530);
// Add a 2nd guide to that full tour via the overlay -> the count becomes 2.
setSecondGuide_(shiftKey_(DATE, 930, 'German'), 'Albert');
__RRX = {}; __mock.removeRealCache();
const cal1b = apiCalendar_({ token: token, from: 0, days: 41 });
const deFull2 = (((cal1b.grid || {})[930] || {})[DATE] || []).find(t => t.lang === 'German');
check('adding a 2nd guide to a full tour shows 2 assigned guides', !!deFull2 && deFull2.guides === 2, deFull2);
// REGRESSION (user report: Italian 10:30, 21 guests, said "0 guides" though Chiara was on it).
// A lead ASSIGNED via the feed (col O) — not named by any weekly rule — must be counted. Italian
// 10:30 with 21 guests + Chiara in the feed's Guide column + NO Italian weekly rule: the weekly
// default is '' yet the badge must read 1 (Chiara), because the calendar reads the real assignment.
let itTab = booking.getSheetByName('Italian Tours') || booking.insertSheet('Italian Tours');
itTab.getRange(1, 1, 1, 10).setValues([['Name', 'Phone', 'Number of Guests', 'Tour date', 'Time', 'Source', 'Income', 'Booking ID', 'Notes', 'Mgr note']]);
itTab.getRange(2, 1, 1, 10).setValues([['D', '+3490', 21, new Date(DATE + 'T12:00:00'), '10:30 AM', 'GetYourGuide', 210, 'CALIT1030', '', '']]);
const itFeedRow = feed.getLastRow() + 1;   // append a feed row carrying col O (Guide) = Chiara
feed.getRange(itFeedRow, 1, 1, 16).setValues([[DATE, '10:30 AM', 'Italian', 'D', '+3490', 21, 0, 'GetYourGuide', 210, 'CALIT1030', '', '', '', '', 'Chiara', 'booking']]);
__RRX = {}; bumpCacheVersion_(); __mock.removeRealCache();
const cal1c = apiCalendar_({ token: token, from: 0, days: 41 });
const itFull = (((cal1c.grid || {})[630] || {})[DATE] || []).find(t => t.lang === 'Italian');
check('a lead assigned via the feed (Chiara, no weekly rule) is counted on a full tile', !!itFull && itFull.full === true && itFull.guides === 1, itFull);
// The 6-month floor: the future schedule keeps loading even where there are NO bookings yet.
const calMid = apiCalendar_({ token: token, from: 100, days: 41 });   // days 100..141, below the 182 floor
check('the future schedule keeps paging out to the ~6-month floor with no bookings there', calMid.hasMore === true, { end: 141 });
// Paging: the far-future booking is OUTSIDE this window but the server reports more ahead.
check('a booking 80 days out is seen -> hasMore + lastBookingKey beyond the window', cal.hasMore === true && cal.lastBookingKey >= farKey && cal.from === 0, { hasMore: cal.hasMore, last: cal.lastBookingKey });
check('the far-future booking is NOT in this first window grid', !tilesAt(630, farKey).length, tilesAt(630, farKey));
// The NEXT window (paged in on swipe) DOES contain the far-future booking.
__RRX = {}; __mock.removeRealCache();
const calNext = apiCalendar_({ token: token, from: 42, days: 41 });
const farTile = (((calNext.grid || {})[630] || {})[farKey] || []).find(t => t.lang === 'German');
check('paging further (from=42) loads the far-future booking from the booking sheet', !!farTile && farTile.people === 4, farTile);
const calGuide = apiCalendar_({ token: makeToken_('Carlos') });
check('a NON-manager guide is refused the calendar', !!calGuide && calGuide.ok === false && /manager/i.test(calGuide.error || ''), calGuide);

// Prove the columns FOLLOW the tab: add a distinctive 12:15 group slot (which the fallback
// would never invent) and a 12:15 column appears.
wsSheet.getRange(5, 1, 1, 6).setValues([[calDay, '12:15', 'English', 1, '', '']]);
__RRX = {}; bumpCacheVersion_(); __mock.removeRealCache();
const cal2 = apiCalendar_({ token: token, from: 0, days: 41 });
const mins2 = (cal2.slots || []).map(s => s.minutes);
check('adding a 12:15 group slot to Weekly_Schedule adds a 12:15 column', mins2.indexOf(735) !== -1 && mins2.indexOf(630) !== -1 && mins2.indexOf(930) !== -1, mins2);

// ===== C: co-guides PAINTED onto the Control-sheet grid (visibility), never read back =====
// An isolated Dutch grid tab, so this can't collide with the English grid built above.
console.log('--- Co-guides on the schedule grid: visible as "+ Name", never read as a primary ---');
__RRX = {};
const coSS = control_();
const coTab = coSS.getSheetByName('Schedule_Dutch') || coSS.insertSheet('Schedule_Dutch');
coTab.getRange(1, 1).setValue('Dutch schedule (2099-07-01 to 2099-07-01)');
coTab.getRange(2, 1, 1, 2).setValues([['Date', '10:00']]);
coTab.getRange(3, 1).setValue('Tue Jul 1');
coTab.getRange(3, 2).setValue('Carlos');
const coKey = shiftKey_('2099-07-01', timeToMinutes_('10:00'), 'Dutch') + '|' + variantKey_(false, false, 1);
setExtraGuide_(coKey, 2, 'Albert'); setExtraGuide_(coKey, 3, 'Diana');
__RRX = {};
paintCoGuideCell_('Dutch', '2099-07-01', '10:00', false);
const coCell = () => String(coSS.getSheetByName('Schedule_Dutch').getRange(3, 2).getValue() || '');
check('both co-guides are painted onto the grid cell as "+" lines', /\+\s*Albert/.test(coCell()) && /\+\s*Diana/.test(coCell()), coCell());
check('the primary guide survives the co-guide paint', /(^|\n)Carlos(\n|$)/.test(coCell()), coCell());
__RRX = {};
const coSched = readSchedule_({ includePast: true }) || [];
const coShift = coSched.find(s => s.dateKey === '2099-07-01' && s.time === '10:00' && s.language === 'Dutch');
check('readSchedule_ keeps ONLY the primary — the "+" co-guide lines are ignored',
  coShift && coShift.assigned.length === 1 && /carlos/i.test(coShift.assigned[0]), coShift && coShift.assigned);
// Removing one co-guide repaints the cell without its line; the other stays.
__RRX = {};
setExtraGuide_(coKey, 2, '');
__RRX = {};
paintCoGuideCell_('Dutch', '2099-07-01', '10:00', false);
check('clearing one co-guide removes just its "+" line (the other stays)',
  !/\+\s*Albert/.test(coCell()) && /\+\s*Diana/.test(coCell()), coCell());
// The full-grid paint (used at the end of makeSchedule) is idempotent.
__RRX = {};
paintCoGuidesOntoGrids_();
check('a full-grid repaint is idempotent (Diana stays, Albert gone)',
  /\+\s*Diana/.test(coCell()) && !/\+\s*Albert/.test(coCell()), coCell());

console.log('=================================');
console.log('RESULT: ' + pass + ' passed, ' + fail + ' failed');
process.exit(fail ? 1 : 0);
