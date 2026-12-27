/* ===== Gmail-side integration tests =====
   Drives the REAL confirmation / cancellation / modification passes against a
   stateful Gmail + Sheets mock, and asserts the outcomes that matter:
     - a booking actually lands on the list,
     - "Processed" is applied ONLY when the email was truly handled,
     - a cancelled booking's confirmation is grouped under Cancellations and
       archived,
     - an undeterminable language is registered but flagged UNREAD.
   Bundled with mock.js + gmail-mock.js + booking/*.gs. */
let pass = 0, fail = 0;
const check = (l, c, g) => { if (c) { pass++; console.log('PASS  ' + l); } else { fail++; console.log('FAIL  ' + l + '  (got: ' + JSON.stringify(g) + ')'); } };

const P = RNR.LABELS.PROCESSED;
const LANGS = ['English Tours', 'German Tours', 'Spanish Tours', 'Italian Tours', 'French Tours'];

function freshBookingSheet() {
  const ss = new __mock.MockSS('booking');
  LANGS.forEach(n => ss.insertSheet(n).getRange(1, 1, 1, 9).setValues([
    ['Name', 'Phone', 'Number of Guests', 'Tour date', 'Time', 'Source', 'Income', 'Booking ID', 'Notes']]));
  __mock.SS_BY_ID['1rGCfe138BeRXrcyvx6H-9y7IGg-BTCi_-N1-AEM0BCw'] = ss;
  SpreadsheetApp._active = ss;
  return ss;
}
function resetWorld() {
  __gmail.reset();
  __gmail.ensure(Object.values(RNR.LABELS));   // labels must exist for safeAddLabel_
  freshBookingSheet();
  resetRunCaches_();
  RNR_SKIP_PROCESSED_ = false;   // audit mode: re-read all threads
  RNR_RUN_STARTED_AT_ = Date.now();
}
const gygBody = (id, name, dateStr, adults, lang) => [
  '¡Hola! Buenas noticias.', 'Se ha reservado tu producto',
  'Barcelona Ultimate Tour', 'Tour en inglés',
  'Número de referencia ' + id,
  'Fecha ' + dateStr,
  'Número de participantes', adults + ' x Adults (Edad 14 - 99)',
  'Cliente principal', name + ' customer-x@reply.getyourguide.com Teléfono: +34600000000 Idioma: ' + lang,
  'Idioma del tour', lang + ' (Live tour guide)'
].join('\n');
const idsOnList = () => activeBookingIdSet_();

console.log('--- Confirmation: registered -> Processed; invalid -> NOT Processed ---');
resetWorld();
const okThread = __gmail.add([RNR.LABELS.GYG_CONFIRM],
  __gmail.msg('Booking - S1 - GYGCONF001', gygBody('GYGCONF001', 'Alice', 'August 4, 2030 10:00 AM', 2, 'Inglés')));
processConfirmationLabel_(RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG);
check('a valid confirmation lands on the booking list', idsOnList()['GYGCONF001'] === true, Object.keys(idsOnList()));
check('a valid confirmation thread IS marked Processed', okThread.hasLabel(P) === true, [...okThread.labelSet]);

resetWorld();
const badThread = __gmail.add([RNR.LABELS.GYG_CONFIRM],
  __gmail.msg('Booking - S2 - GYGBAD002', ['Se ha reservado tu producto', 'Número de referencia GYGBAD002',
    'Número de participantes', '2 x Adults (Edad 14 - 99)'].join('\n')));   // no name, no date -> invalid
processConfirmationLabel_(RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG);
check('an invalid confirmation is NOT put on the list', !idsOnList()['GYGBAD002'], Object.keys(idsOnList()));
check('an invalid confirmation is NOT marked Processed (no lying label)', badThread.hasLabel(P) === false, [...badThread.labelSet]);

console.log('--- 2nd GetYourGuide account (destinationstewards) reaches the Portal Feed as "GYG" ---');
// A tour date within the feed window, whenever the suite runs.
const _soon = new Date(Date.now() + 10 * 86400000);
const _dateStr = _soon.toLocaleString('en-US', { month: 'long', day: 'numeric', year: 'numeric' }) + ' 10:00 AM';
resetWorld();
const dsThread = __gmail.add([RNR.LABELS.GYG_CONFIRM],
  __gmail.msg('Reserva - S888888 - GYGDEST01', gygBody('GYGDEST01', 'Dieter', _dateStr, 2, 'Inglés'),
    new Date(), 'destinationstewards@gmail.com'));   // <- forwarded 2nd-account email keeps this To
processConfirmationLabel_(RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG);
check('2nd-account confirmation lands on the booking list', idsOnList()['GYGDEST01'] === true, Object.keys(idsOnList()));
check('2nd-account confirmation IS marked Processed', dsThread.hasLabel(P) === true, [...dsThread.labelSet]);
rebuildPortalFeed_();   // the guide portal reads exactly this tab
const _feed = SpreadsheetApp._active.getSheetByName(RNR.SHEETS.PORTAL_FEED);
const _rows = _feed.getLastRow() > 1 ? _feed.getRange(2, 1, _feed.getLastRow() - 1, 16).getValues() : [];
const _dsRow = _rows.find(r => String(r[9]).trim() === 'GYGDEST01');   // J = Booking ID
check('the booking reaches the Portal Feed (this is what the portal shows)', !!_dsRow, _rows.map(r => r[9]));
check('its Source is "GYG" on the feed (not GetYourGuide)', _dsRow && String(_dsRow[7]) === 'GYG', _dsRow && _dsRow[7]);
check('the English tour routed it to the English feed row', _dsRow && String(_dsRow[2]) === 'English', _dsRow && _dsRow[2]);

// Control: a normal GYG email (to the main inbox) stays "GetYourGuide".
resetWorld();
__gmail.add([RNR.LABELS.GYG_CONFIRM], __gmail.msg('Reserva - S779080 - GYGMAIN01', gygBody('GYGMAIN01', 'Hans', _dateStr, 2, 'Inglés')));
processConfirmationLabel_(RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG);
rebuildPortalFeed_();
const _m = SpreadsheetApp._active.getSheetByName(RNR.SHEETS.PORTAL_FEED);
const _mRow = _m.getRange(2, 1, 1, 16).getValues()[0];
check('the main account stays Source = "GetYourGuide"', String(_mRow[7]) === 'GetYourGuide', _mRow[7]);

console.log('--- 2nd GYG account: a cancellation removes ONLY its own booking (no cross-account harm) ---');
resetWorld();
__gmail.add([RNR.LABELS.GYG_CONFIRM], __gmail.msg('Reserva - S779080 - GYGMAINX',
  gygBody('GYGMAINX', 'Tom', _dateStr, 2, 'Inglés')));                                   // main account
__gmail.add([RNR.LABELS.GYG_CONFIRM], __gmail.msg('Reserva - S888888 - GYGDESTX',
  gygBody('GYGDESTX', 'Tom', _dateStr, 2, 'Inglés'), new Date(), 'destinationstewards@gmail.com'));  // 2nd account
processConfirmationLabel_(RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG);
check('both accounts land (unique ids, distinct sources)', !!idsOnList()['GYGMAINX'] && !!idsOnList()['GYGDESTX'], Object.keys(idsOnList()));
// Cancel the 2nd account's booking — the cancellation email is also to destinationstewards.
__gmail.add([RNR.LABELS.GYG_CANCEL], __gmail.msg('Se ha cancelado una reserva - S888888 - GYGDESTX',
  ['Se ha cancelado una reserva', 'Número de referencia: GYGDESTX'].join('\n'), new Date(), 'destinationstewards@gmail.com'));
resetRunCaches_();   // the cancellation arrives on a LATER run — fresh thread/cancellation caches
RNR_RUN_STARTED_AT_ = Date.now();
processCancellations_();
removeActiveBookingsThatHaveCancellationEmails_();
check('the 2nd-account cancellation removes the 2nd-account booking', !idsOnList()['GYGDESTX'], Object.keys(idsOnList()));
check('the main-account booking is left untouched', idsOnList()['GYGMAINX'] === true, Object.keys(idsOnList()));

console.log('--- Confirmation: undeterminable language is registered but flagged UNREAD ---');
resetWorld();
const langThread = __gmail.add([RNR.LABELS.GYG_CONFIRM],
  __gmail.msg('Booking - S3 - GYGLANG003', gygBody('GYGLANG003', 'Bob', 'August 5, 2030 11:00 AM', 2, 'Portuguese')));
processConfirmationLabel_(RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG);
// NEVER DEFAULT A LANGUAGE: an unreadable language is refused, never coerced to English.
check('unknown-language booking is NOT registered (never defaulted to English)', !idsOnList()['GYGLANG003'], Object.keys(idsOnList()));
check('unknown-language thread is NOT Processed (we never hide a booking we did not place)', langThread.hasLabel(P) === false, null);
check('unknown-language thread is marked UNREAD for management attention', langThread.isUnread() === true, null);
check('unknown-language thread got ONE error reply', langThread.repliesSent === 1, langThread.repliesSent);
// Idempotent: a second run must NOT reply again, and still must not register/finalise it.
processConfirmationLabel_(RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG);
check('second run does NOT send a duplicate reply', langThread.repliesSent === 1, langThread.repliesSent);
check('second run still leaves it UNREAD and UNprocessed', langThread.isUnread() === true && langThread.hasLabel(P) === false && !idsOnList()['GYGLANG003'], null);

console.log('--- NEVER DEFAULT A LANGUAGE (modifications): an unreadable new language is refused ---');
resetWorld();
const gwConfL = (code, name, lang) => [
  'Hi Roots & roads,', 'You have a new booking on a Tour',
  'Congratulations, you have a confirmed booking on your guruwalk: Barcelona Highlights Free Tour',
  'Walker: ' + name, 'Booking code: ' + code, 'Attendees: 2 adults',
  'Language: ' + lang, 'Date: Tuesday, 8 Sep 2030', 'Time: 16:00'].join('\n');
const gwModL = (newCode, oldCode, name, newLang) => [
  'Hi, Roots & Roads', 'YOU HAVE A BOOKING MODIFICATION ON A TOUR', 'Walker: ' + name,
  'Details of the new booking', 'Booking code: ' + newCode, 'Attendees: 2 adults',
  'Language: ' + newLang, 'Date: Wednesday, 9 Sep 2030', 'Time: 10:30',
  'Details of the previous booking', 'Booking code: ' + oldCode, 'Attendees: 2 adults',
  'Language: German', 'Date: Tuesday, 8 Sep 2030', 'Time: 16:00'].join('\n');
__gmail.add([RNR.LABELS.GURUWALK_CONFIRM], __gmail.msg('Confirmed booking BARML111 on your tour', gwConfL('BARML111','Lena','German')));
processConfirmationLabel_(RNR.LABELS.GURUWALK_CONFIRM, RNR.SOURCE.GURUWALK);
check('modification test: the original booking is on the list', idsOnList()['BARML111'] === true, Object.keys(idsOnList()));
const modThread = __gmail.add([RNR.LABELS.GURUWALK_MODIFY],
  __gmail.msg('you have a modification on booking BARML111 on a tour', gwModL('BARML222','BARML111','Lena','Portuguese')));
processModificationLabel_(RNR.LABELS.GURUWALK_MODIFY, RNR.SOURCE.GURUWALK);
check('unreadable-language modification is REFUSED: the new code is NOT added', !idsOnList()['BARML222'], Object.keys(idsOnList()));
check('unreadable-language modification is REFUSED: the original booking is left UNCHANGED', idsOnList()['BARML111'] === true, Object.keys(idsOnList()));
check('refused modification thread is NOT Processed', modThread.hasLabel(P) === false, null);
check('refused modification thread is marked UNREAD', modThread.isUnread() === true, null);
check('refused modification thread got ONE error reply', modThread.repliesSent === 1, modThread.repliesSent);
processModificationLabel_(RNR.LABELS.GURUWALK_MODIFY, RNR.SOURCE.GURUWALK);
check('second run does NOT send a duplicate reply', modThread.repliesSent === 1, modThread.repliesSent);
// A modification with a READABLE new language still applies normally (regression).
resetWorld();
__gmail.add([RNR.LABELS.GURUWALK_CONFIRM], __gmail.msg('Confirmed booking BARML333 on your tour', gwConfL('BARML333','Max','German')));
processConfirmationLabel_(RNR.LABELS.GURUWALK_CONFIRM, RNR.SOURCE.GURUWALK);
__gmail.add([RNR.LABELS.GURUWALK_MODIFY],
  __gmail.msg('you have a modification on booking BARML333 on a tour', gwModL('BARML444','BARML333','Max','French')));
processModificationLabel_(RNR.LABELS.GURUWALK_MODIFY, RNR.SOURCE.GURUWALK);
check('readable-language modification still applies: new code added', idsOnList()['BARML444'] === true, Object.keys(idsOnList()));
check('readable-language modification still applies: old code moved away', !idsOnList()['BARML333'], Object.keys(idsOnList()));

console.log('--- Cancellation: booking removed, and confirmation grouped under Cancellations + archived ---');
resetWorld();
const conf = __gmail.add([RNR.LABELS.GYG_CONFIRM],
  __gmail.msg('Booking - S4 - GYGCANC004', gygBody('GYGCANC004', 'Carol', 'August 6, 2030 10:00 AM', 2, 'Inglés')));
processConfirmationLabel_(RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG);
check('the booking is on the list before cancellation', idsOnList()['GYGCANC004'] === true, null);
const canc = __gmail.add([RNR.LABELS.GYG_CANCEL],
  __gmail.msg('Se ha cancelado una reserva - S4 - GYGCANC004',
    ['GYGCANC004 ha sido cancelada', 'Número de referencia: GYGCANC004', 'Nombre: Carol', 'Fecha: 6 de agosto de 2030, 10:00'].join('\n')));
resetRunCaches_();
processCancellationLabel_(RNR.LABELS.GYG_CANCEL, RNR.SOURCE.GYG);
check('cancelled booking is removed from the list', !idsOnList()['GYGCANC004'], Object.keys(idsOnList()));
check('the cancellation thread itself is Processed + archived', canc.hasLabel(P) && canc.isInInbox() === false, [...canc.labelSet]);
check('the CONFIRMATION is relabeled to Cancellations (grouped)', conf.hasLabel(RNR.LABELS.GYG_CANCEL) && !conf.hasLabel(RNR.LABELS.GYG_CONFIRM), [...conf.labelSet]);
check('the CONFIRMATION leaves the inbox too', conf.isInInbox() === false, conf.isInInbox());

console.log('--- A cancellation with NO readable id is still FINALISED (stops the retry flood) ---');
resetWorld();
const vagueCancel = __gmail.add([RNR.LABELS.GYG_CANCEL],
  __gmail.msg('Se ha cancelado una reserva', 'Una reserva ha sido cancelada. Gracias.'));
processCancellationLabel_(RNR.LABELS.GYG_CANCEL, RNR.SOURCE.GYG);
check('an id-less cancellation is finalised (Processed) so it never retries forever', vagueCancel.hasLabel(P) === true, [...vagueCancel.labelSet]);

console.log('--- A cancellation the parser MISSES is saved by the label + subject id (the flood fix) ---');
resetWorld();
__gmail.add([RNR.LABELS.GYG_CONFIRM], __gmail.msg('Booking - S1 - GYGREMOVE99', gygBody('GYGREMOVE99', 'Rob', 'August 9, 2030 10:00 AM', 2, 'Inglés')));
processConfirmationLabel_(RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG);
check('the booking to be cancelled is on the list', !!idsOnList()['GYGREMOVE99'], null);
resetRunCaches_();
// Gmail filed this under Cancellations, but it reads like a confirmation and has
// no parseable cancellation body — the per-source parser yields nothing.
const missed = __gmail.add([RNR.LABELS.GYG_CANCEL], __gmail.msg('Booking - S1 - GYGREMOVE99', ''));
processCancellationLabel_(RNR.LABELS.GYG_CANCEL, RNR.SOURCE.GYG);
check('the missed cancellation STILL removes the booking (via the subject id)', !idsOnList()['GYGREMOVE99'], Object.keys(idsOnList()));
check('the missed cancellation thread is finalised (Processed) — no flood', missed.hasLabel(P) === true, [...missed.labelSet]);

console.log('--- END-TO-END list: 3 bookings + a cancellation, judged by PRODUCTION\'s own invariant oracle ---');
resetWorld();
__gmail.add([RNR.LABELS.GYG_CONFIRM], __gmail.msg('Booking - S10 - GYGAAA010', gygBody('GYGAAA010', 'Ann', 'August 4, 2030 10:00 AM', 2, 'Inglés')));
__gmail.add([RNR.LABELS.GYG_CONFIRM], __gmail.msg('Booking - S11 - GYGBBB011', gygBody('GYGBBB011', 'Bob', 'August 5, 2030 11:00 AM', 3, 'Italiano')));
__gmail.add([RNR.LABELS.GYG_CONFIRM], __gmail.msg('Booking - S12 - GYGCCC012', gygBody('GYGCCC012', 'Cy', 'August 6, 2030 5:00 PM', 1, 'Inglés')));
processConfirmationLabel_(RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG);
check('all three bookings are on the list', ['GYGAAA010', 'GYGBBB011', 'GYGCCC012'].every(id => idsOnList()[id]), Object.keys(idsOnList()));
check('the Italian booking routed to Italian Tours', SpreadsheetApp._active.getSheetByName('Italian Tours').getRange(2, 8).getDisplayValue() === 'GYGBBB011', null);
check("PRODUCTION invariants hold (checkInvariants_ = 0)", checkInvariants_() === 0, checkInvariants_());

// Cancel the middle booking.
__gmail.add([RNR.LABELS.GYG_CANCEL], __gmail.msg('Se ha cancelado una reserva - S11 - GYGBBB011',
  ['GYGBBB011 ha sido cancelada', 'Número de referencia: GYGBBB011', 'Nombre: Bob'].join('\n')));
resetRunCaches_();
processCancellationLabel_(RNR.LABELS.GYG_CANCEL, RNR.SOURCE.GYG);
check('cancelled booking is removed', !idsOnList()['GYGBBB011'], Object.keys(idsOnList()));
check('the other two remain', idsOnList()['GYGAAA010'] && idsOnList()['GYGCCC012'], null);
check('invariants STILL hold after the cancellation (nothing cancelled-still-active)', checkInvariants_() === 0, checkInvariants_());

console.log('--- Reconcile must NEVER resurrect a booking a modification superseded (ANY move) ---');
// General case (walker "Nadia", not Sara): Guruwalk issues a NEW code on a move
// and the OLD confirmation stays in Gmail. The audit/reconcile must not re-add the
// old code and undo the move — this must hold for every future reservation.
resetWorld();
const gwConf = (code, name) => [
  'Hi Roots & roads,', 'You have a new booking on a Tour',
  'Confirmed booking on your guruwalk: Barcelona Highlights Free Tour',
  'Walker: ' + name, 'Booking code: ' + code, 'Attendees: 2 adults',
  'Language: English', 'Date: Tuesday, 8 Sep 2030', 'Time: 16:00'].join('\n');
const gwMod = (newCode, oldCode, name) => [
  'Hi, Roots & Roads', 'YOU HAVE A BOOKING MODIFICATION ON A TOUR', 'Walker: ' + name,
  'Details of the new booking', 'Booking code: ' + newCode, 'Attendees: 2 adults',
  'Language: English', 'Date: Wednesday, 9 Sep 2030', 'Time: 10:30',
  'Details of the previous booking', 'Booking code: ' + oldCode, 'Attendees: 2 adults',
  'Language: English', 'Date: Tuesday, 8 Sep 2030', 'Time: 16:00'].join('\n');
__gmail.add([RNR.LABELS.GURUWALK_CONFIRM], __gmail.msg('Confirmed booking BAROLD111 on your tour', gwConf('BAROLD111','Nadia')));
__gmail.add([RNR.LABELS.GURUWALK_MODIFY], __gmail.msg('you have a modification on booking BAROLD111 on a tour', gwMod('BARNEW222','BAROLD111','Nadia')));
processModificationLabel_(RNR.LABELS.GURUWALK_MODIFY, RNR.SOURCE.GURUWALK);   // move OLD -> NEW
RNR_SUPERSEDED_IDS_ = null;
reconcileConfirmationsToBookingList_();                                        // the audit re-scan
check('the NEW code is on the list (the move applied)', idsOnList()['BARNEW222'] === true, Object.keys(idsOnList()));
check('the SUPERSEDED old code is NOT resurrected', idsOnList()['BAROLD111'] !== true, Object.keys(idsOnList()));
// And the confirmation SWEEP (audit re-read) must not re-add it either.
processConfirmationLabel_(RNR.LABELS.GURUWALK_CONFIRM, RNR.SOURCE.GURUWALK);
check('the confirmation audit-sweep also refuses to resurrect the old code', idsOnList()['BAROLD111'] !== true, Object.keys(idsOnList()));

console.log('--- removeSupersededActiveBookings_ drops an ALREADY-resurrected old row ---');
resetWorld();
SpreadsheetApp._active.getSheetByName('Italian Tours').getRange(2, 1, 2, 9).setValues([
  ['Nadia', "'+1", 2, 'Tue, Sep 8', '4:00 PM', 'Guruwalk', 12, 'BAROLD111', ''],   // stale (resurrected)
  ['Nadia', "'+1", 2, 'Wed, Sep 9', '10:30 AM', 'Guruwalk', 12, 'BARNEW222', '']]);
__gmail.add([RNR.LABELS.GURUWALK_MODIFY], __gmail.msg('you have a modification on booking BAROLD111 on a tour', gwMod('BARNEW222', 'BAROLD111', 'Nadia')));
RNR_SUPERSEDED_IDS_ = null;
removeSupersededActiveBookings_();
check('the stale superseded row is removed', idsOnList()['BAROLD111'] !== true, Object.keys(idsOnList()));
check('the current (new) booking is untouched', idsOnList()['BARNEW222'] === true, Object.keys(idsOnList()));

console.log('--- processStrayModifications_ applies a modification stuck under DONE (Anna Erb) ---');
resetWorld();
// The move threaded into the original (now past/Done) booking, so it only got the
// Done label. The future NEW booking was never added by the normal modify pass.
__gmail.add([RNR.LABELS.GURUWALK_DONE], __gmail.msg('you have a modification on booking BARPAST1 on a tour', gwMod('BARFUT2', 'BARPAST1', 'Erb')));
processStrayModifications_();
check('a Done-stuck modification IS applied — the new future booking lands', idsOnList()['BARFUT2'] === true, Object.keys(idsOnList()));

console.log('--- REGRESSION (Olga Akhapkina): reconcile reads the WHOLE inbox, not a 60-cap ---');
// The safety net used to read only the newest MAX_THREADS_AUDIT (60) confirmation
// threads per label. A booking made months ahead (e.g. a group of 30) has an OLD
// email but a FUTURE tour, so once >60 newer confirmations arrived it fell outside
// the window — and if its row was ever removed it could NEVER be recovered. Seed
// 61 in-inbox confirmations, none on the list; the fix must recover ALL 61.
resetWorld();
for (let i = 0; i < 61; i++) {
  const id = 'GYGBULK' + String(i).padStart(3, '0');
  __gmail.add([RNR.LABELS.GYG_CONFIRM],
    __gmail.msg('Booking - S1 - ' + id, gygBody(id, 'Guest' + i, 'December 20, 2030 10:00 AM', 2, 'Inglés')));
}
reconcileConfirmationsToBookingList_();
const bulk = Object.keys(idsOnList()).filter(k => k.indexOf('GYGBULK') === 0).length;
check('reconcile recovers ALL 61 inbox confirmations (not capped at 60)', bulk === 61, bulk);
check('...including the 61st, which a newest-60 cap silently dropped', idsOnList()['GYGBULK060'] === true, null);

console.log('--- Reconcile pre-filter: skip present single-message confirmations, never miss others ---');
check('confirmationIdFromSubject_ reads a GYG id', confirmationIdFromSubject_('Booking - S779080 - GYGFWV4Q65W4') === 'GYGFWV4Q65W4', null);
check('confirmationIdFromSubject_ reads a Viator BR id', confirmationIdFromSubject_('New Booking for Tue (#BR-1445194423)') === 'BR-1445194423', null);
check('confirmationIdFromSubject_ maps a Guruwalk number to BAR+number', confirmationIdFromSubject_('Confirmed booking 12779994 on your tour') === 'BAR12779994', null);
check('confirmationIdFromSubject_ maps a Guruwalk CANCEL subject too', confirmationIdFromSubject_('Roots & roads has canceled booking 12345678') === 'BAR12345678', null);
resetWorld();
const cov = __gmail.add([RNR.LABELS.GYG_CONFIRM],
  __gmail.msg('Booking - S1 - GYGCOV001', gygBody('GYGCOV001', 'X', 'December 1, 2030 10:00 AM', 2, 'Inglés')));
check('present single-message confirmation is pre-filtered (body read skipped)', reconcileThreadAlreadyCovered_(cov, { 'GYGCOV001': true }) === true, null);
check('an ABSENT id is NOT skipped (it will be parsed + recovered)', reconcileThreadAlreadyCovered_(cov, {}) === false, null);
const multi = __gmail.add([RNR.LABELS.GYG_CONFIRM], [
  __gmail.msg('Booking - S1 - GYGCOV002', gygBody('GYGCOV002', 'Y', 'December 1, 2030 10:00 AM', 2, 'Inglés')),
  __gmail.msg('Booking detail change: - S1 - GYGCOV002', 'Fecha December 2, 2030 10:00 AM')]);
check('a MULTI-message thread is ALWAYS parsed (never pre-filtered)', reconcileThreadAlreadyCovered_(multi, { 'GYGCOV002': true }) === false, null);

console.log('--- Reconcile recovers a booking ARCHIVED OUT of the inbox (not-in-inbox check) ---');
// A still-upcoming booking whose confirmation was archived out of the inbox -> the
// whole-label scan (not in:inbox) recovers it.
resetWorld();
const arch = __gmail.add([RNR.LABELS.GYG_CONFIRM],
  __gmail.msg('Booking - S1 - GYGARCH0001', gygBody('GYGARCH0001', 'Sol', 'December 20, 2030 10:00 AM', 2, 'Inglés')));
arch.moveToArchive();                                            // out of the inbox, still Confirmations-labelled
check('the archived confirmation is NOT in the inbox', arch.isInInbox() === false, null);
reconcileConfirmationsToBookingList_();                          // shallow (Confirmations label, whole)
check('reconcile recovers an upcoming booking archived out of the inbox', idsOnList()['GYGARCH0001'] === true, Object.keys(idsOnList()));

console.log('--- Deep sweep recovers a booking wrongly moved to DONE while still upcoming ---');
resetWorld();
// Confirmation lives ONLY under the Done label (an earlier step wrongly archived it
// as completed), but the tour is in the future.
__gmail.add([RNR.LABELS.GYG_DONE],
  __gmail.msg('Booking - S1 - GYGDONE0001', gygBody('GYGDONE0001', 'Teo', 'December 20, 2030 10:00 AM', 2, 'Inglés')));
reconcileConfirmationsToBookingList_(false);                    // shallow: does NOT look in Done
check('a shallow reconcile does NOT scan Done', !idsOnList()['GYGDONE0001'], Object.keys(idsOnList()));
reconcileConfirmationsToBookingList_(true);                     // deep: scans Done too
check('the DEEP reconcile recovers an upcoming booking hiding in Done', idsOnList()['GYGDONE0001'] === true, Object.keys(idsOnList()));

console.log('--- Deep sweep still refuses to resurrect a COMPLETED (past) Done booking ---');
resetWorld();
__gmail.add([RNR.LABELS.GYG_DONE],
  __gmail.msg('Booking - S1 - GYGDONE0002', gygBody('GYGDONE0002', 'Ugo', 'January 5, 2020 10:00 AM', 2, 'Inglés')));
reconcileConfirmationsToBookingList_(true);
check('a past Done booking is NOT resurrected by the deep sweep', !idsOnList()['GYGDONE0002'], Object.keys(idsOnList()));

console.log('--- Reconcile recovers a lost WEBSITE booking (the Matt Brown blind spot) ---');
// A website reservation is authored by the webhook, then only its "NEW WEBSITE
// RESERVATION" alert sits in Gmail. If the row is lost, reconcile must recover it
// like any OTA booking — it could not before, because Website was absent from the
// safety-net's source list.
const webAlert = (id, name, dateText, dateKey) =>
  __gmail.msg('NEW WEBSITE RESERVATION - Roots & Roads',
    'A new website reservation has been received.\n\n' +
    'Language: English\nName: ' + name + '\nEmail: x@y.com\nPhone: +447980312442\n' +
    'Guests: 2\nTour date: ' + dateText + '\nTime: 11:00 AM' +
    '\nSource: Website\nBooking ID: ' + id + '\nDateKey: ' + dateKey + '\nTime24: 11:00\n');
resetWorld();
__gmail.add([RNR.LABELS.WEB_CONFIRM], webAlert('WEB-MATT-0001', 'Matt Brown', 'Fri, 20 Dec 2030', '2030-12-20'));
check('a website booking starts MISSING from the list', !idsOnList()['WEB-MATT-0001'], Object.keys(idsOnList()));
reconcileConfirmationsToBookingList_();                          // shallow: Confirmations labels, incl. Website now
check('reconcile RECOVERS the missing upcoming website booking', idsOnList()['WEB-MATT-0001'] === true, Object.keys(idsOnList()));

console.log('--- Website reconcile still refuses a PAST website booking ---');
resetWorld();
__gmail.add([RNR.LABELS.WEB_CONFIRM], webAlert('WEB-OLD-0002', 'Old Guest', 'Sun, 5 Jan 2020', '2020-01-05'));
reconcileConfirmationsToBookingList_(true);
check('a past website booking is NOT resurrected', !idsOnList()['WEB-OLD-0002'], Object.keys(idsOnList()));

console.log('=================================');
console.log('RESULT: ' + pass + ' passed, ' + fail + ' failed');
process.exit(fail ? 1 : 0);
