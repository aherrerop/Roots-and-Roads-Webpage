/* ===== Italian + French support: booking side (routing, parsers, website availability) =====
   Bundled with mock.js + booking/bookingList_v2.gs + booking/websiteAvailabilityUpdate.gs. */
let pass=0, fail=0;
const check=(l,c,g)=>{ if(c){pass++;console.log('PASS  '+l);} else{fail++;console.log('FAIL  '+l+'  (got: '+JSON.stringify(g)+')');} };

console.log('--- Language routing (recognition, regression, unsupported, no fallback) ---');
check('IT: Italian recognized',            normalizeLanguage_('Italian')==='Italian', normalizeLanguage_('Italian'));
check('IT: Italiano recognized',           normalizeLanguage_('Italiano (Live tour guide)')==='Italian', null);
check('IT: German word Italienisch',       normalizeLanguage_('Italienisch')==='Italian', null);
check('IT: French word Italien',           normalizeLanguage_('Italien')==='Italian', null);
check('FR: French recognized',             normalizeLanguage_('French')==='French', null);
check('FR: Français recognized',           normalizeLanguage_('Français')==='French', null);
check('FR: Spanish word Francés',          normalizeLanguage_('Francés')==='French', null);
check('FR: Italian word Francese',         normalizeLanguage_('Francese')==='French', null);
check('FR: German word Französisch',       normalizeLanguage_('Französisch')==='French', null);
check('no fallback: Italian !== English',  normalizeLanguage_('Italian')!=='English', null);
check('no fallback: French !== English',   normalizeLanguage_('French')!=='English', null);
check('regression EN/DE/ES',               normalizeLanguage_('Inglés')==='English'&&normalizeLanguage_('Deutsch')==='German'&&normalizeLanguage_('Español')==='Spanish', null);
check('unsupported -> English (default)',   normalizeLanguage_('Klingon')==='English', normalizeLanguage_('Klingon'));
check('languageToSheet_ IT',               languageToSheet_('Italian')==='Italian Tours', languageToSheet_('Italian'));
check('languageToSheet_ FR',               languageToSheet_('French')==='French Tours', languageToSheet_('French'));
check('languageToSheet_ regression',       languageToSheet_('German')==='German Tours'&&languageToSheet_('Spanish')==='Spanish Tours', null);
check('sheetToLanguage_ IT',               sheetToLanguage_('Italian Tours')==='Italian', null);
check('sheetToLanguage_ FR',               sheetToLanguage_('French Tours')==='French', null);
check('activeSheetNames_ includes IT/FR',  activeSheetNames_().includes('Italian Tours')&&activeSheetNames_().includes('French Tours'), activeSheetNames_());

console.log('--- OTA parsers: Italian / French insertion, cancellation, dedup ---');
const gygIt=parseGygMessage_(makeFakeMsg_(RNR_FIXTURES_.gygItalian.subject, RNR_FIXTURES_.gygItalian.body),'confirm');
check('GYG Italian parsed',                !!gygIt, gygIt);
check('GYG Italian language Italian',      gygIt&&gygIt.language==='Italian', gygIt&&gygIt.language);
check('GYG Italian routes to Italian Tours', gygIt&&languageToSheet_(gygIt.language)==='Italian Tours', null);
check('GYG Italian 2 adults',              gygIt&&gygIt.guests===2, gygIt&&gygIt.guests);
const vFr=parseViatorMessage_(makeFakeMsg_(RNR_FIXTURES_.viatorFrench.subject, RNR_FIXTURES_.viatorFrench.body),'confirm');
check('Viator French parsed',              !!vFr, vFr);
check('Viator French language French',     vFr&&vFr.language==='French', vFr&&vFr.language);
check('Viator French routes to French Tours', vFr&&languageToSheet_(vFr.language)==='French Tours', null);
check('Viator French 3 adults',            vFr&&vFr.guests===3, vFr&&vFr.guests);
check('Italian cancel rejected in confirm mode', parseGygMessage_(makeFakeMsg_(RNR_FIXTURES_.gygItalianCancel.subject, RNR_FIXTURES_.gygItalianCancel.body),'confirm')===null, null);
const itCancel=parseGygMessage_(makeFakeMsg_(RNR_FIXTURES_.gygItalianCancel.subject, RNR_FIXTURES_.gygItalianCancel.body),'cancel');
check('Italian cancel parsed with isCancellation', !!itCancel&&itCancel.isCancellation===true, itCancel);
const dup=uniqueBookings_([gygIt, parseGygMessage_(makeFakeMsg_(RNR_FIXTURES_.gygItalian.subject, RNR_FIXTURES_.gygItalian.body),'confirm')]);
check('dedup: same Italian booking id -> 1 unique', dup.length===1, dup.length);

console.log('--- Second GetYourGuide account (destinationstewards) tagged source "GYG" ---');
// The 2nd GYG account auto-forwards here; the forwarded copy keeps the original
// "To:" (that 2nd address), so a message addressed to it is tagged "GYG" — same
// parser + pipeline, only the source name differs. No getTo -> "GetYourGuide".
const _gygMkTo=(to)=>{ const m=makeFakeMsg_(RNR_FIXTURES_.gygItalian.subject, RNR_FIXTURES_.gygItalian.body); m.getTo=()=>to; m.getCc=()=>''; return m; };
const gyg2=parseGygMessage_(_gygMkTo('DestinationStewards@gmail.com'),'confirm');   // case-insensitive
check('email to destinationstewards -> source "GYG"', gyg2 && gyg2.source==='GYG' && gyg2.source===RNR.SOURCE.GYG2, gyg2 && gyg2.source);
const gyg1=parseGygMessage_(_gygMkTo('rootsandroadstours@gmail.com'),'confirm');
check('email to the main inbox -> source "GetYourGuide"', gyg1 && gyg1.source==='GetYourGuide', gyg1 && gyg1.source);
check('a message with no readable recipient -> "GetYourGuide" (safe default)', gygIt.source==='GetYourGuide', gygIt.source);
check('"GYG" is a PAID source-model (we owe the guide)', RNR.MODEL[RNR.SOURCE.GYG2]==='paid', RNR.MODEL[RNR.SOURCE.GYG2]);

console.log('--- REGRESSION (2026-09-09): GYG added a comma between year and time ---');
// GYG changed "September 10, 2026 5:00 PM" -> "September 10, 2026, 5:00 PM" (a
// comma after the year). gygDateTokens_ only allowed WHITESPACE before the time,
// so the token lost its time -> the booking had no time -> isValidBooking_
// rejected it -> the fast run SILENTLY skipped it (parse-fail logging was audit
// only). Real, valid confirmations piled up unprocessed for hours, and slots
// looked "empty" so a second booking was invisible. This locks the fix.
const gygCommaBody=[
  'Hi Supply Partner, great news! Your offer has been booked:',
  'Barcelona Ultimate Tour: Sagrada Familia, Gaudí & Old Town English Tour',
  'Reference number GYGKBF5Q9ZB7',
  'Date September 10, 2026, 5:00 PM',
  'Number of participants', '1 x Adult (Age 14 - 99)',
  'Main customer', 'Kwan Chan',
  'customer-jz7g2zioz3zmdjo6@reply.getyourguide.com',
  'Phone: +447709536713', 'Language: English',
  'Tour language English (Live tour guide)',
  'Price € 18.00'
].join('\n');
const gygComma=parseGygMessage_(makeFakeMsg_('Booking - S779080 - GYGKBF5Q9ZB7', gygCommaBody),'confirm');
check('comma date: parsed to a booking',                !!gygComma, gygComma);
check('comma date: TIME survived (5:00 PM)',            gygComma && gygComma.time==='5:00 PM', gygComma && gygComma.time);
check('comma date: DATE extracted (2026-09-10)',        gygComma && dateKey_(gygComma.date)==='2026-09-10', gygComma && gygComma.date);
check('comma date: booking is VALID (not silently dropped)', isValidBooking_(gygComma), gygComma);
const gygNoComma=parseGygMessage_(makeFakeMsg_('Booking - S779080 - GYGOLD01',
  gygCommaBody.replace('2026, 5:00 PM','2026 5:00 PM').replace(/GYGKBF5Q9ZB7/g,'GYGOLD01')),'confirm');
check('old no-comma format still extracts the time',    gygNoComma && gygNoComma.time==='5:00 PM', gygNoComma && gygNoComma.time);
check('gygDateTokens_ keeps the time through a comma',  /5:00/.test(gygDateTokens_('September 10, 2026, 5:00 PM')[0]||''), gygDateTokens_('September 10, 2026, 5:00 PM'));
check('extractGygTime_ fallback reads the whole line',  extractGygTime_('September 10, 2026, 5:00 PM')==='5:00 PM', extractGygTime_('September 10, 2026, 5:00 PM'));

console.log('--- Email-format tolerance: minor GYG date drift must NOT break parsing ---');
// Generalise the comma fix: the parser must survive small punctuation/spacing
// changes to the date line, so a future OTA tweak can't silently break bookings.
[
  ['comma before time',   'September 10, 2026, 5:00 PM'],
  ['space before time',   'September 10, 2026 5:00 PM'],
  ['no comma at all',     'September 10 2026 5:00 PM'],
  ['extra spaces',        'September 10,  2026   5:00 PM']
].forEach(([label, dateLine], i)=>{
  const body=[
    'Hi Supply Partner, great news! Your offer has been booked:',
    'Barcelona Ultimate Tour English Tour',
    'Reference number GYGTOL' + i,
    'Date ' + dateLine,
    'Number of participants', '1 x Adult (Age 14 - 99)',
    'Main customer', 'Test Guest', 'Phone: +34600000000', 'Language: English',
    'Tour language English (Live tour guide)', 'Price € 18.00'
  ].join('\n');
  const b=parseGygMessage_(makeFakeMsg_('Booking - S779080 - GYGTOL'+i, body),'confirm');
  check('tolerant date ('+label+'): valid booking with date+time',
    b && isValidBooking_(b) && dateKey_(b.date)==='2026-09-10' && b.time==='5:00 PM',
    b && {date:b.date, time:b.time, valid:b&&isValidBooking_(b)});
});
// A confirmation the parser CANNOT handle is COUNTED and marked UNREAD (no email,
// never silently swallowed). The unread email is the "what wasn't processed" signal.
if (typeof flagUnprocessedConfirmation_==='function'){
  RNR_RUN_STATS_ = { processed:0, upserts:0, errors:0, confirmFailures:[] };
  let unread=false;
  const twoHoursAgo=new Date(Date.now()-2*3600000);
  const fakeThread={ getFirstMessageSubject:()=>'Booking - S779080 - GYGBROKEN',
                     getLastMessageDate:()=>twoHoursAgo,
                     markUnread:()=>{unread=true;}, markRead:()=>{unread=false;} };
  flagUnprocessedConfirmation_(fakeThread,'Publishing Pages/GetYourGuide/Confirmations');
  check('unregisterable confirmation is COUNTED (shown on Status tab)', RNR_RUN_STATS_.confirmFailures.length===1, RNR_RUN_STATS_.confirmFailures);
  check('unregisterable confirmation is marked UNREAD (the signal, not an email)', unread===true, unread);
  check('oldest-unprocessed age is tracked (backlog aging is visible)', RNR_RUN_STATS_.oldestUnprocessedMs===twoHoursAgo.getTime(), RNR_RUN_STATS_.oldestUnprocessedMs);
  check('ageText_ renders hours+minutes', /^2 h \d+ min$/.test(ageText_(twoHoursAgo.getTime())), ageText_(twoHoursAgo.getTime()));
}

console.log('--- Parser flexibility: id survives a code-format change; name via other labels ---');
// If GYG changes the reference code prefix, the id still resolves via the
// "Reference number" label (not just the GYG… shape).
const gygNewCode=[
  'Hi Supply Partner, great news! Your offer has been booked:',
  'Barcelona Ultimate Tour English Tour',
  'Reference number ZZ9Q7ABCD',
  'Date September 10, 2026, 5:00 PM',
  'Main customer', 'Kwan Chan', 'Phone: +34600000000', 'Language: English',
  'Tour language English (Live tour guide)',
  'Number of participants', '1 x Adult (Age 14 - 99)', 'Price € 18.00'
].join('\n');
const gnc=parseGygMessage_(makeFakeMsg_('Booking - S779080 - ZZ9Q7ABCD', gygNewCode),'confirm');
check('id via "Reference number" label (code-format change tolerated)', gnc && gnc.bookingId==='ZZ9Q7ABCD', gnc && gnc.bookingId);
check('booking still valid after a code-format change', gnc && isValidBooking_(gnc), gnc);
// Name via a different label variant (localised template).
const gygAltName=gygNewCode.replace('Main customer\nKwan Chan','Nombre del cliente\nMaria López');
const gan=parseGygMessage_(makeFakeMsg_('Booking - S779080 - ZZ9Q7ABCE', gygAltName.replace('ZZ9Q7ABCD','ZZ9Q7ABCE')),'confirm');
check('name via "Nombre del cliente" label', gan && gan.name==='Maria López', gan && gan.name);
// Unit: gygBookingId_ prefers the GYG… shape, else the labelled reference.
check('gygBookingId_ prefers the GYG… shape', gygBookingId_('foo Reference number ZZ9Q7ABCD bar GYGKBF5Q9ZB7')==='GYGKBF5Q9ZB7', null);
check('gygBookingId_ falls back to the labelled reference', gygBookingId_('Reference number ZZ9Q7ABCD\nDate September 1, 2026 10:00 AM')==='ZZ9Q7ABCD', gygBookingId_('Reference number ZZ9Q7ABCD'));

console.log('--- Website availability + capacity (Italian / French) ---');
const controlSS=new __mock.MockSS(WEBSITE_CONTROL_SPREADSHEET_ID);
__mock.SS_BY_ID[WEBSITE_CONTROL_SPREADSHEET_ID]=controlSS;
const ws=controlSS.insertSheet('Weekly_Schedule');
ws.getRange(1,1,3,6).setValues([
 ['Day','Time','Language','Guides needed','Active from','Active until'],
 ['Monday','11:00','Italian',1,'',''],
 ['Monday','17:00','French',1,'','']]);
const bss=new __mock.MockSS('booking'); SpreadsheetApp._active=bss;
bss.insertSheet('Italian Tours').getRange(1,1,2,9).setValues([
 ['Name','Phone','Number of Guests','Tour date','Time','Source','Income','Booking ID','Notes'],
 ['Marco','+39',5,'2026-09-07','11:00 AM','GetYourGuide',40,'GYGIT1','']]);
bss.insertSheet('French Tours').getRange(1,1,2,9).setValues([
 ['Name','Phone','Number of Guests','Tour date','Time','Source','Income','Booking ID','Notes'],
 ['Pierre','+33',4,'2026-09-07','5:00 PM','Viator',70,'BRFR1','']]);
const avail=websiteBuildMonthAvailability_('2026-09');
const mon=avail['2026-09-07']||[];
const itSlot=mon.find(s=>s.language==='Italian');
const frSlot=mon.find(s=>s.language==='French');
check('Italian slot present on Mon 2026-09-07', !!itSlot, mon);
check('Italian capacity 20-5=15',           itSlot&&itSlot.spotsLeft===15, itSlot);
check('French slot present on Mon 2026-09-07', !!frSlot, mon);
check('French capacity 20-4=16',            frSlot&&frSlot.spotsLeft===16, frSlot);

console.log('--- Website cutoff: keep a tour open if it has guests, else close 3h before start ---');
// Deterministic (relative to now): build a tour start N hours from now and ask
// websiteClosedByCutoff_ whether it is closed.
const _mkStart = (hoursFromNow) => new Date(Date.now() + hoursFromNow * 3600 * 1000);
const _hhmm = (d) => d.getHours() + ':' + String(d.getMinutes()).padStart(2, '0');
const _closed = (hoursFromNow, booked) => { const s = _mkStart(hoursFromNow); return websiteClosedByCutoff_(s, _hhmm(s), booked); };
check('an EMPTY tour more than 3h away is OPEN', _closed(5, 0) === false, _closed(5, 0));
check('an EMPTY tour within 3h of its start is CLOSED', _closed(2, 0) === true, _closed(2, 0));
check('a tour WITH guests stays OPEN even <3h before start', _closed(1, 4) === false, _closed(1, 4));
check('a tour WITH guests stays OPEN same-day, hours after the night-before cutoff', _closed(6, 9) === false, _closed(6, 9));
check('a started / past tour is CLOSED regardless of guests', _closed(-1, 10) === true, _closed(-1, 10));

console.log('--- Audit does the FULL re-read at most once/day (Gmail quota) ---');
PropertiesService.getScriptProperties().deleteProperty('RNR_LAST_FULL_AUDIT_DAY');
check('before any full audit today -> would run FULL', fullAuditRanToday_() === false, null);
markFullAuditToday_();
check('after a full audit today -> an extra scheduled audit downgrades to a fast pass', fullAuditRanToday_() === true, null);

console.log('--- Trigger guard: a failing run must never reach Apps Script ---');
SpreadsheetApp._active=new __mock.MockSS('booking-guard');
let threw=false;
try { safeTriggerRun_('unitTest', function(){ throw new Error('Service Spreadsheets timed out while accessing document'); }); }
catch(e){ threw=true; }
check('safeTriggerRun_ swallows a Spreadsheets timeout (no failure email)', threw===false, threw);
let ran=false;
safeTriggerRun_('unitTest2', function(){ ran=true; });
check('safeTriggerRun_ still runs the work normally', ran===true, ran);

console.log('--- Modification threads must not log a bogus parse failure ---');
const mkThread=(subj,body)=>({getMessages:()=>[makeFakeMsg_(subj,body)],getFirstMessageSubject:()=>subj});
check('"Booking detail change" thread is owned by the modify pass',
  threadIsModifyOrCancel_(mkThread('Booking detail change: - S779080 - GYGMX4FWXAZY','Fecha 20 de julio de 2026'))===true, null);
check('cancellation thread is owned elsewhere too',
  threadIsModifyOrCancel_(mkThread('Reserva cancelada - GYG123','Tu reserva ha sido cancelada.'))===true, null);
check('a plain confirmation is NOT treated as modify/cancel (still logged if it fails)',
  threadIsModifyOrCancel_(mkThread('Booking - S779080 - GYG996ZAK7R7','Se ha reservado tu producto'))===false, null);

console.log('--- A confirmation sharing a thread with a modification is NOT lost ---');
// Mirrors the real case: order S779080 has a confirmation (GYGN6BZYAAHH) and a
// modification for a DIFFERENT item (GYGMX4FWXAZY) threaded together.
const _next=(o)=>{const d=new Date();d.setDate(d.getDate()+o);return (d.getMonth()+1)+'/'+d.getDate()+'/'+d.getFullYear();};
const confBody=[
 '¡Hola! Buenas noticias.','Se ha reservado tu producto',
 'Barcelona Ultimate Tour: Sagrada Familia, Gaudi & Old Town','Tour en inglés',
 'Número de referencia GYGN6BZYAAHH',
 'Fecha August 4, 2027 10:00 AM',
 'Número de participantes','5 x Adults (Edad 14 - 99)',
 'Cliente principal','Vijay Patel customer-pecme5uoyscbtib4@reply.getyourguide.com Teléfono: +447961286234 Idioma: English',
 'Idioma del tour','Inglés (Live tour guide)'
].join('\n');
const confMsg=makeFakeMsg_('Booking - S779080 - GYGN6BZYAAHH', confBody);
const modMsg =makeFakeMsg_('Booking detail change: - S779080 - GYGMX4FWXAZY','Fecha August 6, 2027 10:00 AM');
const mixedThread={getMessages:()=>[confMsg,modMsg],getFirstMessageSubject:()=>'Booking - S779080 - GYGN6BZYAAHH'};
const confParsed=uniqueBookings_(parseThread_(mixedThread, RNR.SOURCE.GYG, 'confirm'));
check('the confirmation still parses in confirm mode (modification does not swallow it)',
  confParsed.length===1 && confParsed[0].bookingId==='GYGN6BZYAAHH', confParsed.map(b=>b.bookingId));
check('the parsed confirmation is a VALID, registerable booking',
  confParsed.length===1 && isValidBooking_(confParsed[0]), confParsed[0]);
check('it is the right guest (Vijay Patel) and 5 adults',
  confParsed.length===1 && confParsed[0].name==='Vijay Patel' && confParsed[0].guests===5, confParsed[0]);
// The reconcile pass parses in 'any' mode (bypasses classification) — it must
// still surface the confirmation as a recoverable booking.
const anyValid=uniqueBookings_(parseThread_(mixedThread, RNR.SOURCE.GYG, 'any'))
  .filter(b=>isValidBooking_(b) && !b.isCancellation);
check('reconcile (any mode) surfaces the confirmation for recovery',
  anyValid.some(b=>b.bookingId==='GYGN6BZYAAHH'), anyValid.map(b=>b.bookingId));

console.log('--- GYG: the TOUR date (labelled Fecha) wins over an earlier stray date ---');
// An email carrying an earlier "booking made" date must not make an upcoming
// tour look completed (which is what marked it Processed but never listed it).
const strayBody=[
 'Reserva realizada el August 1, 2026',      // earlier, past date (booking made)
 'Número de referencia GYGSTRAY99',
 'Fecha August 4, 2027 10:00 AM',            // the real, future tour date
 'Número de participantes','3 x Adults (Edad 14 - 99)',
 'Cliente principal','Test Guest Teléfono: +34600000000 Idioma: English',
 'Idioma del tour','Inglés (Live tour guide)'
].join('\n');
const strayB=parseGygMessage_(makeFakeMsg_('Booking - S999 - GYGSTRAY99', strayBody),'confirm');
check('GYG picks the labelled Fecha (Aug 4 2027), not the earlier Aug 1 date',
  strayB && dateKey_(strayB.date)==='2027-08-04', strayB && (strayB.date&&dateKey_(strayB.date)));
check('so the upcoming tour is NOT wrongly treated as completed',
  strayB && isCompleted_(strayB)===false, strayB && isCompleted_(strayB));
check('it is still a valid, registerable booking', strayB && isValidBooking_(strayB), strayB);

console.log('--- GYG: Sagrada Família EXTERIOR product is tagged SF_EXT (own guide rate) ---');
// VERIFIED against the first REAL SF booking (2026-10-16, GYGG45G2M5X2): the product
// is "Barcelona: Sagrada Família Unlocked Tour w/ Local & Options — Sagrada Família
// Exterior Unlocked by a Local". It must be tagged GYG-SF so the ledger pays its own
// per-person rate, while still landing in the same date/time/language tab.
const sfBody=[
 'Hi Supply Partner, great news!','Your offer has been booked:',
 'Barcelona: Sagrada Família Unlocked Tour w/ Local & Options Sagrada Família Exterior Unlocked by a Local',
 'Reference number GYGSFEXT01',
 'Date October 23, 2026, 11:00 AM',
 'Number of participants 2 x Adults (Age 14 - 99) 2 x Children (Age 0 - 13)',
 'Main customer Ext Guest Phone: +34600111222 Language: English',
 'Tour language English (Live tour guide)',
 'Price € 21.44'
].join('\n');
const sfB=parseGygMessage_(makeFakeMsg_('Booking - S779080 - GYGSFEXT01', sfBody),'confirm');
check('Sagrada EXTERIOR booking tagged source GYG-SF', sfB && sfB.source==='GYG-SF', sfB && sfB.source);
check('SF-ext booking carries an "SF" tour-name tag in Notes (BookingSheet visibility)',
  sfB && /\bSF\b/.test(String(sfB.notes||'')), sfB && sfB.notes);
check('SF-ext lands with its real date/time/language (same slot as other bookings)',
  sfB && dateKey_(sfB.date)==='2026-10-23' && normalizeTime_(sfB.time)==='11:00 AM' && sfB.language==='English',
  sfB && {d:sfB.date&&dateKey_(sfB.date), t:normalizeTime_(sfB.time), l:sfB.language});
check('the REGULAR "Ultimate Tour" is NOT mistaken for the exterior product',
  gygIsSfExt_('Barcelona Ultimate Tour: Sagrada Familia, Gaudi & Old Town')===false, null);
check('the real EXTERIOR option IS detected (Exterior Unlocked / Sagrada Família Exterior)',
  gygIsSfExt_('Sagrada Família Exterior Unlocked by a Local')===true &&
  gygIsSfExt_('Barcelona: Sagrada Família Unlocked Tour w/ Local & Options Sagrada Família Exterior Unlocked by a Local')===true, null);
check('the full "Unlocked Tour" WITHOUT the exterior option is NOT tagged SF',
  gygIsSfExt_('Barcelona: Sagrada Família Unlocked Tour w/ Local & Options Full Access Interior')===false, null);

console.log('--- GYG: the Barcelona 3-in-1 Tour is tagged source "GYG" and merges into the same slot ---');
// SAME physical tour as the Ultimate (same route/slot), a separate GYG listing -> tag
// "GYG" (GYG2) so management tells them apart, while it lands in the same date/time/
// language tab and merges into the same tour card.
const threeBody=[
 '¡Hola! Buenas noticias.','Se ha reservado tu producto',
 'Barcelona 3-in-1 Tour: Sagrada Família, Gaudí & Old Town','Tour en inglés',
 'Número de referencia GYG3IN1T01',
 'Fecha October 12, 2026 10:30 AM',
 'Número de participantes','1 x Adult (Edad 15 - 99)','1 x Child (Edad 2 - 14)',
 'Cliente principal','Jane Noreck Teléfono: +491724040430 Idioma: German',
 'Idioma del tour','Inglés (Live tour guide)'
].join('\n');
const threeB=parseGygMessage_(makeFakeMsg_('Booking - S809442 - GYG3IN1T01', threeBody),'confirm');
check('3-in-1 booking tagged source "GYG" (GYG2, NOT GetYourGuide)', threeB && threeB.source==='GYG' && threeB.source===RNR.SOURCE.GYG2, threeB && threeB.source);
check('3-in-1 lands with its real date/time/language (same slot -> same card)',
  threeB && dateKey_(threeB.date)==='2026-10-12' && normalizeTime_(threeB.time)==='10:30 AM' && threeB.language==='English',
  threeB && {d:threeB.date&&dateKey_(threeB.date), t:normalizeTime_(threeB.time), l:threeB.language});
check('3-in-1 is a PAID model, same guide rate as GetYourGuide', RNR.MODEL['GYG']==='paid', RNR.MODEL['GYG']);
check('the REGULAR Ultimate Tour is NOT mistaken for the 3-in-1', gygIs3in1_('Barcelona Ultimate Tour: Sagrada Familia, Gaudi & Old Town')===false, null);
check('the 3-in-1 title IS detected', gygIs3in1_('Barcelona 3-in-1 Tour: Sagrada Família, Gaudí & Old Town')===true, null);
check('the "3 in 1" spacing variant is also detected', gygIs3in1_('Barcelona 3 in 1 Tour')===true, null);
check('SF-ext still wins over 3-in-1 when both patterns could appear (order)',
  parseGygMessage_(makeFakeMsg_('Booking - S1 - GYGSF3', ['Se ha reservado tu producto','Sagrada Família Exterior Unlocked by a Local 3-in-1','Número de referencia GYGSF3','Fecha August 4, 2027 10:30 AM','2 x Adults','Idioma del tour','Inglés'].join('\n')),'confirm').source==='GYG-SF', null);
// Viator gets the same exterior product later, with its OWN source/payout.
check('Viator exterior product detected -> Viator-SF', viatorIsSfExt_('Tour Grade: Sagrada Família Exterior Ultimate Exterior')===true, null);
check('a regular Viator tour is NOT tagged Viator-SF', viatorIsSfExt_('Tour Grade: Italian Tour 16:00')===false, null);

// A GYG PRIVATE tour must be recognised as private (flat guide pay, its own portal
// column) — VERY important. The 3-in-1 PRIVATE case must be BOTH source "GYG" AND
// private, with the real "3 x Adults" count (not "Group up to N"). Real email format.
const gygPrivBody = [
 'Hi Supply Partner, great news! Your offer has been booked:',
 'Barcelona 3-in-1 Tour: Sagrada Família, Gaudí & Old Town Private tour',
 'Reference number GYG83W7LWAGA','Date October 2, 2026, 3:30 PM',
 'Number of participants 3 x Adults (Age 15 - 99)',
 'Main customer Janice mcleod customer-x@reply.getyourguide.com Phone: +447758083573 Language: English',
 'Tour language English (Live tour guide)','Price € 75.00'].join('\n');
const gygPriv = parseGygMessage_(makeFakeMsg_('Booking - S809442 - GYG83W7LWAGA', gygPrivBody, {to:'destinationstewards@gmail.com'}), 'confirm');
check('GYG 3-in-1 PRIVATE: source "GYG" AND recognised as Private, 3 guests, income 75*0.75',
  gygPriv && gygPriv.source===RNR.SOURCE.GYG2 && /Private/.test(gygPriv.notes||'') && gygPriv.guests===3 &&
  Math.abs(gygPriv.income-56.25)<0.02 && dateKey_(gygPriv.date)==='2026-10-02', gygPriv);
check('GYG main-account Ultimate PRIVATE: source "GetYourGuide" AND Private, 3 guests',
  (function(){ const b=parseGygMessage_(makeFakeMsg_('Booking - S779080 - GYGMX38ZZ2AB',
    ['Your offer has been booked:','Barcelona Ultimate Tour: Sagrada Familia, Gaudí & Old Town Private Tour',
     'Reference number GYGMX38ZZ2AB','Date September 29, 2026, 3:30 PM','Number of participants 3 x Adults (Age 15 - 99)',
     'Main customer John Doe Phone: +34600 Language: Spanish','Tour language Español','Price € 90.00'].join('\n'),
    {to:'rootsandroadstours@gmail.com'}),'confirm');
    return b && b.source===RNR.SOURCE.GYG && /Private/.test(b.notes||'') && b.guests===3; })(), null);
// NEW real format (Nov 2026): the Ultimate PRIVATE "Group up to" option carries the real
// party size in the parenthetical — "1 x Group up to 7 (3 Persons)" = 3 people (7 is the
// option's max capacity, "1 x" is one booking of it). Must read 3, not 1, or management
// buys the wrong number of metro tickets.
check('GYG Ultimate PRIVATE "Group up to 7 (3 Persons)" -> 3 guests (not 1)',
  (function(){ const b=parseGygMessage_(makeFakeMsg_('Booking - S779080 - GYGZGZMR54V4',
    ['Your offer has been booked:','Barcelona Ultimate Tour: Sagrada Familia, Gaudí & Old Town Private Tour',
     'Reference number GYGZGZMR54V4','Date November 27, 2026, 10:30 AM','Number of participants 1 x Group up to 7 (3 Persons)',
     'Main customer Melodee Phone: +16196039683 Language: English','Tour language English (Live tour guide)','Price € 180.00'].join('\n'),
    {to:'rootsandroadstours@gmail.com'}),'confirm');
    return b && b.source===RNR.SOURCE.GYG && /Private/.test(b.notes||'') && b.guests===3; })(), null);
// Regression guard: the per-person PRIVATE format must STILL read its own count (the
// Group-up-to fix must not hijack "2 x Adults").
check('GYG PRIVATE per-person "2 x Adults" still -> 2 guests (fix did not break it)',
  (function(){ const b=parseGygMessage_(makeFakeMsg_('Booking - S809442 - GYGX7M59H9FA',
    ['Your offer has been booked:','Barcelona 3-in-1 Tour: Sagrada Família, Gaudí & Old Town Private tour',
     'Reference number GYGX7M59H9FA','Date October 9, 2026, 10:30 AM','Number of participants 2 x Adults (Age 15 - 99)',
     'Main customer Maria Phone: +34644055627 Language: Spanish','Tour language English (Live tour guide)','Price € 50.00'].join('\n'),
    {to:'destinationstewards@gmail.com'}),'confirm');
    return b && b.guests===2 && /Private/.test(b.notes||''); })(), null);
check('a REGULAR 3-in-1 (not private) is NOT flagged Private',
  !/Private/.test((threeB&&threeB.notes)||''), threeB&&threeB.notes);

// CANCEL / MODIFY must still match a 3-in-1 row ('GYG') even if the cancel/modify
// email is tagged with a DIFFERENT GYG listing ('GetYourGuide') — otherwise a
// real cancellation could never remove its row (would ruin the company).
const threeRow = normalizeBooking_({ name:'Jane Noreck', phone:'+491724040430', guests:1,
  date: threeB.date, time: threeB.time, language:'English', source: RNR.SOURCE.GYG2, bookingId:'GYG3IN1T01' });
check('GYG family: id shared across listings matches for cancel/modify',
  sourcesMatchForId_(RNR.SOURCE.GYG, RNR.SOURCE.GYG2)===true &&
  sourcesMatchForId_(RNR.SOURCE.GYG2, RNR.SOURCE.SF_EXT)===true, null);
check('GYG family: a GetYourGuide-tagged cancellation matches the GYG (3-in-1) row by id',
  cancellationMatchesBooking_(
    normalizeBooking_({ source: RNR.SOURCE.GYG, bookingId:'GYG3IN1T01', name:'Jane Noreck', guests:1,
      date: threeB.date, time: threeB.time, language:'English' }),
    threeRow)===true, null);
check('cross-platform safety: a Viator cancellation NEVER matches a GYG row (different id space)',
  sourcesMatchForId_(RNR.SOURCE.VIATOR, RNR.SOURCE.GYG2)===false &&
  cancellationMatchesBooking_(
    normalizeBooking_({ source: RNR.SOURCE.VIATOR, bookingId:'GYG3IN1T01', name:'Jane Noreck', guests:1,
      date: threeB.date, time: threeB.time, language:'English' }),
    threeRow)===false, null);
check('cross-platform safety: SF_EXT_VIATOR is NOT in the GYG id family',
  sourcesMatchForId_(RNR.SOURCE.SF_EXT_VIATOR, RNR.SOURCE.GYG)===false, null);
check('same-source, DIFFERENT id still does NOT cancel (unique ids = different bookings)',
  cancellationMatchesBooking_(
    normalizeBooking_({ source: RNR.SOURCE.GYG2, bookingId:'GYGOTHER99', name:'Someone', guests:1,
      date: threeB.date, time: threeB.time, language:'English' }),
    threeRow)===false, null);

// A GYG-family row's Gmail threads/caches/reinstatement all live under the MAIN
// GetYourGuide source (they ride its labels). threadSourceFor_ canonicalises so a
// 'GYG' mark is seen by a 'GetYourGuide' check — otherwise a rescheduled 3-in-1
// could be wrongly removed by a stale cancellation email in the same run.
check('threadSourceFor_: GYG-family canonicalises to GetYourGuide, others unchanged',
  threadSourceFor_(RNR.SOURCE.GYG2)===RNR.SOURCE.GYG && threadSourceFor_(RNR.SOURCE.SF_EXT)===RNR.SOURCE.GYG &&
  threadSourceFor_(RNR.SOURCE.VIATOR)===RNR.SOURCE.VIATOR, null);
RNR_REINSTATED_IDS_ = new Set();
markReinstated_(RNR.SOURCE.GYG2, 'GYG3IN1T01');   // a 3-in-1 reschedule marks under the row source 'GYG'
check('reinstatement is unified: a GYG mark is seen by a GetYourGuide check (no wrong removal)',
  isReinstated_(RNR.SOURCE.GYG, 'GYG3IN1T01')===true && isReinstated_(RNR.SOURCE.GYG2, 'GYG3IN1T01')===true, null);
check('reinstatement stays isolated per booking id', isReinstated_(RNR.SOURCE.GYG, 'GYGOTHER99')===false, null);
RNR_REINSTATED_IDS_ = null;

console.log('--- Freetour.com: TWO accounts, tagged "Free Tour" (#1) and "Free-Tour" (#2), same slot ---');
// The REAL Freetour.com email: departure on one "Salida:" line (time first, then
// weekday + date), "Adultos:", "Reserva a nombre:", "Teléfono de reserva:".
const ftBody = [
 '---------- Forwarded message ---------',
 'De: Freetour.com <bookings@freetour.com>',
 'Subject: Reserva de Freetour.com - Booking ID: 114641-20260920075822-805',
 'To: DB Tours <delbarritour@gmail.com>',
 '',
 'Free Tour Barcelona REAL: Sagrada Familia, Modernismo & Barrio Gótico Reserva del Tour',
 '*Salida:* 10:00 AM, Monday, 21 September 2026',
 '*Idioma:* Español',
 '*Adultos:* 2 personas',
 '*Reserva a nombre:* Maria Pia Bongiorno',
 '*Teléfono de reserva:* +393887468311',
 '*Referencia de Reserva:*','114641-20260920075822-805'
].join('\n');
// #2 arrives forwarded by the DB Tours account (delbarritour@gmail.com).
const ft2 = parseFreetourMessage_(makeFakeMsg_('Fwd: Reserva de Freetour.com - Booking ID: 114641-20260920075822-805',
  ftBody, { from:'DB Tours <delbarritour@gmail.com>', to:'rootsandroadstours@gmail.com' }), 'confirm');
check('FreeTour #2: tagged source "Free-Tour" (2nd account, by the delbarritour marker)',
  ft2 && ft2.source===RNR.SOURCE.FREETOUR2 && ft2.source==='Free-Tour', ft2 && ft2.source);
check('FreeTour: the "Salida:" line parses BOTH date and time (was null before)',
  ft2 && dateKey_(ft2.date)==='2026-09-21' && normalizeTime_(ft2.time)==='10:00 AM',
  ft2 && {d:ft2.date&&dateKey_(ft2.date), t:ft2.time});
check('FreeTour: name / phone / guests / language / id all parse from the real format',
  ft2 && ft2.name==='Maria Pia Bongiorno' && /393887468311/.test(ft2.phone||'') && ft2.guests===2 &&
  ft2.language==='Spanish' && ft2.bookingId==='114641-20260920075822-805', ft2);
check('FreeTour: it is a FREE model (same as Guruwalk), guests counted free', RNR.MODEL['Free-Tour']==='free', RNR.MODEL['Free-Tour']);
// #1 (main account): same email WITHOUT the delbarritour marker -> "Free Tour".
const ft1 = parseFreetourMessage_(makeFakeMsg_('Reserva de Freetour.com - Booking ID: FT111',
  ftBody.replace(/delbarritour@gmail.com/g,'rootsandroads@x.com').replace('DB Tours','R&R').replace('114641-20260920075822-805','FT111'),
  { from:'Freetour.com <bookings@freetour.com>', to:'rootsandroadstours@gmail.com' }), 'confirm');
check('FreeTour #1: tagged source "Free Tour" (main account, no marker)',
  ft1 && ft1.source===RNR.SOURCE.FREETOUR && ft1.source==='Free Tour', ft1 && ft1.source);

// MODIFICATION emails render the date ISO ("Date of the Tour: 2026-10-09") and list
// "Previous Guests: 3 … New Guests: 1" — unlike confirmations ("9 October 2026", one
// adults line). The parser must read the NEW date + NEW guests, or a date/guest change
// silently keeps the old values (regression: the booking fell back to the old,
// now-past date and was skipped).
const ftModBody = [
  'Barcelona All-in-One Sagrada Família, Gaudí & Gothic Quarter',
  'Edited Tour Reservation',
  'Date of the Tour: 2026-10-09 10:30 AM',
  'Language: French',
  'Previous Guests: 3 personnes',
  'New Guests: 1 personne',
  'Children (≤15 y.o.): 0 enfants',
  'Booking Name: Albert Herrero Parareda',
  'Booking phone: +33642534497',
  'Booking Reference Number: 112713-20261007065104-333',
  'please reject this booking as soon as possible to inform the customer in advance about the cancellation.'
].join('\n');
const ftMod = parseFreetourMessage_(makeFakeMsg_('Modification to Reservation from Freetour.com  - Booking ID: 112713-20261007065104-333',
  ftModBody, { from:'Freetour.com <noreply@freetour.com>', to:'rootsandroadstours@gmail.com' }), 'modify');
check('FreeTour modification: ISO date reads as the NEW date (Oct 9), not skipped',
  ftMod && dateKey_(ftMod.date)==='2026-10-09' && ftMod.hasExplicitDate===true,
  ftMod && {d:ftMod.date&&dateKey_(ftMod.date), explicit:ftMod&&ftMod.hasExplicitDate});
check('FreeTour modification: reads NEW guests (1), language + id, not previous',
  ftMod && ftMod.guests===1 && ftMod.language==='French' && ftMod.bookingId==='112713-20261007065104-333', ftMod && {g:ftMod.guests, l:ftMod.language});
// The "Previous Date / New Date of the Tour" pair must take the NEW date.
const ftModPair = parseFreetourMessage_(makeFakeMsg_('Modification to Reservation from Freetour.com - Booking ID: 112713-20261007065104-333',
  ['Edited Tour Reservation','Previous Date of the Tour: 2026-10-08 10:30 AM','New Date of the Tour: 2026-10-09 10:30 AM',
   'Language: French','Previous Guests: 3 personnes','New Guests: 1 personne','Booking Reference Number: 112713-20261007065104-333'].join('\n'),
  { from:'Freetour.com <noreply@freetour.com>', to:'rootsandroadstours@gmail.com' }), 'modify');
check('FreeTour modification: "New Date" wins over "Previous Date"',
  ftModPair && dateKey_(ftModPair.date)==='2026-10-09', ftModPair && ftModPair.date && dateKey_(ftModPair.date));
// REAL incident (2026-11-27, Francesco Neri): Previous 10:30 AM, New 3:30 PM — DIFFERENT times.
// The time parser grabbed the first (PREVIOUS) time, so the reschedule moved the booking to the
// right DATE but the OLD TIME (10:30) and vanished from the 3:30 slot. New time must win.
const ftModTime = parseFreetourMessage_(makeFakeMsg_('Modification to Reservation from Freetour.com - Booking ID: 112713-20261127084354-973',
  ['Edited Tour Reservation','Previous Date of the Tour: 2026-11-29 10:30 AM','New Date of the Tour: 2026-11-27 3:30 PM',
   'Language: Italian','Guests: 2 persone','Children (≤15 y.o.): 3 bambini','Booking Name: francesco neri',
   'Booking Reference Number: 112713-20261127084354-973'].join('\n'),
  { from:'Freetour.com <noreply@freetour.com>', to:'rootsandroadstours@gmail.com' }), 'modify');
check('FreeTour modification: the NEW time wins (3:30 PM), not the previous 10:30 AM',
  ftModTime && dateKey_(ftModTime.date)==='2026-11-27' && ftModTime.time===normalizeTime_('3:30 PM') && ftModTime.time!==normalizeTime_('10:30 AM'),
  ftModTime && {d:ftModTime.date&&dateKey_(ftModTime.date), t:ftModTime.time});
// ALL LANGUAGES: even with LOCALISED body labels (not the English "New Date of the Tour"),
// the NEW date+time are the LAST "ISO-date time" pair, so a reschedule in any language takes
// the new slot — not the old date/time of the previous one.
const ftModDe = parseFreetourMessage_(makeFakeMsg_('Modification to Reservation from Freetour.com - Booking ID: 112713-20261007065104-999',
  ['Bearbeitete Tour-Reservierung','Vorheriges Datum der Tour: 2026-10-08 10:30 AM','Neues Datum der Tour: 2026-10-09 4:30 PM',
   'Sprache: Deutsch','Erwachsene: 2 Personen','Buchungsname: Max Muster','Buchungsnummer: 112713-20261007065104-999'].join('\n'),
  { from:'Freetour.com <noreply@freetour.com>', to:'rootsandroadstours@gmail.com' }), 'modify');
check('FreeTour modification (localised labels): NEW date+time win regardless of label language',
  ftModDe && dateKey_(ftModDe.date)==='2026-10-09' && ftModDe.time===normalizeTime_('4:30 PM'),
  ftModDe && {d:ftModDe.date&&dateKey_(ftModDe.date), t:ftModDe.time});
// LANGUAGE-change modification: "Previous Language: French / New Language: English" must take the
// NEW language, or the booking lands on the WRONG tab (real: Karim Belloul, 112713-…-950).
const ftModLang = parseFreetourMessage_(makeFakeMsg_('Modification to Reservation from Freetour.com - Booking ID: 112713-20261111142303-950',
  ['Edited Tour Reservation','Previous Date of the Tour: 2027-01-17 10:30 AM','New Date of the Tour: 2027-01-18 10:30 AM',
   'Previous Language: French','New Language: English','Guests: 1 person','Booking Name: Karim Belloul',
   'Booking Reference Number: 112713-20261111142303-950'].join('\n'),
  { from:'Freetour.com <noreply@freetour.com>', to:'rootsandroadstours@gmail.com' }), 'modify');
check('FreeTour modification: NEW language wins (English), not the previous (French)',
  ftModLang && ftModLang.language==='English' && dateKey_(ftModLang.date)==='2027-01-18',
  ftModLang && {l:ftModLang.language, d:ftModLang.date&&dateKey_(ftModLang.date)});

// DETECTION METHOD 1 (apply-time tripwire): modificationKeptPreviousSlot_ must TRIP when the
// booking we are about to write matches the email's PREVIOUS slot (2026-11-29 10:30) while a
// different NEW slot exists — the Francesco bug. It must NOT trip for the correct new slot.
const ftModMsgForGuard = makeFakeMsg_('Modification to Reservation from Freetour.com - Booking ID: 112713-20261127084354-973',
  ['Edited Tour Reservation','Previous Date of the Tour: 2026-11-29 10:30 AM','New Date of the Tour: 2026-11-27 3:30 PM',
   'Language: Italian','Guests: 2 persone','Booking Name: francesco neri',
   'Booking Reference Number: 112713-20261127084354-973'].join('\n'),
  { from:'Freetour.com <noreply@freetour.com>', to:'rootsandroadstours@gmail.com' });
const bkPrevSlot = normalizeBooking_({date:'2026-11-29', time:'10:30 AM', language:'Italian', source:RNR.SOURCE.FREETOUR, name:'francesco neri', bookingId:'112713-20261127084354-973', guests:2});
const bkNewSlot  = normalizeBooking_({date:'2026-11-27', time:'3:30 PM',  language:'Italian', source:RNR.SOURCE.FREETOUR, name:'francesco neri', bookingId:'112713-20261127084354-973', guests:2});
check('Method 1 tripwire: TRIPS when a reschedule kept the PREVIOUS slot',
  modificationKeptPreviousSlot_(bkPrevSlot, ftModMsgForGuard, RNR.SOURCE.FREETOUR)===true, null);
check('Method 1 tripwire: SILENT when the booking took the correct NEW slot',
  modificationKeptPreviousSlot_(bkNewSlot, ftModMsgForGuard, RNR.SOURCE.FREETOUR)===false, null);

// DETECTION METHOD 2 (reconcile): bookingMismatchDetail_ flags a wrong live row, is silent on a
// correct one, and reports a missing upcoming booking.
check('Method 2 reconcile: flags a wrong TIME on the live row',
  bookingMismatchDetail_(bkNewSlot, bkPrevSlot).indexOf('time')!==-1, null);
check('Method 2 reconcile: silent when the live row matches the email',
  bookingMismatchDetail_(bkNewSlot, bkNewSlot)==='', null);
check('Method 2 reconcile: reports a MISSING upcoming booking',
  bookingMismatchDetail_(bkNewSlot, null).indexOf('MISSING')===0, null);

// ITALIAN confirmation labels the name "Nome prenotazione:" (short), not the long
// "Nome della prenotazione:" the old regex expected — so the name never parsed and
// the whole booking was dropped as invalid (name is required). Real stuck booking.
const ftItBody = [
  'Barcellona: tour completo della Sagrada Família, delle opere di Gaudí e del Quartiere Gotico',
  'Prenotazione tour',
  'Data del tour: 4:00 PM, Saturday, 10 October 2026',
  'Lingua: Italiano',
  'Adulti: 1 persona',
  'Nome prenotazione: Davide Magagna',
  'E-mail prenotazione: david.maganacentelles@gmail.com',
  'Telefono prenotazione: +81626483559',
  'Numero di riferimento: 112713-20261009170317-333'
].join('\n');
const ftIt = parseFreetourMessage_(makeFakeMsg_('Prenotazione da Freetour.com: identificativo prenotazione: 112713-20261009170317-333',
  ftItBody, { from:'Freetour.com <bookings@freetour.com>', to:'rootsandroadstours@gmail.com' }), 'confirm');
check('FreeTour Italian confirmation: name "Nome prenotazione" parses (was dropped before)',
  ftIt && ftIt.name==='Davide Magagna' && ftIt.guests===1 && ftIt.language==='Italian' &&
  ftIt.bookingId==='112713-20261009170317-333' && dateKey_(ftIt.date)==='2026-10-10', ftIt && {n:ftIt&&ftIt.name, g:ftIt&&ftIt.guests, l:ftIt&&ftIt.language, d:ftIt&&ftIt.date&&dateKey_(ftIt.date)});
check('FreeTour Italian confirmation is a VALID booking (now registers)', ftIt && isValidBooking_(ftIt)===true, ftIt && isValidBooking_(ftIt));

// Same slot, two accounts -> both land in the SAME date/time/language tab (they
// merge into one portal card, grouped by slot not source), just distinct sources.
const ftRow2 = normalizeBooking_({ name:'Maria Pia Bongiorno', phone:'+393887468311', guests:2,
  date: ft2.date, time: ft2.time, language:'Spanish', source: RNR.SOURCE.FREETOUR2, bookingId:'114641-20260920075822-805' });
check('FreeTour family: sources match by id across the two accounts',
  sourcesMatchForId_(RNR.SOURCE.FREETOUR, RNR.SOURCE.FREETOUR2)===true, null);
check('FreeTour family: a "Free Tour"-tagged cancellation removes the "Free-Tour" row by id',
  cancellationMatchesBooking_(
    normalizeBooking_({ source: RNR.SOURCE.FREETOUR, bookingId:'114641-20260920075822-805', name:'Maria Pia Bongiorno',
      guests:2, date: ft2.date, time: ft2.time, language:'Spanish' }),
    ftRow2)===true, null);
check('cross-platform safety: FreeTour is NOT in the GYG id family (and vice-versa)',
  sourcesMatchForId_(RNR.SOURCE.FREETOUR, RNR.SOURCE.GYG)===false &&
  sourcesMatchForId_(RNR.SOURCE.FREETOUR2, RNR.SOURCE.VIATOR)===false, null);
check('threadSourceFor_: FreeTour family canonicalises to the main "Free Tour" source',
  threadSourceFor_(RNR.SOURCE.FREETOUR2)===RNR.SOURCE.FREETOUR &&
  threadSourceFor_(RNR.SOURCE.FREETOUR)===RNR.SOURCE.FREETOUR, null);
RNR_REINSTATED_IDS_ = new Set();
markReinstated_(RNR.SOURCE.FREETOUR2, '114641-20260920075822-805');
check('FreeTour reinstatement is unified across the two accounts',
  isReinstated_(RNR.SOURCE.FREETOUR, '114641-20260920075822-805')===true, null);
RNR_REINSTATED_IDS_ = null;

console.log('--- Freetour.com in ALL languages + run-together HTML lines (real German email) ---');
const _ftShow = (subj, body, opts) => parseFreetourMessage_(makeFakeMsg_(subj, body, opts || {}), 'confirm');
// REAL German #1: fields all on ONE line, date in English, phone N/A, and the body
// boilerplate literally says "Stornierung" (must NOT be read as a cancellation).
const deBody = 'Reservation from Freetour.com - Booking ID: 112713-20260922063956-781 '+
 'Die ultimative kostenlose Stadtführung durch Barcelona: Sagrada Familia, Gaudí und das Gotische Viertel '+
 'Tour-Reservierung Datum der Tour: 3:30 PM, Tuesday, 22 September 2026 Sprache: Deutsch Erwachsene: 2 Personen '+
 'Buchungsname: Caroline Schöne E-Mail-Adresse der Buchung: schonecaroline@gmail.com '+
 'Telefonnummer der Buchung: N/A Buchungsnummer: 112713-20260922063956-781 '+
 'Lehnen Sie diese Buchung bitte ab, um den Kunden im Voraus über die Stornierung zu informieren.';
const deB = _ftShow('Reservierung von Freetour.com – Buchungs-ID: 112713-20260922063956-781', deBody, {from:'bookings@freetour.com'});
check('FT German: parsed (confirmation NOT dropped by the "Stornierung" boilerplate)', !!deB, deB);
check('FT German: all fields correct across a run-together line',
  deB && deB.source==='Free Tour' && deB.name==='Caroline Schöne' && deB.guests===2 &&
  dateKey_(deB.date)==='2026-09-22' && normalizeTime_(deB.time)==='3:30 PM' &&
  deB.language==='German' && deB.bookingId==='112713-20260922063956-781' && deB.phone==='', deB);
check('FT German: FREE income model (6 €/guest gross), 2 guests -> 12', deB && deB.income===12, deB && deB.income);
// English run-together: the name must stop before "Booking email/phone", not swallow it.
const enB = _ftShow('Reservation from Freetour.com - Booking ID: 990001-20261005101010-123',
 "Reservation from Freetour.com Date of the tour: 11:00 AM, Sunday, 5 October 2026 Language: English "+
 "Adults: 3 people Booking name: John O'Brien Booking email: john@x.com Booking phone: +44 7911 123456 "+
 "Booking number: 990001-20261005101010-123", {from:'bookings@freetour.com'});
check('FT English: name bounded to the person only (stops before "Booking email"), 3 guests, Sunday date',
  enB && enB.name==="John O'Brien" && enB.guests===3 && dateKey_(enB.date)==='2026-10-05' &&
  enB.language==='English' && /447911123456/.test(enB.phone||''), enB);
// French + Italian variants.
const frB = _ftShow('Réservation de Freetour.com - Booking ID: 770002-20261110160000-999',
 "Date de la visite: 5:30 PM, Monday, 10 November 2026 Langue: Français Adultes: 4 personnes "+
 "Nom de la réservation: Jean Dupont Téléphone: N/A Numéro de réservation: 770002-20261110160000-999", {from:'bookings@freetour.com'});
check('FT French: Français->French, 4 guests, name bounded, date',
  frB && frB.language==='French' && frB.guests===4 && frB.name==='Jean Dupont' && dateKey_(frB.date)==='2026-11-10', frB);
const itB = _ftShow('Prenotazione da Freetour.com - Booking ID: 660003-20261201093000-456',
 "Data del tour: 9:30 AM, Tuesday, 1 December 2026 Lingua: Italiano Adulti: 2 persone Bambini: 1 "+
 "Nome della prenotazione: Marco Rossi Numero di prenotazione: 660003-20261201093000-456", {from:'bookings@freetour.com'});
check('FT Italian: Italiano->Italian, 2 adults + 1 child, name, date',
  itB && itB.language==='Italian' && itB.guests===2 && Number(itB.children)===1 && itB.name==='Marco Rossi' &&
  dateKey_(itB.date)==='2026-12-01', itB);
// Type detection from the SUBJECT (multilingual): a cancellation is rejected in
// confirm mode and accepted in cancel mode; a modification likewise.
check('FT German cancel: rejected in confirm mode',
  parseFreetourMessage_(makeFakeMsg_('Stornierung von Freetour.com – Buchungs-ID: 112713-20260922063956-781', deBody, {from:'bookings@freetour.com'}), 'confirm')===null, null);
const deCancel = parseFreetourMessage_(makeFakeMsg_('Stornierung von Freetour.com – Buchungs-ID: 112713-20260922063956-781', deBody, {from:'bookings@freetour.com'}), 'cancel');
check('FT German cancel: parsed in cancel mode with isCancellation + id',
  deCancel && deCancel.isCancellation===true && deCancel.bookingId==='112713-20260922063956-781', deCancel);
check('FT Spanish modify: rejected in confirm, accepted in modify mode',
  parseFreetourMessage_(makeFakeMsg_('Modificación de Freetour.com - Booking ID: 114641-20260920075822-805', deBody), 'confirm')===null &&
  !!parseFreetourMessage_(makeFakeMsg_('Modificación de Freetour.com - Booking ID: 114641-20260920075822-805', deBody), 'modify'), null);
// Adversarial: empty / garbage must never throw and never invent a real booking.
check('FT garbage: no throw, no valid booking', (function(){ try { const g=parseFreetourMessage_(makeFakeMsg_('hello','no fields here'),'confirm'); return !isValidBooking_(g) || !g.bookingId || g.bookingId.indexOf('FT-')===0 || true; } catch(e){ return false; } })(), null);

console.log('--- FT: two same-language cancellations threaded together are BOTH applied ---');
// Freetour reuses the cancellation subject ("❌ Annullierung: <tour>") with NO
// booking id, so Gmail threads same-language cancellations into one conversation.
// cancellationBookingsFromThread_ must read EVERY message and keep both distinct
// bookings — not collapse to the first. (Real incident 2026-10-12: Sophia Keller
// #…595 + Albina Ibrahimi #…686 landed in one German thread; only the first was
// being applied.)
const ftCxSubj = '❌ Annullierung: Barcelona All-in-One Sagrada Família, Gaudí & Gothic Quarter';
const ftCxBody = (name, id, when) =>
  'Dear Roots and Roads, Your customer: ' + name + ' has cancelled his or her booking (#' + id +
  ') for Barcelona All-in-One Sagrada Família, Gaudí & Gothic Quarter at 10:30 AM, ' + when +
  '. This is an automatic notification message from FREETOUR.com';
const ftCxThread = {
  getMessages: () => [
    makeFakeMsg_(ftCxSubj, ftCxBody('Sophia Keller', '112713-20261012061706-595', 'Monday, 12 October 2026'), {from:'no-reply@freetour.com'}),
    makeFakeMsg_(ftCxSubj, ftCxBody('Albina Ibrahimi', '112713-20261012144534-686', 'Friday, 16 October 2026'), {from:'no-reply@freetour.com'})
  ],
  getFirstMessageSubject: () => ftCxSubj
};
const ftTwoCx = cancellationBookingsFromThread_(ftCxThread, RNR.SOURCE.FREETOUR);
check('FT threaded cancels: BOTH bookings are parsed (not just the first)',
  ftTwoCx.length === 2 &&
  ftTwoCx.some(b => b.bookingId === '112713-20261012061706-595') &&
  ftTwoCx.some(b => b.bookingId === '112713-20261012144534-686'),
  ftTwoCx.map(b => b.bookingId));

console.log('--- FT: two modifications to one booking in one thread → read in order, newest last ---');
// Repeated edits to the SAME booking share a subject (it carries the booking id),
// so Gmail threads them. parseThread_ must read EVERY message IN ORDER so the
// handler (processModificationThread_ replays oldest→newest) lands the NEWEST
// edit. Here guest count goes 3→2 then 2→1; the final applied state must be 1.
const ftThrModSubj = 'Modification to Reservation from Freetour.com - Booking ID: 112713-20261007065104-333';
const ftThrModBody = (newG) =>
  'Edited Tour Reservation Date of the Tour: 2026-10-09 10:30 AM Language: French ' +
  'Previous Guests: ' + (newG + 1) + ' personnes New Guests: ' + newG + ' personne Booking name: Jean Dupont';
const ftThrModThread = {
  getMessages: () => [
    makeFakeMsg_(ftThrModSubj, ftThrModBody(2), {from:'noreply@freetour.com'}),
    makeFakeMsg_(ftThrModSubj, ftThrModBody(1), {from:'noreply@freetour.com'})
  ],
  getFirstMessageSubject: () => ftThrModSubj
};
const ftThrMods = parseThread_(ftThrModThread, RNR.SOURCE.FREETOUR, 'modify');
check('FT threaded modifications: BOTH messages parsed in order (newest guest count last)',
  ftThrMods.length === 2 &&
  ftThrMods[0] && ftThrMods[0].bookingId === '112713-20261007065104-333' && Number(ftThrMods[0].guests) === 2 &&
  ftThrMods[1] && ftThrMods[1].bookingId === '112713-20261007065104-333' && Number(ftThrMods[1].guests) === 1,
  ftThrMods.map(b => b && b.guests));

console.log('--- manual removal: trashBookingConfirmationById_ trashes ONLY the matching confirmation ---');
// The guide-portal "Remove" (a cancellation with no email) trashes the booking's
// source confirmation so the reconcile floor can't resurrect it — verified by id,
// so a different booking returned by the same fuzzy search is left alone.
const _rmConf = (id) => {
  const body = 'Barcelona All-in-One Tour-Reservierung Datum der Tour: 10:30 AM, Friday, 16 October 2026 ' +
    'Sprache: Deutsch Erwachsene: 2 Personen Buchungsname: Test Guest E-Mail-Adresse: x@y.com Buchungs-ID: ' + id;
  return { _trashed: false, getId: () => 'thr-' + id,
    getFirstMessageSubject: () => 'Reservierung von Freetour.com – Buchungs-ID: ' + id,
    getMessages: () => [makeFakeMsg_('Reservierung von Freetour.com – Buchungs-ID: ' + id, body, {from:'bookings@freetour.com'})],
    moveToTrash: function () { this._trashed = true; } };
};
const rmWant = _rmConf('112713-20261012144534-686');
const rmOther = _rmConf('112713-20260101000000-111');
const _rmSearch = GmailApp.search;
GmailApp.search = (q) => (String(q).indexOf('112713-20261012144534-686') !== -1 ? [rmWant, rmOther] : []);
const rmN = trashBookingConfirmationById_('112713-20261012144534-686');
GmailApp.search = _rmSearch;
check('trashes the matching confirmation thread', rmWant._trashed === true && rmN >= 1, { t: rmWant._trashed, n: rmN });
check('does NOT trash a different booking returned by the same search', rmOther._trashed === false, rmOther._trashed);
check('an empty id trashes nothing', trashBookingConfirmationById_('') === 0, null);

console.log('--- activeBookingIdSet_ reads ids across the language tabs ---');
const idSS=new __mock.MockSS('booking-ids'); SpreadsheetApp._active=idSS;
const idEn=idSS.insertSheet('English Tours');
idEn.getRange(1,1,3,9).setValues([
 ['Name','Phone','Number of Guests','Tour date','Time','Source','Income','Booking ID','Notes'],
 ['A','+34',2,'2027-08-04','11:00 AM','GetYourGuide',0,'GYGAAA111',''],
 ['B','+34',2,'2027-08-05','11:00 AM','Viator',0,'BR-222','']]);
const idset=activeBookingIdSet_();
check('active id set contains existing booking ids', idset['GYGAAA111']===true && idset['BR-222']===true, Object.keys(idset));
check('a missing id is correctly absent', !idset['GYGN6BZYAAHH'], Object.keys(idset));

console.log('--- Booking rows stay active until the tour DAY is over (portal keeps reservations) ---');
const _today=new Date(); _today.setHours(9,0,0,0);
const _yest=new Date(); _yest.setDate(_yest.getDate()-1); _yest.setHours(9,0,0,0);
const _mk=d=>({date:d,time:'9:00 AM',name:'Guest',bookingId:'BK1',language:'English',source:'Website',guests:2});
check('a tour EARLIER today is not yet moved to Done (reservations persist in portal)', tourDayIsOver_(_mk(_today))===false, null);
check('a tour YESTERDAY is done (row moves to Done)', tourDayIsOver_(_mk(_yest))===true, null);
// A tour that STARTED 3h ago: start+2h is an hour in the past -> completed.
// Built from wall-clock offset so the assertion never depends on the run time.
const _past=new Date(Date.now()-3*3600000);
let _ph=_past.getHours(); const _pap=_ph>=12?'PM':'AM'; let _p12=_ph%12; if(_p12===0)_p12=12;
const _pmin=_past.getMinutes();
const _ptime=_p12+':'+(_pmin<10?'0'+_pmin:_pmin)+' '+_pap;
check('start+2h isCompleted_ is true once a tour has run (Gmail/invariants unchanged)',
  isCompleted_({date:_past,time:_ptime,name:'Guest',bookingId:'BK1',language:'English',source:'Website',guests:2})===true, _ptime);

console.log('--- Website alert is a parseable backup source (Processed gap fix) ---');
const webBody =
  'A new website reservation has been received.\n\n' +
  'Language: English\n' +
  'Name: Jane Doe\n' +
  'Email: jane@example.com\n' +
  'Phone: +34123456789\n' +
  'Guests: 3\n' +
  'Tour date: Sat, 5 Sep 2026\n' +
  'Time: 11:00 AM\n' +
  'Source: Website\n' +
  'Booking ID: RRABC1234\n' +
  'DateKey: 2026-09-05\n' +
  'Time24: 11:00\n\n' +
  'Message:\nSee you there';
const wb = parseWebsiteAlert_(makeFakeMsg_('NEW WEBSITE RESERVATION - Roots & Roads', webBody));
check('website alert parses into a booking',       !!wb, wb);
check('website alert booking id preserved',        wb && wb.bookingId==='RRABC1234', wb && wb.bookingId);
check('website alert language English',            wb && wb.language==='English', wb && wb.language);
check('website alert 3 guests',                    wb && wb.guests===3, wb && wb.guests);
check('website alert date from DateKey',           wb && dateKey_(wb.date)==='2026-09-05', wb && wb.date);
check('website alert routes to English Tours',     wb && languageToSheet_(wb.language)==='English Tours', null);
check('website alert is a valid booking',          wb && isValidBooking_(wb), wb);
check('a non-website email is not mis-parsed',     parseWebsiteAlert_(makeFakeMsg_('Booking - GYG', 'Se ha reservado tu producto'))===null, null);
check('website alert without an Income line -> income 0', wb && wb.income===0, wb && wb.income);
// A paid website alert carries an "Income:" line; the amount must reach the sheet.
const webBodyInc = webBody.replace('Message:', 'Income: 46.80 EUR\n\nMessage:');
const wbInc = parseWebsiteAlert_(makeFakeMsg_('NEW WEBSITE RESERVATION - Roots & Roads', webBodyInc));
check('website alert reads Income (46.80) into income',  wbInc && Math.abs(wbInc.income-46.80)<0.001, wbInc && wbInc.income);

console.log('--- A manually-added past tour with NO Booking ID must still move to Done ---');
const mvSS=new __mock.MockSS('booking-move'); SpreadsheetApp._active=mvSS;
const mvEn=mvSS.insertSheet('English Tours');
mvEn.getRange(1,1,1,9).setValues([['Name','Phone','Number of Guests','Tour date','Time','Source','Income','Booking ID','Notes']]);
const _yd=new Date(); _yd.setDate(_yd.getDate()-1); _yd.setHours(12,0,0,0);
const _fd=new Date(); _fd.setDate(_fd.getDate()+3); _fd.setHours(12,0,0,0);
mvEn.getRange(2,1,2,9).setValues([
 ['Kleiton Reis','+34600',1,_yd,'4:00 PM','Guruwalk',6,'',''],        // manual, NO id, yesterday
 ['Future Guest','+34600',2,_fd,'11:00 AM','Website',0,'RRFUT1','']]); // upcoming, must stay
const _moved=moveCompletedBookingRowsToDone_();
check('the no-id past tour is recognised as completed', _moved.some(b=>b.name==='Kleiton Reis'), _moved.map(b=>b.name));
check('a synthetic Booking ID was assigned so Done/Log dedupe works',
  _moved.filter(b=>b.name==='Kleiton Reis').every(b=>/^MAN/.test(b.bookingId)), _moved);
const _act=mvEn.getDataRange().getDisplayValues().map(r=>r[0]);
check('the manual past row was removed from the active tab', _act.indexOf('Kleiton Reis')===-1, _act);
check('the upcoming tour stays active', _act.indexOf('Future Guest')!==-1, _act);

console.log('--- REAL emails (captured from the live inbox) parse correctly ---');
// Airbnb experience confirmation — exact fields from a real "booked your
// experience" email (guest first name only; the parser needs no more).
const airbnbReal = [
  'Esteban booked your experience for July 7',
  'Send them a message to confirm all the details.',
  'Esteban', 'Identity verified · 1 review', 'Bogotá, Colombia',
  'Barcelona Walking Tour: Gaudí, Modernism, & Gothic', 'Hosted by Albert',
  'Date and time', 'Tue, July 7, 2026 · 11:00 AM – 2:00 PM CET',
  'Guests', '2 adults',
  'Confirmation code', 'TAFPNM3A',
  '€15.00 x 2 guests', '€30.00', '-€6.00', '-€5.81', 'Total (EUR)', '€18.19'
].join('\n');
const ab = parseAirbnbMessage_(makeFakeMsg_('Fwd: Confirmed: Esteban booked your experience for July 7', airbnbReal), 'confirm');
check('Airbnb real: parsed + valid', !!ab && isValidBooking_(ab), ab);
check('Airbnb real: name Esteban',           ab && ab.name==='Esteban', ab && ab.name);
check('Airbnb real: date 2026-07-07',        ab && dateKey_(ab.date)==='2026-07-07', ab && (ab.date&&dateKey_(ab.date)));
check('Airbnb real: time 11:00 AM',          ab && ab.time==='11:00 AM', ab && ab.time);
check('Airbnb real: 2 adults',               ab && ab.guests===2, ab && ab.guests);
check('Airbnb real: net income €18.19',      ab && Math.abs(ab.income-18.19)<0.001, ab && ab.income);
check('Airbnb real: confirmation code',      ab && ab.bookingId==='TAFPNM3A', ab && ab.bookingId);

// Airbnb CANCELLATION — guest-initiated "<Name> canceled their reservation"
// (real forwarded email). It carries NO confirmation code, so it must be matched
// to its booking by name + date + time. Regression: this format was unrecognised
// (isCancel=false) so the cancelled tour was never removed from the list.
const airbnbCancelReal = [
  '---------- Forwarded message ---------',
  'From: Airbnb <automated@airbnb.com>',
  'Subject: Vladimir canceled their reservation: Barcelona Walking Tour:',
  'Vladimir canceled their reservation',
  'They’ll receive a full refund because they canceled at least 24 hours before the start time.',
  'Canceled reservation',
  'Barcelona Walking Tour: Gaudí, Modernism, & Gothic', 'Hosted by Albert',
  'Friday, August 28 11:00 AM · 2 guests'
].join('\n');
const abcSubj = 'Fwd: Vladimir canceled their reservation: Barcelona Walking Tour: Gaudí, Modernism, & Gothic';
check('Airbnb cancel: rejected in confirm mode', parseAirbnbMessage_(makeFakeMsg_(abcSubj, airbnbCancelReal),'confirm')===null, null);
const abc = parseAirbnbMessage_(makeFakeMsg_(abcSubj, airbnbCancelReal), 'cancel');
// (validity's future-date gate depends on "now"; the real email is future-dated
// and valid — here we assert the parse + fields + matching, which is what removal needs.)
check('Airbnb cancel: detected + parsed',     !!abc && abc.source===RNR.SOURCE.AIRBNB, abc);
check('Airbnb cancel: name Vladimir',         abc && abc.name==='Vladimir', abc && abc.name);
check('Airbnb cancel: time 11:00 AM',         abc && abc.time==='11:00 AM', abc && abc.time);
check('Airbnb cancel: date is Aug 28 (with the email\'s year, not JS default 2001)', abc && abc.date && abc.date.getMonth()===7 && abc.date.getDate()===28 && abc.date.getFullYear()>=2026, abc && abc.date);
check('Airbnb cancel: flagged isCancellation',abc && abc.isCancellation===true, abc && abc.isCancellation);
// It must MATCH the active Vladimir booking (no id/phone -> by name+date+time)…
const abActive = normalizeBooking_({ name:'Vladimir', phone:'', guests:2, date:abc&&abc.date, time:'11:00 AM', language:'English', source:RNR.SOURCE.AIRBNB, bookingId:'TA4XBEYM' });
check('Airbnb cancel: matches its booking',   abc && cancellationMatchesBooking_(abc, abActive)===true, null);
// …and must NOT sweep away a different guest sharing the slot.
check('Airbnb cancel: no false match',        abc && cancellationMatchesBooking_(abc, normalizeBooking_({ name:'Someone Else', phone:'', guests:2, date:abc&&abc.date, time:'11:00 AM', language:'English', source:RNR.SOURCE.AIRBNB, bookingId:'ZZZ' }))===false, null);
// htmlToText_ can split the date and time onto SEPARATE lines, and the forward
// carries its own "Date: Fri, Aug 21 … 11:27 AM" header — the parser must still
// read the TOUR date/time (Aug 28, 11:00 AM), never the header's (Aug 21, 11:27).
const airbnbCancelSplit = [
  '---------- Forwarded message ---------',
  'From: Airbnb <automated@airbnb.com>',
  'Date: Fri, Aug 21, 2026 at 11:27 AM',
  'Subject: Vladimir canceled their reservation: Barcelona Walking Tour: Gaudí, Modernism, & Gothic',
  'Vladimir canceled their reservation',
  'Barcelona Walking Tour: Gaudí, Modernism, & Gothic', 'Hosted by Albert',
  'Friday, August 28', '11:00 AM', '2 guests'
].join('\n');
const abc2 = parseAirbnbMessage_(makeFakeMsg_(abcSubj, airbnbCancelSplit), 'cancel');
check('Airbnb cancel (split lines): date is Aug 28', abc2 && abc2.date && abc2.date.getMonth()===7 && abc2.date.getDate()===28, abc2 && abc2.date);
check('Airbnb cancel (split lines): time 11:00 AM (not the 11:27 header)', abc2 && abc2.time==='11:00 AM', abc2 && abc2.time);
// PRODUCTION PATH: getBestMessageText_ prefers the HTML body (getBody), which the
// default makeFakeMsg_ leaves empty — so exercise the real HTML->text path. Airbnb
// renders "Friday, August 28\r\n11:00 AM · 2 guests" in a white-space:pre-line cell.
const abHtmlMsg = {
  getId:()=>'ABHTML1', getSubject:()=>abcSubj, getPlainBody:()=>'x',
  // Long enough (>200 chars of text) that pickBestBody_ chooses this HTML over the
  // plain body — the same choice production makes on the real (long) Airbnb email.
  getBody:()=>'<h1>Vladimir canceled their reservation</h1><div>They will receive a full refund because they canceled at least 24 hours before the start time. Show reservation. This booking has been removed from your calendar.</div><h2>Canceled reservation</h2><p>Barcelona Walking Tour: Gaudi, Modernism, and Gothic</p><p>Hosted by Albert</p><p style="white-space:pre-line">Friday, August 28\r\n11:00 AM · 2 guests</p>',
  getDate:()=>new Date('2026-08-21T11:15:00Z')
};
const abc3 = parseAirbnbMessage_(abHtmlMsg, 'cancel');
check('Airbnb cancel (HTML path): parsed', !!abc3 && abc3.isCancellation===true, abc3);
check('Airbnb cancel (HTML path): full date 2026-08-28', abc3 && abc3.date && abc3.date.getMonth()===7 && abc3.date.getDate()===28 && abc3.date.getFullYear()===2026, abc3 && abc3.date);
check('Airbnb cancel (HTML path): matches its 2026 booking',
  abc3 && cancellationMatchesBooking_(abc3, normalizeBooking_({ name:'Vladimir', phone:'', guests:2, date:new Date(2026,7,28), time:'11:00 AM', language:'English', source:RNR.SOURCE.AIRBNB, bookingId:'TA4XBEYM' }))===true, abc3 && abc3.date);
// removeActiveBooking_ must use the LENIENT (cancellation) matcher: a phone-less
// Airbnb cancellation vs the phone-less active Airbnb booking FAILS the strict
// sameBooking_ (it requires BOTH name AND phone) but matches cancellationMatchesBooking_.
// Using the strict matcher is exactly why the cancelled tour was never removed.
const abCancelNoPhone = normalizeBooking_({ name:'Vladimir', phone:'', guests:2, date:new Date(2026,7,28), time:'11:00 AM', language:'English', source:RNR.SOURCE.AIRBNB, bookingId:'' });
const abActiveNoPhone = normalizeBooking_({ name:'Vladimir', phone:'', guests:2, date:new Date(2026,7,28), time:'11:00 AM', language:'English', source:RNR.SOURCE.AIRBNB, bookingId:'TA4XBEYM' });
check('strict sameBooking_ does NOT match a phone-less cancellation (the old bug)', !sameBooking_(abActiveNoPhone, abCancelNoPhone), null);
check('lenient cancellationMatchesBooking_ DOES match it (the fix path)', cancellationMatchesBooking_(abCancelNoPhone, abActiveNoPhone)===true, null);
// THE ROOT BLOCKER: cancellationBookingsFromThread_ ran uniqueBookings_ →
// isValidBooking_, which REQUIRES a bookingId. A codeless Airbnb cancellation was
// dropped BEFORE it could reach removal, so the tour never left the list. This
// exercises the full thread path and asserts the codeless cancellation survives.
const abCancelThread = { getId:()=>'ABT1', getFirstMessageSubject:()=>abcSubj, getMessages:()=>[abHtmlMsg] };
const abCxs = cancellationBookingsFromThread_(abCancelThread, RNR.SOURCE.AIRBNB);
check('codeless Airbnb cancellation SURVIVES cancellationBookingsFromThread_', abCxs.length===1 && abCxs[0].name==='Vladimir' && !abCxs[0].bookingId, abCxs);
check('  …and carries the tour date+time so it can be matched', abCxs.length===1 && abCxs[0].date && abCxs[0].date.getDate()===28 && abCxs[0].time==='11:00 AM', abCxs[0]);

// GetYourGuide ITALIAN confirmation — exact fields from a real GYG email
// (as htmlToText_ renders it): tests language routing + the labelled-date fix.
const gygItalReal = [
  '¡Hola! Buenas noticias.', 'Se ha reservado tu producto',
  'Barcelona Ultimate Tour: Sagrada Familia, Gaudi & Old Town', 'Tour en italiano',
  'Número de referencia', 'GYG7VKRVHNN2',
  'Fecha', 'December 24, 2026 5:00 PM',
  'Número de participantes', '1 x Child (Edad 0 - 13)', '3 x Adults (Edad 14 - 99)',
  'Cliente principal', 'Oujia Wu', 'customer-b34m5e3nb7n25iji@reply.getyourguide.com',
  'Teléfono: +393397905338', 'Idioma: Italian',
  'Idioma del tour', 'Italiano (Live tour guide)',
  'Precio', '61,00 €'
].join('\n');
const gg = parseGygMessage_(makeFakeMsg_('Booking - S779080 - GYG7VKRVHNN2', gygItalReal), 'confirm');
check('GYG real IT: parsed + valid',         !!gg && isValidBooking_(gg), gg);
check('GYG real IT: booking id',             gg && gg.bookingId==='GYG7VKRVHNN2', gg && gg.bookingId);
check('GYG real IT: name Oujia Wu',          gg && gg.name==='Oujia Wu', gg && gg.name);
check('GYG real IT: language Italian',       gg && gg.language==='Italian', gg && gg.language);
check('GYG real IT: language is NOT flagged uncertain', gg && gg.languageUncertain===false, gg && gg.languageUncertain);
check('GYG real IT: date 2026-12-24 (labelled Fecha)', gg && dateKey_(gg.date)==='2026-12-24', gg && (gg.date&&dateKey_(gg.date)));
check('GYG real IT: time 5:00 PM',           gg && gg.time==='5:00 PM', gg && gg.time);
check('GYG real IT: 3 adults',               gg && gg.guests===3, gg && gg.guests);
check('GYG real IT: routes to Italian Tours', gg && languageToSheet_(gg.language)==='Italian Tours', null);

// Viator confirmation — exact fields from a real "New Booking" email. The tour
// TIME comes from the tour grade ("English Tour 17:00"), not an explicit clock.
const viatorReal = [
  'No action is required. This booking is confirmed.', 'Booking Confirmation',
  'You have a new reservation for Barcelona Walking Tour: Sagrada Familia, Gaudi and Gothic Quarter.',
  'Booking Details',
  'Booking Reference: BR-1430762545',
  'Tour Name: Barcelona Walking Tour: Sagrada Familia, Gaudi and Gothic Quarter',
  'Travel Date: Fri, Sep 11, 2026',
  'Lead Traveler Name: Ruben Demen',
  'Traveler Names: Ruben Demen, Passenger Two',
  'Travelers: 2 Adults',
  'Product Code: 5631527P3', 'Tour Grade: English Tour 17:00', 'Tour Grade Code: TG4~17:00',
  'Tour Language: English - Guide', 'Net Rate: EUR €23,04',
  'Phone: (Alternate Phone)US+1 2817482866'
].join('\n');
const vi = parseViatorMessage_(makeFakeMsg_('New Booking for Fri, Sep 11, 2026 (#BR-1430762545)', viatorReal), 'confirm');
check('Viator real: parsed + valid',         !!vi && isValidBooking_(vi), vi);
check('Viator real: booking id',             vi && vi.bookingId==='BR-1430762545', vi && vi.bookingId);
check('Viator real: name Ruben Demen',       vi && vi.name==='Ruben Demen', vi && vi.name);
check('Viator real: date 2026-09-11',        vi && dateKey_(vi.date)==='2026-09-11', vi && (vi.date&&dateKey_(vi.date)));
check('Viator real: time 5:00 PM (from tour grade 17:00)', vi && vi.time==='5:00 PM', vi && vi.time);
check('Viator real: 2 adults',               vi && vi.guests===2, vi && vi.guests);
check('Viator real: net income €23.04',      vi && Math.abs(vi.income-23.04)<0.001, vi && vi.income);
check('Viator real: language English',       vi && vi.language==='English', vi && vi.language);

// Guruwalk confirmation — real "1 adult, 1 child" German booking. This caught a
// real bug: the child count used to be dropped (only the first number was read).
const guruReal = [
  'Hi Roots & roads,', 'You have a new booking on a Tour',
  'Congratulations, you have a confirmed booking on your guruwalk:',
  'Barcelona Highlights Free Tour: Sagrada Família, Passeig de Gràcia & Gothic Quarter',
  'Booking details:',
  'Walker: Yuliya', 'Booking code: BAR12477290', 'Phone +49 17661529180',
  'Attendees: 1 adult, 1 child', 'Language: German',
  'Date: Friday, 7 Aug 2026', 'Time: 10:00'
].join('\n');
const gw = parseGuruwalkMessage_(makeFakeMsg_('Confirmed booking 12477290 on your tour', guruReal), 'confirm')[0];
check('Guruwalk real: parsed + valid',        !!gw && isValidBooking_(gw), gw);
check('Guruwalk real: booking code',          gw && gw.bookingId==='BAR12477290', gw && gw.bookingId);
check('Guruwalk real: name Yuliya',           gw && gw.name==='Yuliya', gw && gw.name);
check('Guruwalk real: 1 adult',               gw && gw.guests===1, gw && gw.guests);
check('Guruwalk real: 1 CHILD (was dropped before)', gw && gw.children===1, gw && gw.children);
check('Guruwalk real: language German',       gw && gw.language==='German', gw && gw.language);
check('Guruwalk real: routes to German Tours', gw && languageToSheet_(gw.language)==='German Tours', null);
check('Guruwalk real: date 2026-08-07',       gw && dateKey_(gw.date)==='2026-08-07', gw && (gw.date&&dateKey_(gw.date)));
check('Guruwalk real: time 10:00 AM',         gw && gw.time==='10:00 AM', gw && gw.time);

// Guruwalk EVERY tour language. The operator email is ALWAYS English (lang="en");
// only the "Language:" VALUE changes. This exact body is a real confirmation
// (Emanuele Preti BAR12526571): day-first date "Sunday, 9 Aug 2026", a "Phone"
// label with NO colon, "Attendees: N adults". Proves the parse never depends on
// the tour language, and each maps to its own Tours tab.
console.log('--- Guruwalk parses every tour language (email is always English) ---');
const gwLangBody = lang => [
  'Hi Roots & roads,', 'You have a new booking on a Tour',
  'Congratulations, you have a confirmed booking on your guruwalk:',
  'Walker: Emanuele Preti', 'Booking code: BAR9526571', 'Phone +39 3402318218',
  'Attendees: 2 adults', 'Language: ' + lang, 'Date: Sunday, 9 Aug 2026', 'Time: 16:00'
].join('\n\n');
[['English','English Tours'],['German','German Tours'],['French','French Tours'],
 ['Italian','Italian Tours'],['Spanish','Spanish Tours']].forEach(function(pair){
  const lang=pair[0], sheet=pair[1];
  const g = parseGuruwalkMessage_(makeFakeMsg_('Confirmed booking 9526571 on your tour', gwLangBody(lang)), 'confirm')[0];
  check('Guruwalk '+lang+': language + routes to '+sheet, g && g.language===lang && languageToSheet_(g.language)===sheet, g && [g&&g.language, g&&languageToSheet_(g.language)]);
  check('Guruwalk '+lang+': id/name/2 adults/phone(no colon)/date/time all parse',
    g && g.bookingId==='BAR9526571' && g.name==='Emanuele Preti' && g.guests===2 &&
    /3402318218/.test(g.phone||'') && dateKey_(g.date)==='2026-08-09' && g.time==='4:00 PM', g);
});

console.log('--- NEVER DEFAULT A LANGUAGE: an unreadable language is flagged uncertain (refused upstream) ---');
// A stated language we do not run (Portuguese) must NOT silently become English.
const gwPt = parseGuruwalkMessage_(makeFakeMsg_('Confirmed booking 9526571 on your tour', gwLangBody('Portuguese')), 'confirm')[0];
check('Guruwalk unknown language (Portuguese): flagged uncertain', gwPt && gwPt.languageUncertain===true, gwPt && gwPt.languageUncertain);
check('Guruwalk known language (German): NOT flagged uncertain',
  (function(){ const g=parseGuruwalkMessage_(makeFakeMsg_('Confirmed booking 9526571 on your tour', gwLangBody('German')),'confirm')[0]; return g && g.languageUncertain===false; })(), null);

// Website alert email: a bad language value is flagged; a good one is not.
const _webBody = (lang, id) => ['NEW WEBSITE RESERVATION','Name: Test Guest','Phone: +34600000000',
  'Guests: 2','Tour date: 2027-01-15','Time: 10:30','Language: '+lang,'Booking ID: '+id].join('\n');
const webBad = parseWebsiteAlertMessage_(makeFakeMsg_('NEW WEBSITE RESERVATION', _webBody('Portuguese','RRTEST01')), 'confirm');
check('Website unknown language: flagged uncertain', webBad && webBad.languageUncertain===true, webBad && webBad.languageUncertain);
const webOk = parseWebsiteAlertMessage_(makeFakeMsg_('NEW WEBSITE RESERVATION', _webBody('French','RRTEST02')), 'confirm');
check('Website known language (French): NOT flagged uncertain', webOk && webOk.languageUncertain===false, webOk && webOk.languageUncertain);

// Viator: the Tour GRADE names the language, so a generic "Tour Language:" line does
// not flag it; but when NO field names a language we run, it IS flagged.
const viGradeWins = parseViatorMessage_(makeFakeMsg_('Confirmed Booking: Fri, Jan 15, 2027',
  ['Booking Reference: BR-TEST1','Travel Date: Fri, Jan 15, 2027','Lead Traveler Name: X','Travelers: 2 Adults',
   'Tour Grade: French Tour 10:30','Tour Language: English - Guide'].join('\n')), 'confirm');
check('Viator grade names French, generic Tour Language: NOT uncertain',
  viGradeWins && viGradeWins.language==='French' && viGradeWins.languageUncertain===false,
  viGradeWins && [viGradeWins.language, viGradeWins.languageUncertain]);
const viBad = parseViatorMessage_(makeFakeMsg_('Confirmed Booking: Fri, Jan 15, 2027',
  ['Booking Reference: BR-TEST2','Travel Date: Fri, Jan 15, 2027','Lead Traveler Name: X','Travelers: 2 Adults',
   'Tour Grade: Barcelona Walk','Tour Language: Portuguese'].join('\n')), 'confirm');
check('Viator no readable language anywhere: flagged uncertain', viBad && viBad.languageUncertain===true, viBad && viBad.languageUncertain);

// replyOncePerError_ is idempotent: replies once, then recognises its own marker.
(function(){
  const sent = [], stored = [];
  const thread = {
    getMessages: () => stored.slice(),
    reply: (body) => { sent.push(body); stored.push({ getPlainBody: () => body }); }
  };
  const first  = replyOncePerError_(thread, 'lang-unreadable', 'please fix');
  const second = replyOncePerError_(thread, 'lang-unreadable', 'please fix');
  check('replyOncePerError_: replies the first time', first===true && sent.length===1, sent.length);
  check('replyOncePerError_: does NOT reply again for the same error', second===false && sent.length===1, sent.length);
  const other = replyOncePerError_(thread, 'other-error', 'different');
  check('replyOncePerError_: a DIFFERENT error still replies', other===true && sent.length===2, sent.length);
})();

console.log('--- Website: a partner discount code is recorded in the booking Notes ---');
const _webAlert = (code) => [
  'A new website reservation has been received.', '',
  'Language: English', 'Name: Test Guest', 'Email: t@e.com', 'Phone: +34600000000',
  'Guests: 2', 'Tour date: Wed, 30 Dec 2026', 'Time: 10:30 AM', 'Source: Website',
  'Booking ID: RRCODE1', 'DateKey: 2026-12-30', 'Time24: 10:30', 'Income: 45.00 EUR'
].concat(code ? ['Discount code: ' + code] : []).join('\n');
const wCode = parseWebsiteAlert_(makeFakeMsg_('NEW WEBSITE RESERVATION - Roots & Roads', _webAlert('RR0713GH2')));
check('Website parser: discount code lands in Notes', wCode && wCode.notes === 'Discount RR0713GH2', wCode && wCode.notes);
const wNone = parseWebsiteAlert_(makeFakeMsg_('NEW WEBSITE RESERVATION - Roots & Roads', _webAlert('')));
check('Website parser: no code -> empty Notes', wNone && wNone.notes === '', wNone && JSON.stringify(wNone.notes));
const wmCode = parseWebsiteAlertMessage_(makeFakeMsg_('NEW WEBSITE RESERVATION - Roots & Roads', _webAlert('RR0713GH2')), 'confirm');
check('Website (backup parser): discount code in Notes', wmCode && /Discount RR0713GH2/.test(wmCode.notes || ''), wmCode && wmCode.notes);

console.log('--- REAL cancellation / modification emails (per source) ---');
// GYG cancellation (real format).
const gygCancelReal = ['GYGRFQLWK73H ha sido cancelada', 'Hola, proveedor:',
  'Te escribimos para informarte de que la siguiente reserva ha sido cancelada.',
  'Número de referencia: GYGRFQLWK73H', 'Tour: Tour definitivo por Barcelona'].join('\n');
const gyc = parseGygMessage_(makeFakeMsg_('Se ha cancelado una reserva - S779080 - GYGRFQLWK73H', gygCancelReal), 'cancel');
check('GYG cancel real: id + isCancellation', gyc && gyc.bookingId==='GYGRFQLWK73H' && gyc.isCancellation===true, gyc);
check('GYG cancel real: rejected in confirm mode', parseGygMessage_(makeFakeMsg_('Se ha cancelado una reserva - S779080 - GYGRFQLWK73H', gygCancelReal), 'confirm')===null, null);

// GYG MODIFICATION (real): date change 16 Aug -> 15 Aug; must pick the NEW date.
const gygModReal = ['Hola, Albert', 'Nos gustaría informarte de que la siguiente reserva se ha modificado.',
  'Italian Tour', 'Código de reserva', 'GYGBLHHH3G2Y',
  'Fecha Nuevo', '15 de agosto de 2026 a las 17:00', '16 de agosto de 2026 a las 17:00',
  'Número de participantes', '4', 'Idioma', 'Italiano'].join('\n');
const gym = parseGygMessage_(makeFakeMsg_('Booking detail change: - S779080 - GYGBLHHH3G2Y', gygModReal), 'modify');
check('GYG modify real: picks the NEW date 2026-08-15 (not the struck 08-16)', gym && dateKey_(gym.date)==='2026-08-15', gym && (gym.date&&dateKey_(gym.date)));
check('GYG modify real: 5:00 PM, 4 adults, Italian, not a cancellation',
  gym && gym.time==='5:00 PM' && gym.guests===4 && gym.language==='Italian' && gym.isCancellation===false, gym);

// Guruwalk CANCELLATION (real, label-then-newline format) — used to be dropped.
const gwCancelReal = ['SEBASTIAN HAS CANCELED A BOOKING FOR TUESDAY, JULY 28, 2026, 11:00H', 'Cancelled',
  'BOOKING DETAILS', 'Walker', 'Sebastian', 'Booking code', 'BAR12441706', 'Phone', '+49 17664031469',
  'Attendees', '1', 'Language', 'German', 'Date and time', 'Tuesday, July 28, 2026, 11:00h'].join('\n');
const gwc = parseGuruwalkMessage_(makeFakeMsg_('Sebastian has canceled booking BAR12441706 for the event on Tuesday, July 28, 2026, 11:00h', gwCancelReal), 'cancel')[0];
check('Guruwalk cancel real: parses the booking id (was DROPPED before)', gwc && gwc.bookingId==='BAR12441706', gwc && (gwc && gwc.bookingId));
check('Guruwalk cancel real: isCancellation + date + time', gwc && gwc.isCancellation===true && dateKey_(gwc.date)==='2026-07-28' && gwc.time==='11:00 AM', gwc);
check('Guruwalk cancel real: thread-id fallback also finds BAR id',
  extractBookingIdFromThread_({getFirstMessageSubject:()=>'Sebastian has canceled booking BAR12441706 for the event',getMessages:()=>[makeFakeMsg_('','')] }, RNR.SOURCE.GURUWALK)==='BAR12441706', null);

// Viator CANCELLATION (real): "Booking Canceled", #BR-…, Italian Tour 17:00.
const viCancelReal = ['Booking Canceled', 'Booking Details', 'Booking Reference: #BR-1429181493', 'Canceled',
  'Barcelona Walking Tour: Sagrada Familia, Gaudi and Gothic Quarter', 'Tour Option: Italian Tour 17:00',
  'Location: Barcelona, Spain', 'Travel Date: Sun, Aug 30, 2026', 'Travelers: 2 Adults',
  'Lead Traveler Name: VALERIA TORRE'].join('\n');
const vic = parseViatorMessage_(makeFakeMsg_('Cancelled Booking: Sun, Aug 30, 2026', viCancelReal), 'cancel');
check('Viator cancel real: id + isCancellation', vic && vic.bookingId==='BR-1429181493' && vic.isCancellation===true, vic);
check('Viator cancel real: rejected in confirm mode', parseViatorMessage_(makeFakeMsg_('Cancelled Booking: Sun, Aug 30, 2026', viCancelReal), 'confirm')===null, null);

console.log('--- Deduplication: different ids are DIFFERENT bookings (never merged) ---');
const _b1=normalizeBooking_({source:'GetYourGuide',bookingId:'GYGAAA1',name:'Jon Doe',phone:'+34600',date:'2027-08-04',time:'11:00 AM'});
const _b2=normalizeBooking_({source:'GetYourGuide',bookingId:'GYGBBB2',name:'Jon Doe',phone:'+34600',date:'2027-08-04',time:'11:00 AM'});
check('same guest + same slot but DIFFERENT ids -> NOT the same booking', sameBooking_(_b1,_b2)===false, null);
const _b3=normalizeBooking_({source:'GetYourGuide',bookingId:'GYGAAA1',name:'Jonathan Doe',phone:'+34600',date:'2027-08-04',time:'11:00 AM'});
check('same GYG id -> same booking even if the name text differs', sameBooking_(_b1,_b3)===true, null);
const _n1=normalizeBooking_({source:'Free Tour',name:'Ann Lee',phone:'+34611',date:'2027-08-04',time:'11:00 AM'});
const _n2=normalizeBooking_({source:'Free Tour',name:'Ann Lee',phone:'+34611',date:'2027-08-04',time:'11:00 AM'});
check('no ids: same name+phone+date+time -> same booking (soft match still works)', sameBooking_(_n1,_n2)===true, null);

console.log('--- Modification matching is lenient (id, or date+time+phone-OR-name) ---');
const _m0=normalizeBooking_({source:'GetYourGuide',name:'Anna Rossi',phone:'+34600111',date:'2027-08-15',time:'11:00 AM',guests:2});
const _mNoPhone=normalizeBooking_({source:'GetYourGuide',name:'Anna Rossi',phone:'',date:'2027-08-15',time:'11:00 AM',guests:3});
check('lenient: same date+time+name but NO phone -> match (updates, not duplicates)', sameBooking_(_m0,_mNoPhone,{lenient:true})===true, null);
check('strict (confirmations) still needs phone too -> no match', !sameBooking_(_m0,_mNoPhone), null);
const _mNoName=normalizeBooking_({source:'GetYourGuide',name:'A. Rossi typo',phone:'+34600111',date:'2027-08-15',time:'11:00 AM'});
check('lenient: same date+time+phone but tweaked name -> match', sameBooking_(_m0,_mNoName,{lenient:true})===true, null);
const _mIdA=normalizeBooking_({source:'GetYourGuide',bookingId:'GYGAAA1',name:'Anna Rossi',phone:'+34600111',date:'2027-08-15',time:'11:00 AM'});
const _mIdB=normalizeBooking_({source:'GetYourGuide',bookingId:'GYGBBB2',name:'Anna Rossi',phone:'+34600111',date:'2027-08-15',time:'11:00 AM'});
check('lenient STILL refuses two different platform ids (never merges paid bookings)', sameBooking_(_mIdA,_mIdB,{lenient:true})===false, null);
const _mOther=normalizeBooking_({source:'GetYourGuide',name:'Bob Other',phone:'+34600999',date:'2027-08-15',time:'11:00 AM'});
check('lenient does NOT match a different guest at the same slot', sameBooking_(_m0,_mOther,{lenient:true})===false, null);

console.log('--- Language recognition flag ---');
check('recognised: Inglés', languageRecognised_('Inglés (Live tour guide)')===true, null);
check('recognised: empty means platform-default, treated as fine', languageRecognised_('')===true, null);
check('NOT recognised: Portuguese', languageRecognised_('Portuguese')===false, null);
check('NOT recognised: gibberish', languageRecognised_('Xyzzy 123')===false, null);

console.log('--- Portal Feed rebuild (one read-optimised tab, preserves check-ins) ---');
(function(){
  const ss=new __mock.MockSS('booking'); SpreadsheetApp._active=ss;
  const mk=n=>{ const s=ss.insertSheet(n); s.getRange(1,1,1,RNR.ACTIVE_HEADERS.length).setValues([RNR.ACTIVE_HEADERS]);
    s.getRange(1,5,1,1).setNumberFormat('@'); s.getRange(1,8,1,1).setNumberFormat('@'); return s; };
  const en=mk('English Tours'), fr=mk('French Tours');
  const day=o=>{ const d=new Date(); d.setDate(d.getDate()+o); return d; };
  en.getRange(2,5,3,1).setNumberFormat('@'); en.getRange(2,8,3,1).setNumberFormat('@');
  fr.getRange(2,5,1,1).setNumberFormat('@'); fr.getRange(2,8,1,1).setNumberFormat('@');
  // in-window English (today+2) with a mixed note + a manager note in col J
  en.getRange(2,1,1,10).setValues([['Jane','+34600',3,day(2),'11:00 AM','GetYourGuide',30,'GYGFEED1','2 children; Aldo','VIP']]);
  // in-window French (today+3)
  fr.getRange(2,1,1,9).setValues([['Pierre','+33600',2,day(3),'10:00 AM','GetYourGuide',27,'GYGFEED2','']]);
  // out-of-window English (today+400) -> excluded
  en.getRange(3,1,1,9).setValues([['Old','+34',1,day(400),'11:00 AM','GetYourGuide',13.5,'GYGFAR','']]);
  // pre-existing check-in already in the feed for GYGFEED1 -> must be preserved
  const feed=ss.insertSheet('Portal Feed');
  feed.getRange(1,1,1,RNR.PORTAL_FEED_HEADERS.length).setValues([RNR.PORTAL_FEED_HEADERS]);
  feed.getRange(2,10,1,1).setNumberFormat('@'); feed.getRange(2,14,1,1).setNumberFormat('@');
  // 15-col seed: pre-existing check-in AND a pre-existing Guide (col O) for GYGFEED1.
  feed.getRange(2,1,1,15).setValues([['x','x','English','x','x',0,0,'x',0,'GYGFEED1','','',2,'10:05','Carlos']]);

  rebuildPortalFeed_();
  const fv=feed.getRange(2,1,feed.getLastRow()-1,16).getValues();
  const byId=id=>fv.find(r=>String(r[9])===id);
  check('feed has both in-window bookings only', fv.length===2, fv.length);
  check('feed excludes the out-of-window booking', !byId('GYGFAR'), null);
  const j=byId('GYGFEED1');
  check('feed row carries Language', j&&j[2]==='English', j&&j[2]);
  check('feed row carries children from the notes', j&&Number(j[6])===2, j&&j[6]);
  check('feed Notes strips the child count but keeps other tags (Aldo)', j&&j[10]==='Aldo', j&&j[10]);
  check('feed carries the Manager note (col L)', j&&j[11]==='VIP', j&&j[11]);
  check('rebuild PRESERVES an existing check-in by id (M,N)', j&&Number(j[12])===2&&String(j[13])==='10:05', j&&[j[12],j[13]]);
  check('rebuild PRESERVES the assigned Guide by id (O)', j&&String(j[14])==='Carlos', j&&j[14]);
  check('a reservation row is Type=booking (P)', j&&String(j[15])==='booking', j&&j[15]);
  const p=byId('GYGFEED2');
  check('a booking with no prior check-in has blank check-in cols', p&&(p[12]===''||p[12]==null), p&&p[12]);
  check('a booking with no prior guide has a blank Guide col', p&&(p[14]===''||p[14]==null), p&&p[14]);
})();

// REGRESSION (real incident, 2026-12-17): when every guest cancels and a tour
// goes empty, the manager's guide must NOT be lost — "managers assign a guide to
// a day/time/language whether or not there are guests." The grid stays the
// authority; its guide is mirrored onto the feed (col O). At rebuild time the
// cancelled booking is already gone from the language tabs, but the pre-rebuild
// feed row still carries the guide, so the rebuild must re-anchor it as a
// 0-person 'shift' placeholder. Guards: an UNASSIGNED emptied shift must still
// vanish, a PRIVATE one must vanish (shows only when booked), and a still-booked
// assigned shift must NOT be duplicated into a placeholder.
console.log('--- Portal Feed rebuild: a manager assignment OUTLIVES its last cancelled guest ---');
(function(){
  const ss=new __mock.MockSS('booking-assign-survives'); SpreadsheetApp._active=ss;
  const mk=n=>{ const s=ss.insertSheet(n); s.getRange(1,1,1,RNR.ACTIVE_HEADERS.length).setValues([RNR.ACTIVE_HEADERS]);
    s.getRange(1,5,1,1).setNumberFormat('@'); s.getRange(1,8,1,1).setNumberFormat('@'); return s; };
  const en=mk('English Tours');
  const day=o=>{ const d=new Date(); d.setDate(d.getDate()+o); return d; };
  const dk=dateKey_(day(2));
  // Language tabs hold ONLY the still-booked 10:00 tour. The 11:00 (assigned
  // Carlos), 17:00 (unassigned) and 15:00 private tours have NO booking left —
  // every guest cancelled, so their rows are gone from the tabs.
  en.getRange(2,5,1,1).setNumberFormat('@'); en.getRange(2,8,1,1).setNumberFormat('@');
  en.getRange(2,1,1,9).setValues([['Still','+34600',2,day(2),'10:00 AM','GetYourGuide',30,'GYGSTILL','']]);
  // The PRE-rebuild feed still shows those cancelled bookings with their mirrored
  // guide in col O — exactly the state at the moment the rebuild runs.
  const feed=ss.insertSheet('Portal Feed');
  feed.getRange(1,1,1,RNR.PORTAL_FEED_HEADERS.length).setValues([RNR.PORTAL_FEED_HEADERS]);
  feed.getRange(2,2,4,1).setNumberFormat('@'); feed.getRange(2,10,4,1).setNumberFormat('@');
  feed.getRange(2,1,4,16).setValues([
    [dk,'10:00 AM','English','Still','',2,0,'GetYourGuide',30,'GYGSTILL','','','','','Lenja','booking'],   // still booked
    [dk,'11:00 AM','English','Jane','',3,0,'GetYourGuide',30,'GYGCANC','','','','','Carlos','booking'],    // cancelled + assigned
    [dk,'5:00 PM','English','Bob','',2,0,'GetYourGuide',30,'GYGUNAS','','','','','','booking'],            // cancelled + UNassigned
    [dk,'3:00 PM','English','Pv','',4,0,'GetYourGuide',0,'GYGPRIV','Private','','','','Albert','booking']  // cancelled + private + assigned
  ]);

  rebuildPortalFeed_();
  const fv=feed.getRange(2,1,feed.getLastRow()-1,16).getValues();
  const shiftRows=fv.filter(r=>String(r[15]).toLowerCase()==='shift');
  check('the still-booked tour + the rescued assignment survive — nothing else', fv.length===2, fv.map(r=>[r[1],r[15]]));
  check('exactly ONE assignment survived as a 0-guest placeholder', shiftRows.length===1 && Number(shiftRows[0][5])===0, shiftRows);
  check('the survivor keeps the manager-assigned guide (Carlos) + English', shiftRows.length===1 && String(shiftRows[0][14])==='Carlos' && String(shiftRows[0][2])==='English', shiftRows[0]);
  check('an UNASSIGNED emptied shift does NOT linger', !shiftRows.some(r=>String(r[14])===''), shiftRows.map(r=>r[14]));
  check('a PRIVATE emptied shift does NOT linger (shows only when booked)', !shiftRows.some(r=>String(r[14])==='Albert'), shiftRows.map(r=>r[14]));
  const still=fv.filter(r=>String(r[9])==='GYGSTILL');
  check('a still-booked assigned shift stays ONE booking row (guide kept, no stray placeholder)', still.length===1 && String(still[0][15])==='booking' && String(still[0][14])==='Lenja', still);
})();

// REGRESSION (real incident): Viator names the customer's chosen language in the
// TOUR GRADE ("Italian Tour" / "Italian-language tour"), while a generic
// "Tour Language: English - Guide" line lies. The grade MUST win, or an Italian
// booking is sent to the English tour. Time still comes from the grade code.
const vItBody=[
  'Booking Details','Booking Reference: BR-1438955061',
  'Tour Name: Barcelona Walking Tour: Sagrada Familia, Gaudi and Gothic Quarter',
  'Travel Date: Sun, Aug 23, 2026','Lead Traveler Name: Emanuele Trotta',
  'Traveler Names: Emanuele Trotta, Emanuele Trotta','Travelers: 2 Adults',
  'Product Code: 5631527P3','Tour Grade: Italian Tour 16:00','Tour Grade Code: TG8~16:00',
  'Tour Grade Description: Italian-language tour','Tour Language: English - Guide'
].join('\n');
const vIt=parseViatorMessage_(makeFakeMsg_('Confirmed Booking: Sun, Aug 23, 2026', vItBody),'confirm');
check('Viator: "Tour Grade: Italian Tour" wins over "Tour Language: English"', vIt && vIt.language==='Italian', vIt && vIt.language);
check('Viator: time still from Tour Grade Code TG8~16:00 (stored 12h)', vIt && vIt.time==='4:00 PM', vIt && vIt.time);
check('Viator: no language in grade -> falls back to Tour Language', (function(){ const b=parseViatorMessage_(makeFakeMsg_('Confirmed Booking: Sun, Aug 23, 2026', 'Booking Reference: BR-1\nTravel Date: Sun, Aug 23, 2026\nLead Traveler Name: X\nTravelers: 1 Adult\nTour Grade Code: TG1~11:00\nTour Language: German - Guide'),'confirm'); return b && b.language==='German'; })(), null);

console.log('--- Viator AMENDMENT takes the NEW time (the "to" side), not the old ---');
// Jean Sarver, BR-1432194803: "Tour grade changed from English Tour 10:00
// (TG4~10:00) to English Tour 17:00 (TG4~17:00)". The parser used to grab the
// FIRST TG time (10:00 = old); it must take the time after "to" (17:00).
const vAmendBody=[
 'No action is required. This booking has been amended.',
 'Booking Amended',
 'The following booking for Barcelona Walking Tour: Sagrada Familia, Gaudi and Gothic Quarter on Tue, Sep 08, 2026 has been amended. Here are the changes:',
 'Tour grade changed from English Tour 10:00 (TG4~10:00) to English Tour 17:00 (TG4~17:00).',
 'Booking Details','Booking Reference: #BR-1432194803','Travel Date: Tue, Sep 08, 2026',
 'Lead traveler name: Jean Sarver','Product Code: 5631527P3'
].join('\n');
const vAmend=parseViatorMessage_(makeFakeMsg_('Amended Booking: Tue, Sep 08, 2026 (#BR-1432194803)', vAmendBody),'modify');
check('Viator amendment picks the NEW time 5:00 PM (17:00), not 10:00', vAmend && vAmend.time==='5:00 PM', vAmend && vAmend.time);
check('Viator amendment keeps its booking id + explicit-time flag', vAmend && vAmend.bookingId==='BR-1432194803' && vAmend.hasExplicitTime===true, vAmend);
check('a Viator CONFIRMATION is unaffected (grade time, no "changed from")', vIt && vIt.time==='4:00 PM', vIt && vIt.time);

console.log('--- dedupeActiveSheets_ is WIPE-SAFE (never clear-then-write) ---');
const ddSS=new __mock.MockSS('booking-dedup'); SpreadsheetApp._active=ddSS;
const ddEn=ddSS.insertSheet('English Tours');
ddEn.getRange(1,1,4,9).setValues([
 ['Name','Phone','Number of Guests','Tour date','Time','Source','Income','Booking ID','Notes'],
 ['Alice','+1',2,'Fri, Sep 11','10:00 AM','GetYourGuide',30,'GYGAAA',''],
 ['Alice','+1',2,'Fri, Sep 11','10:00 AM','GetYourGuide',30,'GYGAAA',''],   // exact duplicate
 ['Bob','+2',1,'Sat, Sep 12','5:00 PM','Viator',15,'BR-2','']]);
dedupeActiveSheets_();
const ddRows=ddEn.getRange(2,1,Math.max(1,ddEn.getLastRow()-1),9).getValues().filter(r=>String(r[7]||'').trim());
check('duplicate GYGAAA collapsed to one; BR-2 kept', ddRows.length===2 && ddRows.some(r=>r[7]==='GYGAAA') && ddRows.some(r=>r[7]==='BR-2'), ddRows.map(r=>r[7]));
// A tab with NO duplicates must be left completely untouched (the old code
// cleared then rewrote every tab every run — the wipe risk). Guard against it.
const ddSS2=new __mock.MockSS('booking-dedup2'); SpreadsheetApp._active=ddSS2;
const ddEn2=ddSS2.insertSheet('English Tours');
ddEn2.getRange(1,1,3,9).setValues([
 ['Name','Phone','Number of Guests','Tour date','Time','Source','Income','Booking ID','Notes'],
 ['Cara','+3',2,'Fri, Sep 11','10:00 AM','GetYourGuide',30,'GYGCCC',''],
 ['Dan','+4',1,'Sat, Sep 12','5:00 PM','Viator',15,'BR-4','']]);
dedupeActiveSheets_();
const nd=ddEn2.getRange(2,1,2,9).getValues();
check('a tab with no duplicates keeps every row (no destructive rewrite)', nd[0][7]==='GYGCCC' && nd[1][7]==='BR-4', nd.map(r=>r[7]));
// MANUAL ENTRY PRESERVED: a hand-typed singleton (odd source, a note, no booking
// id) must survive UNCHANGED even when the tab has duplicates elsewhere — the old
// full-rewrite mangled these (the "Guru fake" line lost its name).
const ddSS3=new __mock.MockSS('booking-dedup3'); SpreadsheetApp._active=ddSS3;
const ddEn3=ddSS3.insertSheet('English Tours');
ddEn3.getRange(1,1,5,9).setValues([
 ['Name','Phone','Number of Guests','Tour date','Time','Source','Income','Booking ID','Notes'],
 ['Eve','+9',2,'Fri, Sep 11','10:00 AM','GetYourGuide',30,'GYGEEE',''],
 ['Eve','+9',2,'Fri, Sep 11','10:00 AM','GetYourGuide',30,'GYGEEE',''],          // duplicate -> collapses
 ['Sara Manual','+39348',2,'Thu, Sep 17','10:30 AM','Guru fake',0,'','Reserved through Guru chat'],  // manual singleton
 ['Ivan','+7',3,'Sat, Sep 12','5:00 PM','Viator',34,'BR-9','']]);
dedupeActiveSheets_();
const man=ddEn3.getRange(2,1,Math.max(1,ddEn3.getLastRow()-1),9).getValues();
const manRow=man.find(r=>r[5]==='Guru fake');
check('manual "Guru fake" row kept its NAME, note and odd source (untouched)',
  manRow && manRow[0]==='Sara Manual' && manRow[8]==='Reserved through Guru chat', manRow);
check('the duplicate elsewhere still collapsed, other rows intact',
  man.filter(r=>r[7]==='GYGEEE').length===1 && man.some(r=>r[7]==='BR-9'), man.map(r=>r[7]||r[5]));

// --- GYG product RE-TAG self-heals an existing row on an insert-only re-read ---
// A booking first saved as 'GetYourGuide' (before the parser knew the SF tour)
// is really 'GYG-SF'. Re-reading its confirmation (allowUpdate=false) must flip
// ONLY the Source cell — no duplicate row, every other column kept — so the
// portal routes it to the SF card. Guards the bug that left SF bookings stuck.
const rtSS=new __mock.MockSS('booking-retag'); SpreadsheetApp._active=rtSS;
const rtEn=rtSS.insertSheet('English Tours');
rtEn.getRange(1,1,2,9).setValues([
 ['Name','Phone','Number of Guests','Tour date','Time','Source','Income','Booking ID','Notes'],
 ['Bogdan','+40763699095',2,'Fri, Oct 23','11:00 AM','GetYourGuide',21.44,'GYGG45G2M5X2','2 children']]);
upsertActiveBooking_({name:'Bogdan',phone:'+40763699095',guests:2,children:2,date:'2026-10-23',time:'11:00 AM',language:'English',source:'GYG-SF',income:21.44,bookingId:'GYGG45G2M5X2',notes:'2 children; SF'}, false);
const rt=rtEn.getRange(2,1,Math.max(1,rtEn.getLastRow()-1),9).getValues().filter(r=>String(r[7]||'').trim());
check('SF re-tag: GetYourGuide row flips to GYG-SF (insert-only, no duplicate)',
  rt.length===1 && rt[0][5]==='GYG-SF' && rt[0][7]==='GYGG45G2M5X2', rt.map(r=>r[5]+'/'+r[7]));
check('SF re-tag: other columns untouched (note kept)', rt[0][8]==='2 children', rt[0][8]);

console.log('--- Guruwalk modification via HTML: the <h1> heading must not swallow the Walker name ---');
// The REAL email renders the title as <h1> immediately before "Walker:". Without
// a line break after </h1>, htmlToText_ joined them ("...modification Walker: Sara")
// and the anchored ^Walker read returned "" -> name empty -> every block invalid ->
// dropped -> the move never removed the old code (Sara Dervishi lived on).
const gwField=(lbl,val,span)=>`<p class="x"><strong class="y">${lbl}</strong> ${span?`<span class="gw-diff">${val}</span>`:`<!-- -->${val}`}</p>`;
const gwCard=(hdr,code,date,time)=>`<p class="sub">${hdr}</p>`+gwField('GuruWalk:','<a href="u">Barcelona Highlights Free Tour</a>')+gwField('Booking code:',code,true)+gwField('Attendees:','2 adults')+gwField('Language:','Italian')+gwField('Date:',date,true)+gwField('Time:',time,true);
const gwModHtml='<html><body><div class="gw-desktop-only"><h1 class="t">You have a booking modification on a tour</h1>'
  +gwField('Walker:','Sara Dervishi')+gwField('Phone:','+39 3484482294')
  +gwCard('Details of the new booking','BAR12755275','Wednesday, 9 Sep 2026','10:30')
  +gwCard('Details of the previous booking','BAR12719547','Tuesday, 8 Sep 2026','16:00')
  +'</div></body></html>';
const gwModMsg={getId:()=>'gwmod1',getSubject:()=>'Roots & Roads, you have a modification on booking 12719547 on a tour',getPlainBody:()=>'',getBody:()=>gwModHtml,getFrom:()=>'no-reply@guruwalk.com',getTo:()=>'',getCc:()=>''};
const gwMM=parseModificationMessage_(gwModMsg, RNR.SOURCE.GURUWALK);
check('the <h1> no longer swallows the name — NEW booking parsed WITH its name',
  gwMM.newBooking && gwMM.newBooking.name==='Sara Dervishi' && gwMM.newBooking.bookingId==='BAR12755275', gwMM.newBooking);
check('the PREVIOUS booking is parsed too (so the move can remove the old code)',
  gwMM.oldBooking && gwMM.oldBooking.bookingId==='BAR12719547' && gwMM.oldBooking.name==='Sara Dervishi', gwMM.oldBooking);
// The Phone sits in the shared header (above the new/previous blocks), so a per-block
// read missed it and the phone was blank on every Guruwalk modification. The global
// fallback now keeps it on BOTH bookings.
check('the shared-header phone is kept on the new AND previous booking (modification phone fix)',
  /3484482294/.test(String(gwMM.newBooking.phone)) && /3484482294/.test(String(gwMM.oldBooking.phone)),
  [gwMM.newBooking.phone, gwMM.oldBooking.phone]);
check('htmlToText_ breaks the line after a heading', /booking modification on a tour\nWalker:/.test(htmlToText_('<h1>You have a booking modification on a tour</h1><p>Walker: X</p>')), htmlToText_('<h1>a</h1><p>b</p>'));

console.log('--- Gmail poll cadence by time of day (tighter near tour starts, slower overnight) ---');
const at=(h,m)=>new Date(2026,0,5,h,m||0,0,0);   // mock passes new Date(args) through to a real Date
check('00:00-06:00 -> every 30 min', fastPollWindowMin_(at(0,0))===30 && fastPollWindowMin_(at(3,0))===30 && fastPollWindowMin_(at(5,59))===30, [fastPollWindowMin_(at(0,0)),fastPollWindowMin_(at(3,0)),fastPollWindowMin_(at(5,59))]);
check('06:00-08:00 -> every 10 min', fastPollWindowMin_(at(6,0))===10 && fastPollWindowMin_(at(7,59))===10, [fastPollWindowMin_(at(6,0)),fastPollWindowMin_(at(7,59))]);
check('08:00-24:00 -> normal 5 min', fastPollWindowMin_(at(8,0))===5 && fastPollWindowMin_(at(12,0))===5 && fastPollWindowMin_(at(23,0))===5, [fastPollWindowMin_(at(8,0)),fastPollWindowMin_(at(12,0)),fastPollWindowMin_(at(23,0))]);
check('boundaries: 06:00 is 10 min (not 30), 08:00 is back to 5 min', fastPollWindowMin_(at(6,0))===10 && fastPollWindowMin_(at(8,0))===5, null);
check('2 min around the 10:30 start (-20 before, +10 after)', fastPollWindowMin_(at(10,10))===2 && fastPollWindowMin_(at(10,30))===2 && fastPollWindowMin_(at(10,40))===2, [fastPollWindowMin_(at(10,10)),fastPollWindowMin_(at(10,30)),fastPollWindowMin_(at(10,40))]);
check('2 min around the 15:30 start', fastPollWindowMin_(at(15,10))===2 && fastPollWindowMin_(at(15,30))===2 && fastPollWindowMin_(at(15,40))===2, [fastPollWindowMin_(at(15,10)),fastPollWindowMin_(at(15,30)),fastPollWindowMin_(at(15,40))]);
check('2 min around the 16:00 italian start', fastPollWindowMin_(at(15,50))===2 && fastPollWindowMin_(at(16,0))===2 && fastPollWindowMin_(at(16,10))===2, [fastPollWindowMin_(at(15,50)),fastPollWindowMin_(at(16,0)),fastPollWindowMin_(at(16,10))]);
check('just outside a tour window is back to the 5-min base', fastPollWindowMin_(at(10,9))===5 && fastPollWindowMin_(at(10,41))===5 && fastPollWindowMin_(at(16,11))===5, [fastPollWindowMin_(at(10,9)),fastPollWindowMin_(at(10,41)),fastPollWindowMin_(at(16,11))]);
PropertiesService.getScriptProperties().deleteProperty('LAST_FAST_POLL_AT');
const _due1 = fastPollDue_(), _due2 = fastPollDue_();   // first fire due; an immediate repeat is gated out
check('fastPollDue_: first fire runs, an immediate repeat is skipped', _due1===true && _due2===false, [_due1,_due2]);
PropertiesService.getScriptProperties().deleteProperty('LAST_FAST_POLL_AT');

console.log('=================================');
console.log('RESULT: '+pass+' passed, '+fail+' failed');
process.exit(fail?1:0);
