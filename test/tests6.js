/* ===== Italian + French support: control side (guides, eligibility, moves) ===== */
let pass=0, fail=0;
const check=(l,c,g)=>{ if(c){pass++;console.log('PASS  '+l);} else{fail++;console.log('FAIL  '+l+'  (got: '+JSON.stringify(g)+')');} };
const day=(o)=>{const d=new Date();d.setDate(d.getDate()+o);d.setHours(12,0,0,0);return d;};
const key=(d)=>Utilities.formatDate(d,null,'yyyy-MM-dd');

const control=new __mock.MockSS('control'); SpreadsheetApp._active=control;
const booking=new __mock.MockSS('booking');
__mock.SS_BY_ID['1rGCfe138BeRXrcyvx6H-9y7IGg-BTCi_-N1-AEM0BCw']=booking;

/* Guides tab: language columns in a DELIBERATELY non-standard order (French
   before Italian, Italian last) to prove readGuides_ resolves BY HEADER NAME. */
const guides=control.insertSheet('Guides');
guides.getRange(1,1,6,11).setValues([
 ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Manager','Email','Password'],
 ['Albert', true,1,true, false,false,false,false,true, 'a@x.com','pw'],
 ['Giulia', true,1,false,false,false,false,true, false,'g@x.com','pw'],   // Italian only
 ['Pierre', true,1,false,false,false,true, false,false,'p@x.com','pw'],   // French only
 ['Sofia',  true,2,false,false,true, false,true, false,'s@x.com','pw'],   // Spanish + Italian
 ['Hans',   true,2,true, true, false,false,false,false,'h@x.com','pw']]);

console.log('--- Guide recognition (Italian / French) ---');
const gs=readGuides_(control);
const g=n=>gs.find(x=>x.name===n);
check('Italian guide recognized (Giulia)', g('Giulia').languages.Italian===true, g('Giulia').languages);
check('French guide recognized (Pierre)', g('Pierre').languages.French===true, g('Pierre').languages);
check('multi-language guide (Sofia: Spanish+Italian)', g('Sofia').languages.Spanish===true && g('Sofia').languages.Italian===true, g('Sofia').languages);
check('NO silent fallback: English-only guide is not Italian/French', g('Albert').languages.Italian===false && g('Albert').languages.French===false, g('Albert').languages);
check('regression: English/German still read correctly', g('Hans').languages.English===true && g('Hans').languages.German===true, g('Hans').languages);
check('Italian guide does NOT also speak English (no fallback)', g('Giulia').languages.English===false, g('Giulia').languages);

console.log('--- Eligibility: Italian / French, no cross-language fallback ---');
const d3=key(day(3));
const gbl={English:['Albert','Hans'],Spanish:['Sofia'],Italian:['Giulia','Sofia'],French:['Pierre']};
const eligIt=eligibleGuidesForShift_({dateKey:d3,minutes:11*60,language:'Italian',private:false},gbl);
check('Italian 11:00 eligible = Italian speakers only', eligIt.slice().sort().join()==='Giulia,Sofia', eligIt);
check('English-only guide NOT eligible for Italian shift', eligIt.indexOf('Albert')===-1, eligIt);
const eligFr=eligibleGuidesForShift_({dateKey:d3,minutes:17*60,language:'French',private:false},gbl);
check('French 17:00 eligible = Pierre', eligFr.join()==='Pierre', eligFr);
check('non-French guide NOT eligible for French shift', eligFr.indexOf('Giulia')===-1, eligFr);
const eligEn=eligibleGuidesForShift_({dateKey:d3,minutes:11*60,language:'English',private:false},gbl);
check('regression: English 11:00 eligible = Albert,Hans', eligEn.slice().sort().join()==='Albert,Hans', eligEn);

console.log('--- Booking routing: move into Italian / French Tours ---');
const it=booking.insertSheet('Italian Tours');
it.getRange(1,1,1,9).setValues([['Name','Phone','Number of Guests','Tour date','Time','Source','Income','Booking ID','Notes']]);
const fr=booking.insertSheet('French Tours');
fr.getRange(1,1,1,9).setValues([['Name','Phone','Number of Guests','Tour date','Time','Source','Income','Booking ID','Notes']]);
const en=booking.insertSheet('English Tours');
en.getRange(1,1,2,9).setValues([
 ['Name','Phone','Number of Guests','Tour date','Time','Source','Income','Booking ID','Notes'],
 ['Marco Rossi','+39',2,d3,'11:00 AM','GetYourGuide',40,'GYGIT1','']]);
const mvIt=moveBookingRowBetweenTabs_('GYGIT1','English','Italian');
check('move to Italian ok', mvIt.ok===true && mvIt.moved===true, mvIt);
check('row now in Italian Tours', it.getLastRow()===2 && String(it.getRange(2,8).getValue())==='GYGIT1', it.getRange(2,1,1,9).getValues());
en.getRange(2,1,1,9).setValues([['Pierre Dupont','+33',3,d3,'5:00 PM','Viator',70,'BRFR1','']]);
const mvFr=moveBookingRowBetweenTabs_('BRFR1','English','French');
check('move to French ok', mvFr.ok===true && mvFr.moved===true, mvFr);
check('row now in French Tours', fr.getLastRow()===2 && String(fr.getRange(2,8).getValue())==='BRFR1', fr.getRange(2,1,1,9).getValues());

console.log('--- Manager move to another TIME (same day); creates the slot; format-safe ---');
const _tRow = en.getLastRow()+1;
en.getRange(_tRow,1,1,9).setValues([['Anna Smith','+1',2,d3,'11:00 AM','Website',0,'TMV1','']]);
const mvT = moveBookingTimeInTab_('TMV1','English', normTime24_('5:00 PM'));   // 17:00
check('move time ok, reports the 12h target', mvT.ok===true && mvT.moved===true && mvT.to==='5:00 PM', mvT);
check('Time cell rewritten to 5:00 PM (stored as 12h, like the feed)', String(en.getRange(_tRow,5).getValue())==='5:00 PM', en.getRange(_tRow,5).getValue());
const mvSame = moveBookingTimeInTab_('TMV1','English','17:00');
check('moving to the same time is a no-op (no accidental churn)', mvSame.ok===true && mvSame.moved===false, mvSame);
const mvNew = moveBookingTimeInTab_('TMV1','English', normTime24_('12:30 PM'));  // a brand-new slot
check('a typed new time (12:30 PM) normalizes and stores', mvNew.moved===true && String(en.getRange(_tRow,5).getValue())==='12:30 PM', mvNew);
const mvMiss = moveBookingTimeInTab_('NOPE','English','10:00');
check('an unknown booking id is rejected, never silently moved', mvMiss.ok===false, mvMiss);

console.log('--- Move shows on the NEXT poll: the Portal Feed row updates now, not in 5 min ---');
const feed = booking.insertSheet('Portal Feed');
feed.getRange(1,1,1,16).setValues([['Date','Time','Language','Name','Phone','Adults','Children','Source','Income','Booking ID','Notes','Manager note','Checked-in','Check-in time','Guide','Type']]);
feed.getRange(2,1,1,16).setValues([[d3,'4:30 PM','English','Anna Smith','+1',2,0,'Website',0,'TMV1','','','','','Albert','booking']]);
const wf = writeFeedTime_('TMV1','5:00 PM');
check('the feed Time cell is updated immediately (col B)', wf===true && String(feed.getRange(2,2).getValue())==='5:00 PM', feed.getRange(2,2).getValue());
const wl = writeFeedLanguage_('TMV1','Spanish');
check('the feed Language cell can be updated the same way (col C)', wl===true && String(feed.getRange(2,3).getValue())==='Spanish', feed.getRange(2,3).getValue());
check('a booking not in the feed is a safe no-op, not an error', writeFeedTime_('GHOST','9:00 AM')===false, null);

console.log('--- Live orphan surfacing: bookings show even without a grid slot ---');
const tomorrow=Utilities.formatDate(day(1),null,'yyyy-MM-dd');
let sched=[];
const bbk={};
bbk[shiftKey_(tomorrow,660,'Italian')]=[{name:'Testy',guests:1,note:'Test'}];      // Italian, no grid
bbk[shiftKey_(tomorrow,16*60+30,'English')]=[{name:'Polina guest',guests:2,note:''}]; // English 16:30 orphan
appendOrphanBookingShifts_(sched,bbk);
const itLive=sched.find(s=>s.language==='Italian'&&s.minutes===660);
check('Italian orphan surfaced as a live shift', !!itLive && itLive.status==='Not assigned', sched);
check('surfaced Italian shift has correct time/label', itLive&&itLive.time==='11:00'&&itLive.timeLabel==='11:00 AM', itLive);
check('English orphan surfaced too (regression)', sched.some(s=>s.language==='English'&&s.minutes===16*60+30), sched);
// No duplicate when the grid already has the shift.
let sched2=[{dateKey:tomorrow,minutes:660,language:'Italian',time:'11:00',private:false,assigned:['Giulia'],status:'OK'}];
appendOrphanBookingShifts_(sched2,bbk);
check('no duplicate when grid already has that shift', sched2.filter(s=>s.language==='Italian'&&s.minutes===660).length===1, sched2);
// Past bookings are not surfaced.
const longAgo=Utilities.formatDate(day(-5),null,'yyyy-MM-dd');
let sched3=[]; const bbk3={}; bbk3[shiftKey_(longAgo,660,'Italian')]=[{name:'x',guests:1,note:''}];
appendOrphanBookingShifts_(sched3,bbk3);
check('past booking not surfaced', sched3.length===0, sched3);

// Ordering: a surfaced 11:00 orphan must sort ABOVE an existing 17:00 grid shift
// (same comparator apiTours_ applies after appending).
const byTime=(a,b)=>(a.dateKey<b.dateKey?-1:a.dateKey>b.dateKey?1:0)||(a.minutes-b.minutes)||
  String(a.language).localeCompare(String(b.language));
let sched4=[
  {dateKey:tomorrow,minutes:17*60,language:'English',time:'17:00',private:false,assigned:['Carlos'],status:'OK'},
  {dateKey:tomorrow,minutes:17*60,language:'German',time:'17:00',private:false,assigned:[],status:'Not assigned'}];
const bbk4={};
bbk4[shiftKey_(tomorrow,660,'Italian')]=[{name:'Testy',guests:1,note:'Test'}];
bbk4[shiftKey_(tomorrow,660,'French')]=[{name:'Fr guest',guests:1,note:''}];
appendOrphanBookingShifts_(sched4,bbk4);
sched4.sort(byTime);
check('surfaced orphans carry minutes (sort key)', sched4.every(s=>Number.isFinite(s.minutes)), sched4.map(s=>s.minutes));
check('11:00 IT/FR sort ABOVE 17:00 EN/DE', sched4.map(s=>s.language).join(',')==='French,Italian,English,German', sched4.map(s=>s.timeLabel+' '+s.language));

console.log('--- Guide visibility: assigned + takeable unassigned only ---');
const giulia={name:'Giulia',languages:{English:false,German:false,Spanish:false,French:false,Italian:true}};
const mineG=[{dateKey:tomorrow,minutes:11*60,language:'Italian',assigned:['Giulia']}];
const pool=[
  {dateKey:tomorrow,minutes:11*60,language:'Italian',assigned:['Giulia'],status:'OK'},      // mine
  {dateKey:tomorrow,minutes:17*60,language:'English',assigned:['Carlos'],status:'OK'},      // assigned, other lang
  {dateKey:tomorrow,minutes:17*60,language:'Italian',assigned:[],status:'Not assigned'},    // open, my lang, no clash
  {dateKey:tomorrow,minutes:12*60,language:'Italian',assigned:[],status:'Not assigned'},    // open, my lang, CLASHES (1h)
  {dateKey:tomorrow,minutes:17*60,language:'German',assigned:[],status:'Not assigned'}];    // open, not my lang
const seenG=visibleShiftsForGuide_(pool,mineG,giulia,false);
check('guide sees assigned tours (any language)', seenG.filter(s=>s.assigned.length).length===2, seenG);
check('guide sees open tour in THEIR language with no clash',
  seenG.some(s=>s.language==='Italian'&&s.minutes===17*60&&!s.assigned.length), seenG);
check('guide does NOT see open tour clashing with their own shift',
  !seenG.some(s=>s.minutes===12*60), seenG.map(s=>s.minutes));
check('guide does NOT see open tour in a language they do not run',
  !seenG.some(s=>s.language==='German'), seenG.map(s=>s.language));
check('manager sees everything unfiltered', visibleShiftsForGuide_(pool,mineG,giulia,true).length===pool.length, null);

console.log('--- Availability grid: times stay TEXT (no 12/30/1899) ---');
const gss=new __mock.MockSS('guides'); __mock.SS_BY_ID['GUIDEFILE']=gss;
const wk=gss.insertSheet('Week 99');
const monday=day(1);
const rules=[{day:fullDayName_(monday),time:'10:00',language:'English',guidesNeeded:1,activeFrom:null,activeUntil:null},
             {day:fullDayName_(monday),time:'17:00',language:'Italian',guidesNeeded:1,activeFrom:null,activeUntil:null}];
const weekDates=[{dateKey:key(monday),dateObj:monday,dayName:fullDayName_(monday),shortLabel:shortDateLabel_(monday)}];
rebuildAvailabilityWeekSheet_(wk,weekDates,rules,['Giulia'],{});
const hdr=wk.getRange(4,2,1,2).getValues()[0];
check('time header written as text "10:00" (not a Date)', hdr[0]==='10:00' && !(hdr[0] instanceof Date), hdr);
check('second time header text too', hdr[1]==='17:00' && !(hdr[1] instanceof Date), hdr);

console.log('--- Availability is IDENTICAL week to week (no vanishing 10:00) ---');
// Private slots are now real Weekly_Schedule "Private" rows (Guides needed 0),
// so — with no date window — they render every week like any other rule.
const allRules=[{day:'Monday',time:'11:00',language:'English',guidesNeeded:1,activeFrom:null,activeUntil:null},
                {day:'Monday',time:'10:00',language:'Private',guidesNeeded:0,activeFrom:null,activeUntil:null},
                {day:'Monday',time:'17:00',language:'Private',guidesNeeded:0,activeFrom:null,activeUntil:null}];
const mkWeek=(name,mondayOffset)=>{
  const d=day(mondayOffset); const sh=gss.insertSheet(name);
  rebuildAvailabilityWeekSheet_(sh,[{dateKey:key(d),dateObj:d,dayName:'Monday',shortLabel:shortDateLabel_(d)}],
    allRules,['Giulia'],{});
  return sh.getRange(4,2,1,sh.getLastColumn()-1).getValues()[0].filter(String);
};
const wA=mkWeek('Week A',7), wB=mkWeek('Week B',14), wC=mkWeek('Week C',21);
check('Monday offers 10:00 (private slot) in week A', wA.indexOf('10:00')!==-1, wA);
check('Monday offers 10:00 in week B TOO (was disappearing)', wB.indexOf('10:00')!==-1, wB);
check('Monday offers 10:00 in week C as well', wC.indexOf('10:00')!==-1, wC);
check('same weekday = identical columns across all three weeks',
  wA.join()===wB.join() && wB.join()===wC.join(), {wA,wB,wC});
check('private slots present from Weekly_Schedule "Private" rows',
  wA.indexOf('10:00')!==-1 && wA.indexOf('17:00')!==-1, wA);

console.log('--- Ledger: free-tour commission is per-person, per-platform ---');
const rates={paid:10, free:6, privatePay:75,
  freeCommissions:{guruwalk:4.7, 'free tour':2, website:0, '':0}, paidSources:['Viator','GetYourGuide','Airbnb']};
PORTAL._paidSources=rates.paidSources;
const gw=computeMoney_('Guruwalk',4,false,0,rates);
check('Guruwalk free: guide owes 6x4=24', gw.theyOwe===24, gw);
check('Guruwalk free: R&R makes (6-4.7)x4 = 5.2 (was 19.3)', Math.abs(gw.rrMakes-5.2)<0.001, gw.rrMakes);
const ft=computeMoney_('Free Tour',3,false,0,rates);
check('Free Tour commission 2/person: R&R makes (6-2)x3=12', Math.abs(ft.rrMakes-12)<0.001, ft.rrMakes);

// Our TWO Freetour.com accounts: guide owes 6/pax (like Guruwalk); the platform
// takes 2.5 (#1 "Free Tour") vs 3.5 (#2 "Free-Tour"); R&R keeps the difference.
const ftRates={paid:10, free:6, privatePay:75,
  freeCommissions:{guruwalk:4.7, 'free tour':2.5, 'free-tour':3.5, website:0, '':0},
  paidSources:['Viator','GetYourGuide','Airbnb']};
PORTAL._paidSources=ftRates.paidSources;
const ft1m=computeMoney_('Free Tour',4,false,0,ftRates);
check('FreeTour #1: guide owes 6x4=24, platform 2.5 -> R&R keeps (6-2.5)x4=14', ft1m.theyOwe===24 && Math.abs(ft1m.rrMakes-14)<0.001 && ft1m.type==='Free', ft1m);
const ft2m=computeMoney_('Free-Tour',4,false,0,ftRates);
check('FreeTour #2: guide owes 6x4=24, platform 3.5 -> R&R keeps (6-3.5)x4=10', ft2m.theyOwe===24 && Math.abs(ft2m.rrMakes-10)<0.001 && ft2m.type==='Free', ft2m);
check('FreeTour #2 is NOT accidentally matched to the "free tour" (space) commission key', ft2m.rrMakes!==ft1m.rrMakes, {a:ft1m.rrMakes,b:ft2m.rrMakes});
// No-show: guide owes only for who checked in; both accounts scale per person.
const ft2ns=computeMoney_('Free-Tour',1,false,0,ftRates);
check('FreeTour #2 no-show: only the 1 who came is billed (theyOwe 6, R&R 2.5)', ft2ns.theyOwe===6 && Math.abs(ft2ns.rrMakes-2.5)<0.001, ft2ns);
PORTAL._paidSources=rates.paidSources;   // restore
const web=computeMoney_('Website',2,false,0,rates);
check('Website 0 commission: R&R makes 6x2=12', Math.abs(web.rrMakes-12)<0.001, web.rrMakes);
const gyg=computeMoney_('GetYourGuide',2,false,27,rates);
check('Paid tour unchanged: R&R makes income-weOwe = 27-20 = 7', Math.abs(gyg.rrMakes-7)<0.001, gyg);

// The GYG 3-in-1 (source "GYG") is a NORMAL paid tour: SAME 10/pax guide rate and
// SAME 25% commission as GetYourGuide (income is already net), NOT the SF-ext rate.
PORTAL._paidSources=['Viator','GetYourGuide','GYG','GYG-SF','Viator-SF','Airbnb'];
const g3=computeMoney_('GYG',2,false,27,rates);
check('GYG 3-in-1: paid exactly like GetYourGuide (weOwe 20, R&R 7, type Paid)',
  g3.weOwe===20 && Math.abs(g3.rrMakes-7)<0.001 && g3.type==='Paid', g3);
check('GYG 3-in-1: identical money to GetYourGuide for the same slot',
  g3.weOwe===gyg.weOwe && g3.rrMakes===gyg.rrMakes && g3.type===gyg.type, {g3, gyg});
check('GYG 3-in-1: NOT charged the SF-exterior 3/pax rate', g3.weOwe!==6, g3);
// No-show: booked 2, only 1 checked in -> guide paid for the 1 who came; R&R keeps
// the full prepaid net (GYG already paid us regardless of the no-show).
const g3ns=computeMoney_('GYG',1,false,27,rates);
check('GYG 3-in-1 no-show: guide paid 10 for the 1 present, R&R keeps 27-10=17',
  g3ns.weOwe===10 && Math.abs(g3ns.rrMakes-17)<0.001, g3ns);
PORTAL._paidSources=rates.paidSources;   // restore for the tests below

console.log('--- Ledger: SF exterior tour pays its own per-PLATFORM guide rate ---');
// Guest pays 8€ gross; the platform commission is already taken out, so `income`
// is NET (GYG keeps 25% -> 6€/pax net). Guide gets its per-platform rate; R&R
// keeps net - guide. Viator's payout may differ, so it has its own rate.
const sfRates={paid:10, free:6, privatePay:75,
  sfPay:{'GYG-SF':3, 'Viator-SF':4},
  freeCommissions:{website:0,'':0}, paidSources:['Viator','GetYourGuide','GYG','GYG-SF','Viator-SF','Airbnb']};
PORTAL._paidSources=sfRates.paidSources;
const sfm=computeMoney_('GYG-SF',4,false,24,sfRates);   // 4 pax x 6€ net = 24€ net income
check('GYG-SF: guide gets 3/pax -> weOwe 12', sfm.weOwe===12, sfm);
check('GYG-SF: ledger type is "SF Exterior"', sfm.type==='SF Exterior', sfm);
check('GYG-SF: R&R keeps net income - guide pay (24-12=12)', Math.abs(sfm.rrMakes-12)<0.001, sfm);
check('GYG-SF: guide owes nothing (not a free tour)', sfm.theyOwe===0, sfm);
check('GYG-SF: NOT paid at the standard 10/pax rate', sfm.weOwe!==40, sfm);
const vsf=computeMoney_('Viator-SF',2,false,12,sfRates);   // Viator's own net + own guide rate
check('Viator-SF uses its OWN rate (4/pax), independent of GYG-SF', vsf.weOwe===8, vsf);
check('Viator-SF: R&R keeps net - guide (12-8=4)', Math.abs(vsf.rrMakes-4)<0.001, vsf);

console.log('--- Assignment always works: grid grows (tab/column/row created) ---');
const ac=new __mock.MockSS('control-assign'); SpreadsheetApp._active=ac;
const d1=key(day(2));
let res=writeAssignmentToGrid_('Italian',d1,'10:00',false,1,'Giulia');   // no Schedule_Italian yet
check('assign to a brand-new language/slot succeeds', res.ok===true && res.assigned==='Giulia', res);
check('Schedule_Italian tab was created', !!ac.getSheetByName('Schedule_Italian'), null);
let res2=writeAssignmentToGrid_('Italian',d1,'17:00',false,1,'Marco');   // new time column, same date
check('assigning a new TIME adds a column, still ok', res2.ok===true, res2);
const itSched=readSchedule_().filter(s=>s.language==='Italian');
check('both created slots read back from the grid', itSched.length===2 &&
  itSched.some(s=>s.time==='10:00'&&s.assigned.join()==='Giulia') &&
  itSched.some(s=>s.time==='17:00'&&s.assigned.join()==='Marco'), itSched);

console.log('--- Year resolver: a Jul row in an Aug-titled grid must NOT jump to next year ---');
const augAnchor=gridAnchor_('Italian schedule (2026-08-07 to 2026-08-07)');
check('Jul 31 in an Aug-titled grid -> 2026-07-31 (was 2027, the sticking bug)',
  gridLabelToKey_('Fri Jul 31',augAnchor)==='2026-07-31', gridLabelToKey_('Fri Jul 31',augAnchor));
check('Aug 7 in the same grid -> 2026-08-07', gridLabelToKey_('Fri Aug 7',augAnchor)==='2026-08-07', null);
const decAnchor=gridAnchor_('English schedule (2026-12-28 to 2027-01-05)');
check('Jan 3 across a Dec->Jan boundary -> 2027-01-03', gridLabelToKey_('Sat Jan 3',decAnchor)==='2027-01-03', gridLabelToKey_('Sat Jan 3',decAnchor));
check('Dec 30 across the same boundary -> 2026-12-30', gridLabelToKey_('Wed Dec 30',decAnchor)==='2026-12-30', null);

console.log('--- Assignment STICKS + no duplicate rows + chronological order ---');
const gc=new __mock.MockSS('control-grid'); SpreadsheetApp._active=gc;
const fmtLabel=k=>Utilities.formatDate(new Date(k+'T12:00:00'),Session.getScriptTimeZone(),'EEE MMM d');
const gA=key(day(3)), gB=key(day(10));   // gA earlier than gB, both upcoming
// Seed a messy grid like production: title anchored to the LATER date, a 17:00
// column and only the later row — exactly the shape that made assigns append.
const gsh=gc.insertSheet('Schedule_Italian');
gsh.getRange(1,1).setValue('Italian schedule ('+gB+' to '+gB+')');
gsh.getRange(2,1,1,2).setValues([['Date','17:00']]);
gsh.getRange(3,1).setValue(fmtLabel(gB));
const GA1=writeAssignmentToGrid_('Italian',gA,'10:00',false,1,'Miguel');
check('assigning the earlier date returns Miguel', GA1.assigned==='Miguel', GA1);
let gv=gsh.getDataRange().getDisplayValues();
const gh1=parseGridTimeHeader_(gv[1][1]), gh2=parseGridTimeHeader_(gv[1][2]);
check('new 10:00 column is inserted BEFORE 17:00 (chronological)',
  !!gh1&&!!gh2&&gh1.time==='10:00'&&gh2.time==='17:00', gv[1]);
check('earlier date row is inserted BEFORE the later one', gv[2][0]===fmtLabel(gA)&&gv[3][0]===fmtLabel(gB), [gv[2][0],gv[3][0]]);
check('Miguel is written into the earlier date / 10:00 cell', gv[2][1]==='Miguel', gv[2][1]);
// Re-assign the SAME shift: must update in place, never add a second row.
writeAssignmentToGrid_('Italian',gA,'10:00',false,1,'Miguel');
gv=gsh.getDataRange().getDisplayValues();
check('re-assigning the same shift does NOT create a duplicate row',
  gv.filter((r,i)=>i>=2 && r[0]===fmtLabel(gA)).length===1, gv.map(r=>r[0]));
// The portal must read it back at the correct date, assigned to Miguel.
const gp=readSchedule_().filter(s=>s.language==='Italian'&&s.dateKey===gA&&s.time==='10:00');
check('portal reads the assignment at the RIGHT date, assigned to Miguel',
  gp.length===1 && gp[0].assigned.indexOf('Miguel')!==-1, gp);
check('the title self-healed to span the real date range',
  /\(\d{4}-\d{2}-\d{2} to \d{4}-\d{2}-\d{2}\)/.test(String(gsh.getRange(1,1).getDisplayValue())), gsh.getRange(1,1).getDisplayValue());
// Re-assigning a DIFFERENT guide (Albert -> Carlos) must reflect immediately on
// the very next read, on the same row, with no trace of the old guide.
writeAssignmentToGrid_('Italian',gA,'10:00',false,1,'Albert');
let gpA=readSchedule_().filter(s=>s.language==='Italian'&&s.dateKey===gA&&s.time==='10:00');
check('after assigning Albert, the shift reads back as Albert', gpA.length===1 && gpA[0].assigned.join()==='Albert', gpA);
writeAssignmentToGrid_('Italian',gA,'10:00',false,1,'Carlos');
let gpC=readSchedule_().filter(s=>s.language==='Italian'&&s.dateKey===gA&&s.time==='10:00');
check('reassign Albert->Carlos reflects on the NEXT read (no delay)', gpC.length===1 && gpC[0].assigned.join()==='Carlos', gpC);
check('the old guide Albert is gone (not merged/duplicated)', gpC[0].assigned.indexOf('Albert')===-1, gpC[0].assigned);
gv=gsh.getDataRange().getDisplayValues();
check('still a SINGLE grid row for the reassigned shift', gv.filter((r,i)=>i>=2 && r[0]===fmtLabel(gA)).length===1, gv.map(r=>r[0]));

console.log('--- Portal keeps a tour until the evening of its day ---');
check('same-day morning tour is NOT over', shiftIsOver_(key(new Date()),10*60)===false, null);
check('a tour on a past day IS over', shiftIsOver_(key(day(-1)),10*60)===true, null);

console.log('--- Ledger fallback: a completed tour keeps its reservations (durable) ---');
const lc=new __mock.MockSS('control-ledger'); SpreadsheetApp._active=lc;
lc.insertSheet('Guides').getRange(1,1,2,11).setValues([
 ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Manager','Email','Password'],
 ['Marco',true,1,false,false,false,false,true,false,'m@x.com','pw']]);
const led=new __mock.MockSS('ledger-fb'); __mock.SS_BY_ID['LEDFB']=led; __mock.PROPS['LEDGER_ID']='LEDFB';
__RRX={};   // swapping the mock sheet registry simulates a fresh execution -> reset the per-request memo (prod resets globals each doGet)
const gt=led.insertSheet('Marco');
gt.getRange(1,1,2,LEDGER_HEADERS.length).setNumberFormat('@');
gt.getRange(1,1,2,LEDGER_HEADERS.length).setValues([
 LEDGER_HEADERS,
 ['2026-07-28','Tue','11:00','Italian','Guest Uno','+3912345','GetYourGuide',2,1,2,40,0,7,'Paid','GYGIT9','2026-07-28 13:00']]);
const lr=readLedgerForGuides_(['Marco']).reservations;
const lk=shiftKey_('2026-07-28',11*60,'Italian');
check('ledger reservation indexed by shift key', !!lr[lk] && lr[lk].length===1, Object.keys(lr));
const rb=(lr[lk]||[])[0]||{};
check('reservation carries name/phone/guests/children/checkedIn from ledger',
  rb.name==='Guest Uno' && rb.phone==='+3912345' && Number(rb.guests)===2 && Number(rb.children)===1 && Number(rb.checkedIn)===2, rb);
check('no duplicate booking ids in the ledger index', (lr[lk]||[]).filter(b=>b.bookingId==='GYGIT9').length===1, lr[lk]);

console.log('--- CHECK-IN DURABILITY: a save never wipes another device\'s check-in; times are preserved ---');
const ldm=new __mock.MockSS('ledger-merge'); __mock.SS_BY_ID['LEDMERGE']=ldm; __mock.PROPS['LEDGER_ID']='LEDMERGE'; __RRX={};
const mkRow=(id,ck,upd)=>['2026-08-07','Friday','10:00 AM','French','Guest '+id,'+33','GetYourGuide',ck,0,ck,10*ck,0,3.5,'Paid',id,upd,''];
// Aldo checks FA in at 10:06, then FB at 10:13 in a SEPARATE save that does NOT
// carry FA (a stale post-reload view, or the other guide's device).
writeGuideLedger_('Aldo','2026-08-07','10:00 AM','French',[mkRow('FA',1,'2026-08-07 10:06')]);
writeGuideLedger_('Aldo','2026-08-07','10:00 AM','French',[mkRow('FB',1,'2026-08-07 10:13')]);
const atab=guideTab_(ldm,'Aldo');
const findId=(vals,id)=>vals.filter(r=>String(r[LEDGER_BOOKINGID_COL])===id);
let av=atab.getRange(2,1,atab.getLastRow()-1,LEDGER_HEADERS.length).getValues();
check('a save that omits an earlier check-in does NOT wipe it (the Aldo bug)', findId(av,'FA').length===1, av.map(r=>r[LEDGER_BOOKINGID_COL]));
check('the later check-in is recorded too', findId(av,'FB').length===1, av.map(r=>r[LEDGER_BOOKINGID_COL]));
// The manager re-saves the WHOLE tour at 10:46 -> per-booking times must be kept.
writeGuideLedger_('Aldo','2026-08-07','10:00 AM','French',[mkRow('FA',1,'2026-08-07 10:46'),mkRow('FB',1,'2026-08-07 10:46')]);
av=atab.getRange(2,1,atab.getLastRow()-1,LEDGER_HEADERS.length).getValues();
check('re-saving the whole tour does not duplicate rows', findId(av,'FA').length===1 && findId(av,'FB').length===1, av.length);
check('FA keeps its ORIGINAL check-in time 10:06 (not reset to 10:46)', String(findId(av,'FA')[0][LEDGER_UPDATED_COL])==='2026-08-07 10:06', findId(av,'FA')[0][LEDGER_UPDATED_COL]);
check('FB keeps its ORIGINAL check-in time 10:13', String(findId(av,'FB')[0][LEDGER_UPDATED_COL])==='2026-08-07 10:13', findId(av,'FB')[0][LEDGER_UPDATED_COL]);
// Feed writer: same guarantees.
const bkm=new __mock.MockSS(PORTAL.BOOKING_SHEET_ID); __mock.SS_BY_ID[PORTAL.BOOKING_SHEET_ID]=bkm; __RRX={};
const pf=bkm.insertSheet('Portal Feed');
pf.getRange(1,1,2,14).setValues([
 ['Date','Time','Language','Name','Phone','Adults','Children','Source','Income','Booking ID','Notes','Manager note','Checked-in','Check-in time'],
 ['2026-08-07','10:00 AM','French','Guest FA','+33',1,0,'GetYourGuide',10,'FA','','','','']]);
writeFeedCheckin_('FA',1,'10:06');
writeFeedCheckin_('FA',1,'10:46');            // a later save must NOT reset the time
check('feed keeps the FIRST check-in time (10:06, not 10:46)', String(pf.getRange(2,14,1,1).getValue())==='10:06', pf.getRange(2,14,1,1).getValue());
writeFeedCheckin_('FA',0,'10:50');            // a stale save must NOT downgrade the count
check('feed never downgrades a check-in count', Number(pf.getRange(2,13,1,1).getValue())===1, pf.getRange(2,13,1,1).getValue());

console.log('--- Guide column in the feed: write onto a shift + read it back ---');
const bkG=new __mock.MockSS(PORTAL.BOOKING_SHEET_ID); __mock.SS_BY_ID[PORTAL.BOOKING_SHEET_ID]=bkG; __RRX={};
const pfg=bkG.insertSheet('Portal Feed');
pfg.getRange(1,1,1,16).setValues([['Date','Time','Language','Name','Phone','Adults','Children','Source','Income','Booking ID','Notes','Manager note','Checked-in','Check-in time','Guide','Type']]);
pfg.getRange(2,1,3,16).setValues([
 ['2026-08-10','11:00 AM','English','A','+1',2,0,'GetYourGuide',30,'GA','','','','','','booking'],
 ['2026-08-10','11:00 AM','English','B','+1',1,0,'GetYourGuide',15,'GB','','','','','','booking'],
 ['2026-08-10','5:00 PM','English','P','+1',4,0,'GetYourGuide',60,'GP','Private','','','','','booking']]);
const wroteG=writeFeedGuide_('2026-08-10','11:00','English',false,'Carlos');
const gcol=()=>pfg.getRange(2,15,3,1).getValues().map(r=>String(r[0]||''));
check('writeFeedGuide_ set the guide on BOTH rows of the shift', wroteG && gcol()[0]==='Carlos' && gcol()[1]==='Carlos', gcol());
check('writeFeedGuide_ left a different shift/kind untouched (17:00 / private)', gcol()[2]==='', gcol());
const idxG=readPortalFeed_();
const shG=idxG[shiftKey_('2026-08-10',660,'English')]||[];
check('readPortalFeed_ surfaces feedGuide', shG.length===2 && shG[0].feedGuide==='Carlos', shG[0]&&shG[0].feedGuide);
check('readPortalFeed_ surfaces rowType=booking', shG.length && shG[0].rowType==='booking', shG[0]&&shG[0].rowType);
writeFeedGuide_('2026-08-10','11:00','English',false,'');   // unassign clears it
check('writeFeedGuide_ with "" clears the guide', gcol()[0]==='' && gcol()[1]==='', gcol());

console.log('--- syncFeedGuides_ mirrors REAL grid assignments only; weekly defaults stay a read-time overlay ---');
const plusK=n=>{ const d=new Date(); d.setDate(d.getDate()+n); return Utilities.formatDate(d,Session.getScriptTimeZone(),'yyyy-MM-dd'); };
const sDate=plusK(2), sDay=dayNameFromKey_(sDate);
const cSync=new __mock.MockSS('control-sync'); SpreadsheetApp._active=cSync; __RRX={};
cSync.insertSheet('Guides').getRange(1,1,2,11).setValues([
 ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Manager','Email','Password'],
 ['Nora',true,1,true,false,false,false,false,false,'n@x.com','pw']]);
cSync.insertSheet('Weekly_Schedule').getRange(1,1,2,7).setValues([
 ['Day','Time','Language','Guides needed','Active from','Active until','Guide'],
 [sDay,'11:00','English',1,'','','Nora']]);   // Nora is the weekly DEFAULT for 11:00
const bkS=new __mock.MockSS(PORTAL.BOOKING_SHEET_ID); __mock.SS_BY_ID[PORTAL.BOOKING_SHEET_ID]=bkS;
const pfs=bkS.insertSheet('Portal Feed');
pfs.getRange(1,1,1,16).setValues([['Date','Time','Language','Name','Phone','Adults','Children','Source','Income','Booking ID','Notes','Manager note','Checked-in','Check-in time','Guide','Type']]);
pfs.getRange(2,1,2,16).setValues([
 [sDate,'11:00 AM','English','A','+1',2,0,'GetYourGuide',30,'GA','','','','','','booking'],   // 11:00 = weekly default only
 [sDate,'10:00 AM','English','B','+1',1,0,'GetYourGuide',15,'GB','','','','','','booking']]);  // 10:00 = will be grid-assigned
writeAssignmentToGrid_('English',sDate,'10:00',false,1,'Nora'); __RRX={};   // a REAL assignment
syncFeedGuides_();
check('syncFeedGuides_ writes the REAL grid assignment onto its feed row (10:00 -> Nora)', String(pfs.getRange(3,15,1,1).getValue())==='Nora', pfs.getRange(3,15,1,1).getValue());
check('syncFeedGuides_ does NOT materialize a weekly DEFAULT (11:00 feed stays blank)', String(pfs.getRange(2,15,1,1).getValue())==='', pfs.getRange(2,15,1,1).getValue());

console.log('--- Completed Log fallback: un-checked-in guests still show ---');
const bkCL=new __mock.MockSS('booking-cl'); __mock.SS_BY_ID['1rGCfe138BeRXrcyvx6H-9y7IGg-BTCi_-N1-AEM0BCw']=bkCL;
__RRX={};   // fresh execution: drop the memoised booking handle so the new mock is read
const cl=bkCL.insertSheet('Completed Log');
cl.getRange(1,1,2,12).setNumberFormat('@');
cl.getRange(1,1,2,12).setValues([
 ['Date','Time','Language','Name','Phone','Adults','Children','Source','Income','Booking ID','Notes','Logged'],
 ['2026-07-28','11:00','French','No Show Guy','+33999','2','1','Viator','0','BRFR9','','2026-07-28 13:00']]);
const cr=readCompletedLogReservations_();
const clk=shiftKey_('2026-07-28',11*60,'French');
check('completed-log reservation indexed by shift', !!cr[clk] && cr[clk].length===1, Object.keys(cr));
const clb=(cr[clk]||[])[0]||{};
check('completed-log carries name/phone/guests/children (checked-in unknown)',
  clb.name==='No Show Guy'&&clb.phone==='+33999'&&Number(clb.guests)===2&&Number(clb.children)===1, clb);

console.log('--- Per-booking notes: written to the BookingSheet (col J) ---');
const bnss=new __mock.MockSS(PORTAL.BOOKING_SHEET_ID); __mock.SS_BY_ID[PORTAL.BOOKING_SHEET_ID]=bnss;
__RRX={};   // fresh execution: drop the memoised booking handle so the new mock is read
const bnEn=bnss.insertSheet('English Tours');
bnEn.getRange(1,1,3,9).setValues([
 ['Name','Phone','Number of Guests','Tour date','Time','Source','Income','Booking ID','Notes'],
 ['Kai','+49',2,'2026-08-05','11:00 AM','Guruwalk',0,'GW1',''],
 ['Edgar','+49',1,'2026-08-05','11:00 AM','GetYourGuide',15,'GYG1','']]);
const wn=writeBookingNote_('GYG1','English','Bringing a wheelchair');
check('note write succeeds for a real booking', wn.ok===true && wn.note==='Bringing a wheelchair', wn);
check('note lands in column J of the right row', String(bnEn.getRange(3,10).getValue())==='Bringing a wheelchair', bnEn.getRange(3,10).getValue());
check('column J header set to Note', String(bnEn.getRange(1,10).getValue())==='Note', bnEn.getRange(1,10).getValue());
check('note write fails for an unknown booking id', writeBookingNote_('NOPE','English','x').ok===false, null);
check('readBookingsIndex_ surfaces the per-booking note as manualNote',
  (readBookingsIndex_()[shiftKey_('2026-08-05',660,'English')]||[]).find(b=>b.bookingId==='GYG1').manualNote==='Bringing a wheelchair', null);
// The note rides into the ledger row (last column).
const lrow=makeLedgerRow_({dateKey:'2026-08-05',day:'Wednesday',timeLabel:'11:00 AM',language:'English',
  bookingName:'Edgar',phone:'+49',source:'GetYourGuide',guests:1,children:0,checkedIn:1,
  weOwe:10,theyOwe:0,rrMakes:0,type:'Paid',bookingId:'GYG1',note:'Bringing a wheelchair'});
check('ledger row carries the note in the Note column', lrow[LEDGER_NOTE_COL]==='Bringing a wheelchair' && lrow.length===LEDGER_HEADERS.length, lrow);
check('ledger Updated column is still the timestamp (not the note)', /\d{4}-\d{2}-\d{2}/.test(String(lrow[LEDGER_UPDATED_COL])), lrow[LEDGER_UPDATED_COL]);

console.log('--- #4 Weekly_Schedule rules surface in the portal immediately ---');
const cw=new __mock.MockSS('control-weekly'); SpreadsheetApp._active=cw;
const _plus=n=>{ const d=new Date(); d.setDate(d.getDate()+n); return Utilities.formatDate(d,Session.getScriptTimeZone(),'yyyy-MM-dd'); };
const tgtKey=_plus(7), tgtDay=dayNameFromKey_(tgtKey);
cw.insertSheet('Weekly_Schedule').getRange(1,1,4,6).setValues([
 ['Day','Time','Language','Guides needed','Active from','Active until'],
 [tgtDay,'11:00','Italian',1,'',''],
 [tgtDay,'17:00','Private',1,'',''],               // availability window: must NOT surface
 ['Monday','09:00','French',1,'2000-01-01','2000-01-02']]); // expired: must NOT surface
const wsched=[];
appendWeeklyScheduleShifts_(wsched);
const itShift=wsched.find(s=>s.language==='Italian'&&s.dateKey===tgtKey);
check('Italian 11:00 rule surfaced as an unassigned shift',
  !!itShift && itShift.status==='Not assigned' && itShift.assigned.length===0 && !itShift.private, wsched);
check('Private availability row is NOT surfaced', !wsched.some(s=>/private/i.test(s.language)), wsched);
check('expired French rule is NOT surfaced', !wsched.some(s=>s.language==='French'), wsched);
const wsched2=[{dateKey:tgtKey, minutes:timeToMinutes_('11:00'), language:'Italian', private:false, assigned:['Someone'], status:'OK'}];
appendWeeklyScheduleShifts_(wsched2);
check('a shift already present is not duplicated by the rule',
  wsched2.filter(s=>s.language==='Italian'&&s.dateKey===tgtKey).length===1, wsched2);

console.log('--- #2 Weekly default reaches the ATTRIBUTION path (guideForShift_), not just the portal ---');
const cwd=new __mock.MockSS('control-wdef'); SpreadsheetApp._active=cwd; __RRX={};
const wdKey=_plus(3), wdDay=dayNameFromKey_(wdKey);
cwd.insertSheet('Guides').getRange(1,1,2,11).setValues([
 ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Manager','Email','Password'],
 ['Carla',true,1,true,false,false,false,false,false,'c@x.com','pw']]);
cwd.insertSheet('Weekly_Schedule').getRange(1,1,3,7).setValues([
 ['Day','Time','Language','Guides needed','Active from','Active until','Guide'],
 [wdDay,'17:00','English',1,'','','Carla'],
 [wdDay,'10:00','French',1,'','','Carla']]);   // Carla does NOT speak French -> must not default
check('weeklyDefaultGuide_ resolves the recurring guide for a date',
  weeklyDefaultGuide_(wdKey,'17:00','English')==='Carla', weeklyDefaultGuide_(wdKey,'17:00','English'));
check('guideForShift_ falls back to the weekly default when the grid cell is blank (fixes the queues showing no guide)',
  guideForShift_([],wdKey,'17:00','English',false)==='Carla', guideForShift_([],wdKey,'17:00','English',false));
check('a real grid assignment still WINS over the weekly default',
  guideForShift_([{dateKey:wdKey,minutes:timeToMinutes_('17:00'),language:'English',private:false,assigned:['Bob']}],wdKey,'17:00','English',false)==='Bob', null);
check('a private shift has no weekly default in the attribution path',
  guideForShift_([],wdKey,'17:00','English',true)==='', guideForShift_([],wdKey,'17:00','English',true));
check('a default guide who does NOT speak the language is not attributed',
  weeklyDefaultGuide_(wdKey,'10:00','French')==='', weeklyDefaultGuide_(wdKey,'10:00','French'));

console.log('--- #5 Management closes a schedule (durable, source-agnostic hide) ---');
const cc2=new __mock.MockSS('control-close'); SpreadsheetApp._active=cc2;
cc2.insertSheet('Closed_Shifts').getRange(1,1,2,3).setValues([
 ['Tour id','Closed by','Closed at'],
 ['2026-07-30|660|italian','Albert','2026-07-29 10:00']]);
const closedSet=readClosedShifts_();
check('closed shift id is read', closedSet['2026-07-30|660|italian']===true, closedSet);
// A card's id carries its variant (key|R / key|P<idx> / key|SF) and shiftDomId_ must
// match it, or a closed regular card (key|R) never matches the bare shiftKey_ and
// reappears — the deleted-card bug.
check('shiftDomId_ regular = key|R',
  shiftDomId_({dateKey:'2026-07-30',minutes:660,language:'Italian',private:false})==='2026-07-30|660|italian|R', null);
check('shiftDomId_ private = key|P<idx>',
  shiftDomId_({dateKey:'2026-07-30',minutes:660,language:'Italian',private:true,privIndex:2})==='2026-07-30|660|italian|P2', null);
check('an unclosed shift is not in the closed set', !closedSet['2026-07-30|660|french'], closedSet);
// A closed slot stays hidden while EMPTY, but a real booking landing on it must
// resurface it. Exercises the REAL production helper isShiftClosed_, which matches the
// variant id AND a legacy bare key (rows written before the id was fixed).
const _closeFilter=(shifts,closed,bbk)=>shifts.filter(s=>
  !isShiftClosed_(closed,s) || bookingsForShift_(bbk,s).length>0);
const _s1={dateKey:'2026-07-30',minutes:660,language:'Italian',private:false};
const _s2={dateKey:'2026-07-31',minutes:660,language:'Italian',private:false};
const _s3={dateKey:'2026-08-01',minutes:660,language:'Italian',private:false};
// _s1 = legacy bare-key closure; _s3 = new variant-id closure. Both must stay hidden.
const _closed={'2026-07-30|660|italian':true,'2026-07-31|660|italian':true,'2026-08-01|660|italian|R':true};
const _bbk={}; _bbk[shiftKey_('2026-07-31',660,'Italian')]=[{bookingId:'X',note:''}];
const _kept=_closeFilter([_s1,_s2,_s3],_closed,_bbk);
check('closed shift with NO booking stays hidden (legacy bare key)', !_kept.some(s=>s.dateKey==='2026-07-30'), _kept);
check('closed shift stays hidden (new variant id key|R)', !_kept.some(s=>s.dateKey==='2026-08-01'), _kept);
check('closed shift WITH a booking comes back', _kept.some(s=>s.dateKey==='2026-07-31'), _kept);

// bookingsForShift_: a slot holding BOTH a private and a regular tour splits
// correctly (Jorge-style regular booking overlapping David's private one).
const _ov={}; _ov[shiftKey_('2026-08-25',600,'English')]=[
  {bookingId:'DAVID',note:'Private'}, {bookingId:'JORGE',note:''},
  {bookingId:'SHIFT',note:'',rowType:'shift'}];
const _reg=bookingsForShift_(_ov,{dateKey:'2026-08-25',minutes:600,language:'English',private:false});
const _prv=bookingsForShift_(_ov,{dateKey:'2026-08-25',minutes:600,language:'English',private:true});
check('overlap: regular shift takes only the non-private booking',
  _reg.length===1 && _reg[0].bookingId==='JORGE', _reg);
check('overlap: private shift takes only the private booking',
  _prv.length===1 && _prv[0].bookingId==='DAVID', _prv);
check('overlap: 0-person placeholder is never a booking',
  !_reg.concat(_prv).some(b=>b.bookingId==='SHIFT'), _reg.concat(_prv));

// EVERY guide who speaks the language is offered for overlapping tours, so the
// manager can put one guide on two nearby slots (contacts + retime). Busy state
// no longer filters anyone out — a guide already on 10:00 still appears for 10:30.
const _shift={dateKey:'2026-08-25',minutes:630,language:'English',private:false}; // 10:30
const _elig=eligibleGuidesForShift_(_shift,{English:['Carlos','Susi'],German:['Hans']});
check('every English guide is offered for an overlapping tour', _elig.indexOf('Carlos')>-1 && _elig.indexOf('Susi')>-1, _elig);
check('other-language guides are still NOT offered', _elig.indexOf('Hans')===-1, _elig);

console.log('--- Token signing: auto-provisioned secret, round-trip, tampering fails ---');
const _secret = tokenSecret_();
check('tokenSecret_ auto-provisions a strong secret (not the public placeholder)', _secret.length >= 24 && _secret.indexOf('CHANGE_ME') !== 0, _secret);
check('the provisioned secret is stable across calls', tokenSecret_() === _secret, tokenSecret_());
check('a freshly minted token validates back to its guide', requireToken_(makeToken_('Dana Ortiz')) === 'Dana Ortiz', requireToken_(makeToken_('Dana Ortiz')));
check('a tampered token is rejected', requireToken_(makeToken_('Dana Ortiz').replace(/.$/, m => m === 'A' ? 'B' : 'A')) === null, 'should reject');
check('a malformed token is rejected', requireToken_('garbage') === null, 'should reject');

console.log('--- Portal timing report: percentiles + per-action stats ---');
check('percentile_ p50 (nearest-rank)', percentile_([10,20,30,40,50],50)===30, percentile_([10,20,30,40,50],50));
check('percentile_ p95', percentile_([10,20,30,40,50],95)===50, percentile_([10,20,30,40,50],95));
check('percentile_ empty -> 0', percentile_([],50)===0, null);
check('percentile_ single', percentile_([100],95)===100, null);
const _now='2026-08-02 10:00:00';
const _rows=[
 [_now,'assign',1000,'OK',''],
 [_now,'assign',9000,'OK',''],           // slow -> p95 high -> REVIEW
 [_now,'save',2000,'OK',''],
 [_now,'save',2500,'ERROR','boom'],      // an error -> REVIEW
 [_now,'move',1500,'OK','']];
const _stats=summarisePortalTimings_(_rows, PORTAL.SLOW_MS);
const _a=_stats.find(s=>s.action==='assign'), _s=_stats.find(s=>s.action==='save'), _m=_stats.find(s=>s.action==='move');
check('assign aggregated: count 2, max 9000, flagged REVIEW (p95>budget)', _a.count===2 && _a.max===9000 && _a.status==='REVIEW', _a);
check('save aggregated: 1 error -> REVIEW', _s.errors===1 && _s.status==='REVIEW', _s);
check('move aggregated: fast + no errors -> OK', _m.count===1 && _m.status==='OK', _m);
check('slow tours read logging threshold is configured', typeof PORTAL.SLOW_MS==='number' && PORTAL.SLOW_MS>0, PORTAL.SLOW_MS);

console.log('--- Money math: paid / free / private / commission (verification) ---');
const _mrates={paid:10,free:6,privatePay:75,freeCommissions:{guruwalk:4.7,'':0},paidSources:['Viator','GetYourGuide','Airbnb']};
PORTAL._paidSources=_mrates.paidSources;
const mPaid=computeMoney_('GetYourGuide',3,false,45,_mrates);
check('paid: we owe the guide 10 per checked-in person', mPaid.weOwe===30 && mPaid.theyOwe===0 && mPaid.type==='Paid', mPaid);
check('paid: R&R makes OTA income minus what we owe', mPaid.rrMakes===15, mPaid.rrMakes);
const mFree=computeMoney_('Guruwalk',2,false,0,_mrates);
check('free: the guide owes us 6 per person', mFree.theyOwe===12 && mFree.weOwe===0 && mFree.type==='Free', mFree);
check('free: R&R keeps (rate - platform commission) per person', mFree.rrMakes===round2_(2*(6-4.7)), mFree.rrMakes);
const mPriv=computeMoney_('GetYourGuide',5,true,99.98,_mrates);
check('private: FLAT 75 to the guide regardless of headcount', mPriv.weOwe===75 && mPriv.theyOwe===0 && mPriv.type==='Private', mPriv);
check('private: R&R makes OTA income minus the flat 75', mPriv.rrMakes===round2_(99.98-75), mPriv.rrMakes);

console.log('--- Sunday now appears on the guide availability sheet ---');
(function(){
  // A rebuild of an EXISTING Mon–Sat availability tab must now span all 7 days,
  // so Sunday is added back (the tab used to stay Mon–Sat forever).
  const gss = new __mock.MockSS('guideavail');
  const wk = gss.insertSheet('Week 34');
  const mon = new Date(2026, 7, 17, 12, 0, 0);           // Mon Aug 17 2026
  const labels = ['Name'];
  for (let i=0;i<6;i++){ const d=new Date(mon); d.setDate(mon.getDate()+i); labels.push(shortDateLabel_(d)); }  // Mon..Sat only
  const titleRow = ['Availability: Week 34 (Mon Aug 17 - Sat Aug 22, 2026)'].concat(new Array(labels.length-1).fill(''));
  wk.getRange(1,1,1,labels.length).setValues([titleRow]);
  wk.getRange(2,1,1,labels.length).setValues([['tick your shifts'].concat(new Array(labels.length-1).fill(''))]);
  wk.getRange(3,1,1,labels.length).setValues([labels]);
  const wd = readWeekDates_(wk);
  check('a Mon–Sat tab now reads back as all 7 days', wd.length===7, wd.map(d=>d.dayName));
  check('Sunday is included', wd.some(d=>d.dayName==='Sunday'), wd.map(d=>d.dayName));
  check('the week still starts on Monday', wd[0] && wd[0].dayName==='Monday', wd[0]);
})();

console.log('--- Guide passwords: plaintext verify (hashing was reverted) ---');
check('the right password verifies', verifyPassword_('titaGorda22', 'titaGorda22') === true, null);
check('a wrong password does NOT verify', verifyPassword_('titaGorda22', 'nope') === false, null);
check('empty stored never authenticates', verifyPassword_('', '') === false && verifyPassword_(null, '') === false, null);
check('a blank submitted password never authenticates', verifyPassword_('HolaMar', '') === false, null);

console.log('--- SF tour type: Guides "Tour" column gates what each guide sees / is offered ---');
// parseTourTypes_ (pure): blank defaults to 3h (no sheet edit needed for existing guides).
check('blank Tour -> 3h only (backward compatible)', parseTourTypes_('').threeH===true && parseTourTypes_('').sf===false, parseTourTypes_(''));
check('"3h" -> 3h only', parseTourTypes_('3h').threeH===true && parseTourTypes_('3h').sf===false, parseTourTypes_('3h'));
check('"SF" -> SF only', parseTourTypes_('SF').sf===true && parseTourTypes_('SF').threeH===false, parseTourTypes_('SF'));
check('"3h/SF" -> both', parseTourTypes_('3h/SF').threeH===true && parseTourTypes_('3h/SF').sf===true, parseTourTypes_('3h/SF'));
check('"Both" -> both', parseTourTypes_('Both').threeH===true && parseTourTypes_('Both').sf===true, parseTourTypes_('Both'));
check('unknown value -> 3h (never hide a guide)', parseTourTypes_('???').threeH===true && parseTourTypes_('???').sf===false, parseTourTypes_('???'));

// guideColumns_ / parseGuideRow_: "Tour" is NOT a language column, and it sets tourTypes.
const hdrSf=['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Tour','Manager','Email','Password'];
const colsSf=guideColumns_(hdrSf);
check('"Tour" column excluded from the language range', colsSf.languages.every(l=>l.name!=='Tour'), colsSf.languages.map(l=>l.name));
check('languages still read correctly alongside a Tour column', colsSf.languages.map(l=>l.name).join()==='English,German,Spanish,French,Italian', colsSf.languages.map(l=>l.name));
check('tourTypeCol detected at the Tour column', colsSf.tourTypeCol===8, colsSf.tourTypeCol);
check('SF-only guide parsed (Amalia: sf, not 3h)',
  (()=>{const a=parseGuideRow_(['Amalia',true,3,true,false,false,false,false,'SF',false,'am@x.com','pw'],colsSf);return a.tourTypes.sf===true&&a.tourTypes.threeH===false;})(), null);
check('3h guide parsed (Mario)',
  parseGuideRow_(['Mario',true,3,true,false,false,false,false,'3h',false,'ma@x.com','pw'],colsSf).tourTypes.threeH===true, null);

// visibleShiftsForGuide_: the type gate (SF-only sees only SF; 3h sees only 3h; both sees both).
const sfGuide={name:'Amalia',languages:{English:true},tourTypes:{threeH:false,sf:true}};
const h3Guide={name:'Carlos',languages:{English:true},tourTypes:{threeH:true,sf:false}};
const bothGuide={name:'Flex',languages:{English:true},tourTypes:{threeH:true,sf:true}};
const sfPool=[
  {dateKey:tomorrow,minutes:10*60,language:'English',assigned:[],status:'Not assigned',sfExt:false}, // 3h open
  {dateKey:tomorrow,minutes:11*60,language:'English',assigned:[],status:'Not assigned',sfExt:true},  // SF open
  {dateKey:tomorrow,minutes:15*60,language:'English',assigned:['Carlos'],status:'OK',sfExt:false}];   // 3h ASSIGNED
const seenSf=visibleShiftsForGuide_(sfPool,[],sfGuide,false);
check('SF-only guide sees ONLY SF (not even an assigned 3h tour)', seenSf.length===1 && seenSf[0].sfExt===true, seenSf.map(s=>s.sfExt));
const seen3h=visibleShiftsForGuide_(sfPool,[],h3Guide,false);
check('3h guide sees ONLY 3h (never SF)', seen3h.length>0 && seen3h.every(s=>!s.sfExt), seen3h.map(s=>s.sfExt));
const seenBoth=visibleShiftsForGuide_(sfPool,[],bothGuide,false);
check('3h/SF guide sees BOTH types', seenBoth.some(s=>s.sfExt) && seenBoth.some(s=>!s.sfExt), seenBoth.map(s=>s.sfExt));
check('a guide with no tourTypes field defaults to 3h (never hidden)',
  visibleShiftsForGuide_(sfPool,[],{name:'Old',languages:{English:true}},false).every(s=>!s.sfExt), null);
check('manager still sees everything regardless of type', visibleShiftsForGuide_(sfPool,[],sfGuide,true).length===sfPool.length, null);

// eligibleGuidesForShift_: an SF card offers only SF-capable guides; a 3h card only 3h-capable.
const cSf=new __mock.MockSS('control-sf'); SpreadsheetApp._active=cSf; __RRX={};
const gSf=cSf.insertSheet('Guides');
gSf.getRange(1,1,4,12).setValues([
 hdrSf,
 ['Carlos',true,1,true,false,false,false,false,'3h',   true, 'c@x.com', 'pw'],
 ['Amalia',true,3,true,false,false,false,false,'SF',   false,'am@x.com','pw'],
 ['Flex',  true,2,true,false,false,false,false,'3h/SF',false,'f@x.com', 'pw']]);
const gblSf={English:['Carlos','Amalia','Flex']};
check('SF shift offers only SF-capable guides (Amalia, Flex)',
  eligibleGuidesForShift_({dateKey:d3,minutes:11*60,language:'English',sfExt:true},gblSf).slice().sort().join()==='Amalia,Flex',
  eligibleGuidesForShift_({dateKey:d3,minutes:11*60,language:'English',sfExt:true},gblSf));
check('3h shift offers only 3h-capable guides (Carlos, Flex)',
  eligibleGuidesForShift_({dateKey:d3,minutes:10*60,language:'English',sfExt:false},gblSf).slice().sort().join()==='Carlos,Flex',
  eligibleGuidesForShift_({dateKey:d3,minutes:10*60,language:'English',sfExt:false},gblSf));

// guideStatusesForShift_: the assign-dot. SF is stackable, so an SF guide already
// on a nearby SF slot shows 🟢 free, NOT 🟡 overlap (the 5h separation is a 3h rule).
// A 3h guide on a nearby 3h tour still shows 🟡 overlap. FAIL-SAFE: 'free'/'overlap' require
// a CONFIRMED availability tick, so seed it for the guides under test (Amalia on the SF
// bucket, Carlos on the morning 3h bucket) — otherwise they would (correctly) be grey.
__RRX.availBySlot = { bySlot:{ [d3+'|SF']:{ amalia:true }, [d3+'|AM']:{ carlos:true } }, fromKey:d3, toKey:d3 };
const _k = s => s.dateKey+'|'+s.minutes+'|'+String(s.language||'').toLowerCase()+'|'+variantKey_(s.sfExt,s.private,s.privIndex);
const _sf9 ={dateKey:d3,minutes:9*60, language:'English',sfExt:true};
const _sf11={dateKey:d3,minutes:11*60,language:'English',sfExt:true};
const _busySf={ amalia:[{ms:shiftStartMs_(d3,9*60), k:_k(_sf9)}] };     // Amalia already on 9:00 SF
const _stSf=guideStatusesForShift_(_sf11, gblSf, _busySf).find(o=>o.name==='Amalia');
check('SF assign-dot: an SF guide on a nearby SF slot is free (🟢), not overlap', _stSf && _stSf.status==='free', _stSf);
const _h310={dateKey:d3,minutes:10*60,language:'English',sfExt:false};
const _h312={dateKey:d3,minutes:12*60,language:'English',sfExt:false};
const _busy3h={ carlos:[{ms:shiftStartMs_(d3,10*60), k:_k(_h310)}] };    // Carlos on a 10:00 3h tour
const _st3h=guideStatusesForShift_(_h312, gblSf, _busy3h).find(o=>o.name==='Carlos');
check('3h assign-dot: a 3h guide on a nearby 3h tour is overlap (🟡), 5h rule kept', _st3h && _st3h.status==='overlap', _st3h);

// Grey "not available" dot, by HALF-DAY bucket (SF = any SF tick that day). A guide
// who did NOT tick shows ⚪ ('unavailable'); one who ticked keeps a clash dot.
__RRX.availBySlot = { bySlot: { [d3+'|SF']: { amalia:true } }, fromKey:d3, toKey:d3 };
const _av = guideStatusesForShift_(_sf11, gblSf, {});
check('avail dot: a guide who DID mark available is not grey', (_av.find(o=>o.name==='Amalia')||{}).status==='free', _av);
check('avail dot: a guide who did NOT mark available shows unavailable (grey)', (_av.find(o=>o.name==='Flex')||{}).status==='unavailable', _av);
// FAIL-SAFE: outside the read date range (no availability data for that date) a guide is
// NOT shown available — grey 'unavailable', never a false green. This is the exact defect that
// scheduled guides onto days nobody could have marked. (Was fail-open: returned 'free'.)
const _avOut = guideStatusesForShift_({dateKey:'2099-01-01',minutes:11*60,language:'English',sfExt:true}, gblSf, {});
check('avail dot: a slot outside the read range is NOT shown available (fail-safe grey)', (_avOut.find(o=>o.name==='Flex')||{}).status==='unavailable', _avOut);
// MORNING/AFTERNOON block: an AFTERNOON tick covers BOTH 15:30 and 16:00 (the 4pm
// Italian tour), and a MORNING tick covers 10:00 / 10:30 / 11:00 — not the other half.
__RRX.availBySlot = { bySlot: { [d3+'|PM']: { carlos:true }, [d3+'|AM']: { flex:true } }, fromKey:d3, toKey:d3 };
const _pm16 = guideStatusesForShift_({dateKey:d3,minutes:16*60,language:'English',sfExt:false}, gblSf, {});
check('avail dot: an afternoon (15:30) tick covers a 16:00 (4pm) tour', (_pm16.find(o=>o.name==='Carlos')||{}).status!=='unavailable', _pm16);
const _am10 = guideStatusesForShift_({dateKey:d3,minutes:10*60,language:'English',sfExt:false}, gblSf, {});
check('avail dot: a morning (10:30) tick covers a 10:00 tour', (_am10.find(o=>o.name==='Flex')||{}).status!=='unavailable', _am10);
check('avail dot: an afternoon-only guide is grey on a morning tour', (_am10.find(o=>o.name==='Carlos')||{}).status==='unavailable', _am10);
__RRX.availBySlot = null;

console.log('--- SF availability: dedicated SF Week tabs, SF rules + SF guides only ---');
// Weekly_Schedule on cSf: one 3h row + one SF row (SF flagged Hide-from-availability,
// which only ever kept it off the 3h sheet).
const wsSf=cSf.insertSheet('Weekly_Schedule');
wsSf.getRange(1,1,3,11).setValues([
 ['Day','Time','Language','Tour Type','Guides needed','Active from','Active until','Guide','Hide from availability','Private','Hide from website'],
 ['Monday','11:00','English','3h',1,'','','Carlos','','',''],
 ['Monday','9:00', 'English','SF',1,'','','Amalia','Yes','','Yes']]);
__RRX={};
check('isAvailWeekTab_ matches plain "Week N" only (SF lives in its own file now)',
  isAvailWeekTab_('Week 42')===true && isAvailWeekTab_('SF Week 42')===false && isAvailWeekTab_('Guides')===false, null);
check('availabilityFileId_ routes SF to the separate SF file, 3h to the guide file',
  availabilityFileId_(true)===SF_GUIDE_FILE_ID && availabilityFileId_(false)===GUIDE_FILE_ID && SF_GUIDE_FILE_ID!==GUIDE_FILE_ID, null);
check('availabilityRulesFor_(SF) = the SF rule only (ignores Hide-from-availability)',
  availabilityRulesFor_(cSf,true).length===1 && availabilityRulesFor_(cSf,true)[0].sfExt===true, availabilityRulesFor_(cSf,true).map(r=>r.tourName));
check('availabilityRulesFor_(3h) = non-SF, non-hidden rules only',
  availabilityRulesFor_(cSf,false).length===1 && availabilityRulesFor_(cSf,false).every(r=>!r.sfExt), availabilityRulesFor_(cSf,false).map(r=>r.tourName));
check('availabilityGuideNames_(SF) = SF-capable only (Amalia, Flex)',
  availabilityGuideNames_(cSf,true).slice().sort().join()==='Amalia,Flex', availabilityGuideNames_(cSf,true));
check('availabilityGuideNames_(3h) = EVERY active guide (never narrowed -> names can never vanish)',
  availabilityGuideNames_(cSf,false).slice().sort().join()==='Amalia,Carlos,Flex', availabilityGuideNames_(cSf,false));
check('availabilityGuideNames_(SF) falls back to all-active when no guide is SF-tagged (never blank)',
  (function(){ const c=new __mock.MockSS('ctl-no-sf'); SpreadsheetApp._active=c; __RRX={};
    c.insertSheet('Guides').getRange(1,1,2,11).setValues([
      ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Manager','Email','Password'],
      ['Nora',true,1,true,false,false,false,false,false,'n@x.com','pw']]);
    const r = availabilityGuideNames_(c,true); SpreadsheetApp._active=cSf; __RRX={};
    return r.join()==='Nora'; })(), null);
// An SF week tab, rebuilt with the SF rules + SF guides, lists SF guides and the SF time.
const gfSf=new __mock.MockSS('guidefile-sf'); __mock.SS_BY_ID['GF-SF']=gfSf;
const mon=day(7); // any upcoming date; the slot's dayName is set to Monday explicitly below
const sfWk=gfSf.insertSheet('Week 50');   // SF file uses plain "Week N" tabs now
rebuildAvailabilityWeekSheet_(sfWk,[{dateKey:key(mon),dateObj:mon,dayName:'Monday',shortLabel:shortDateLabel_(mon)}],
  availabilityRulesFor_(cSf,true), availabilityGuideNames_(cSf,true), {});
const sfTimes=sfWk.getRange(4,2,1,1).getDisplayValues()[0];
const sfNames=sfWk.getRange(5,1,3,1).getDisplayValues().map(r=>r[0]).filter(Boolean);
check('SF week tab shows the SF time slot (9:00)', sfTimes[0]==='9:00', sfTimes);
check('SF week tab lists SF guides only (Amalia, Flex — not Carlos)',
  sfNames.indexOf('Amalia')!==-1 && sfNames.indexOf('Carlos')===-1, sfNames);

console.log('--- Availability SAFETY: a sync can never blank a good sheet (the bug that wiped names) ---');
const wkMon=[{dateKey:key(mon),dateObj:mon,dayName:'Monday',shortLabel:shortDateLabel_(mon)}];
const goodWk=gfSf.insertSheet('Week 91');
rebuildAvailabilityWeekSheet_(goodWk, wkMon, availabilityRulesFor_(cSf,true), availabilityGuideNames_(cSf,true), {});
const beforeNames=goodWk.getRange(5,1,3,1).getDisplayValues().map(r=>r[0]).filter(Boolean);
// Empty guide list (e.g. a transient read failure) must BAIL, not wipe the sheet.
rebuildAvailabilityWeekSheet_(goodWk, wkMon, availabilityRulesFor_(cSf,true), [], {});
const afterEmptyNames=goodWk.getRange(5,1,3,1).getDisplayValues().map(r=>r[0]).filter(Boolean);
check('rebuild with EMPTY names bails and leaves the names intact', beforeNames.length>0 && afterEmptyNames.join()===beforeNames.join(), [beforeNames, afterEmptyNames]);
// Empty rules (no slots) must also bail.
rebuildAvailabilityWeekSheet_(goodWk, wkMon, [], availabilityGuideNames_(cSf,true), {});
const afterEmptyRules=goodWk.getRange(5,1,3,1).getDisplayValues().map(r=>r[0]).filter(Boolean);
check('rebuild with EMPTY rules bails and leaves the names intact', afterEmptyRules.join()===beforeNames.join(), afterEmptyRules);
// A blanked tab (title only) recovers its week from the title on the next sync.
const blankWk=gfSf.insertSheet('Week 92');
blankWk.getRange(1,1).setValue('Availability: Week 42 (Mon Oct 12 - Sun Oct 18, 2026)');
const recovered=readWeekDates_(blankWk);
check('readWeekDates_ recovers a blanked tab from its title (full Mon–Sun week)',
  recovered.length===7 && recovered[0].dayName==='Monday', recovered.map(d=>d.dayName));

console.log('--- Availability tabs: year-safe create/replace + month pruning (ensureWeekTabsInFile_) ---');
(function(){
  const gf = new __mock.MockSS('ewt-guidefile'); __mock.SS_BY_ID[GUIDE_FILE_ID] = gf;
  const ctl = new __mock.MockSS('ewt-control'); SpreadsheetApp._active = ctl; __RRX = {};
  ctl.insertSheet('Guides').getRange(1,1,3,11).setValues([
    ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Manager','Email','Password'],
    ['Nora',true,1,true,false,false,false,false,false,'n@x.com','pw'],
    ['Omar',true,2,true,false,false,false,false,false,'o@x.com','pw']]);
  ctl.insertSheet('Weekly_Schedule').getRange(1,1,2,11).setValues([
    ['Day','Time','Language','Tour Type','Guides needed','Active from','Active until','Guide','Hide from availability','Private','Hide from website'],
    ['Monday','10:00','English','3h',1,'','','','','','']]);

  const today = dateOnly_(new Date());
  const monThis = new Date(today); monThis.setDate(today.getDate()-((today.getDay()+6)%7)); monThis.setHours(12,0,0,0);
  const wk = m => { const w=[]; for(let d=0;d<7;d++){ const dt=new Date(m); dt.setDate(m.getDate()+d); dt.setHours(12,0,0,0); w.push({dateObj:dt,dateKey:formatDate_(dt),dayName:fullDayName_(dt),shortLabel:shortDateLabel_(dt)});} return w; };
  const rules = availabilityRulesFor_(ctl,false), gnames = availabilityGuideNames_(ctl,false);

  // (1) STALE tab: the SAME ISO name THIS week wants, but holding LAST YEAR's dates — the
  //     year-boundary collision that used to leave the current week missing/wrong-dated.
  const staleMon = new Date(monThis); staleMon.setFullYear(monThis.getFullYear()-1);
  const curName = availWeekTabName_(monThis);
  rebuildAvailabilityWeekSheet_(gf.insertSheet(curName), wk(staleMon), rules, gnames, {});
  // (2) OLD tab: 4 months back -> older than the keep window -> must be pruned.
  const oldMon = new Date(monThis); oldMon.setMonth(monThis.getMonth()-4);
  if (!gf.getSheetByName(availWeekTabName_(oldMon))) rebuildAvailabilityWeekSheet_(gf.insertSheet(availWeekTabName_(oldMon)), wk(oldMon), rules, gnames, {});
  // (3) PREVIOUS-month tab: within the keep window -> must survive.
  let prevMon = new Date(today.getFullYear(), today.getMonth()-1, 10);
  prevMon.setDate(prevMon.getDate()-((prevMon.getDay()+6)%7)); prevMon.setHours(12,0,0,0);
  const prevName = availWeekTabName_(prevMon);
  if (!gf.getSheetByName(prevName)) rebuildAvailabilityWeekSheet_(gf.insertSheet(prevName), wk(prevMon), rules, gnames, {});

  ensureWeekTabsInFile_(ctl, false);

  // Identify tabs by their ACTUAL Monday date (never by name) — the whole point of the fix.
  const tabWithMonday = mkey => gf.getSheets().find(s=>{ if(!isAvailWeekTab_(s.getName())) return false;
    try{ const dv=s.getDataRange().getDisplayValues(); const yr=extractYear_(String(dv[0][0])); const dr=dv[2]||[]; let min=null;
      for(let c=1;c<dr.length;c++){ if(!dr[c])continue; const d=parseDateFromHeader_(String(dr[c]),yr); if(!min||d<min)min=d; }
      return min && formatDate_(dateOnly_(min))===mkey; }catch(e){ return false; } });
  check('year-collision: the current week now exists with the CORRECT (current-year) dates', !!tabWithMonday(formatDate_(monThis)), formatDate_(monThis));
  check('year-collision: the stale last-year week carrying the same ISO name is gone', !tabWithMonday(formatDate_(staleMon)), formatDate_(staleMon));
  check('prune: a tab older than the keep window (4 months back) is deleted', !tabWithMonday(formatDate_(oldMon)), formatDate_(oldMon));
  check('prune: a previous-month tab (within the keep window) is kept', !!tabWithMonday(formatDate_(prevMon)), formatDate_(prevMon));
  const futureTabs = gf.getSheets().filter(s=>{ if(!isAvailWeekTab_(s.getName())) return false;
    try{ const dv=s.getDataRange().getDisplayValues(); const yr=extractYear_(String(dv[0][0])); const dr=dv[2]||[];
      for(let c=1;c<dr.length;c++){ if(dr[c] && dateOnly_(parseDateFromHeader_(String(dr[c]),yr))>=monThis) return true; } return false; }catch(e){ return false; } }).length;
  check('coverage: the upcoming months are generated (>= 8 current/future week tabs, past the 45-day window)', futureTabs>=8, futureTabs);
})();

console.log('--- Year-boundary date parsing (weekColumnDates_ / readWeekDates_) ---');
(function(){
  // A Mon–Sun week that straddles Dec 2026 -> Jan 2027. The title carries ONE year (2026);
  // the January columns must roll forward to 2027, not stay in 2026 (the "Week 53" bug).
  const dayRow = ['Name','Mon Dec 28','','Tue Dec 29','','Wed Dec 30','','Thu Dec 31','','Fri Jan 1','','Sat Jan 2','','Sun Jan 3'];
  const cd = weekColumnDates_(dayRow, 2026);
  check('year-boundary: the Dec column keeps the title year (Dec 28 2026)',
    cd[1] && cd[1].getFullYear()===2026 && cd[1].getMonth()===11 && cd[1].getDate()===28, cd[1]&&cd[1].toDateString());
  check('year-boundary: the Jan column rolls to the NEXT year (Jan 1 2027)',
    cd[9] && cd[9].getFullYear()===2027 && cd[9].getMonth()===0 && cd[9].getDate()===1, cd[9]&&cd[9].toDateString());
  // Regression guard: a week inside a single year is parsed exactly as before.
  const jc = weekColumnDates_(['Name','Mon Jan 4','','Tue Jan 5'], 2027);
  check('single-year week is unchanged (Jan 4 2027)',
    jc[1] && jc[1].getFullYear()===2027 && jc[1].getMonth()===0 && jc[1].getDate()===4, jc[1]&&jc[1].toDateString());
  // readWeekDates_ must anchor a Dec->Jan tab to its REAL Monday, not a year early.
  const yb = new __mock.MockSS('yb'); const s = yb.insertSheet('Week 53');
  s.getRange(1,1,4,15).setValues([
    ['Availability: Week 53 (Mon Dec 28 - Sun Jan 3, 2026)','','','','','','','','','','','','','',''],
    ['note','','','','','','','','','','','','','',''],
    ['Name','Mon Dec 28','','Tue Dec 29','','Wed Dec 30','','Thu Dec 31','','Fri Jan 1','','Sat Jan 2','','Sun Jan 3'],
    ['','10:00','','10:00','','10:00','','10:00','','10:00','','10:00','','10:00','']]);
  const wd = readWeekDates_(s);
  check('readWeekDates_ anchors a Dec->Jan tab to the real Monday (Dec 28 2026)',
    wd.length===7 && wd[0].dateKey===formatDate_(new Date(2026,11,28,12,0,0,0)), wd.length?wd[0].dateKey:'(empty)');
  check('readWeekDates_ Dec->Jan tab ends on Sun Jan 3 2027',
    wd.length===7 && wd[6].dateKey===formatDate_(new Date(2027,0,3,12,0,0,0)), wd.length?wd[6].dateKey:'(empty)');
})();

console.log('=================================');
console.log('RESULT: '+pass+' passed, '+fail+' failed');
process.exit(fail?1:0);
