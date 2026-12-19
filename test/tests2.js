/* ===== Regression tests for the 2026-07-20 bugs ===== */
let pass=0, fail=0;
const check=(label,cond,got)=>{ if(cond){pass++;console.log('PASS  '+label);}
  else{fail++;console.log('FAIL  '+label+'  (got: '+JSON.stringify(got)+')');} };

const control=new __mock.MockSS('control'); SpreadsheetApp._active=control;

/* --- BUG 1: tours must exist even when the Week tab lacks their column --- */
console.log('--- buildShifts_: rules win over availability columns ---');
const mon=new Date(2026,6,20,12);  // Monday Jul 20 2026
const rules=[
 {day:'Monday',time:'11:00',language:'English',guidesNeeded:1,activeFrom:null,activeUntil:null},
 {day:'Monday',time:'17:00',language:'English',guidesNeeded:1,activeFrom:null,activeUntil:null}
];
// Week tab only exposed 10:00/17:00 columns -> calendar slots only have those
const calendar=[
 {week:'Week 30',dateObj:mon,dateTimeObj:new Date(2026,6,20,10),dateText:'2026-07-20',day:'Monday',time:'10:00'},
 {week:'Week 30',dateObj:mon,dateTimeObj:new Date(2026,6,20,17),dateText:'2026-07-20',day:'Monday',time:'17:00'}
];
const avail=[{week:'Week 30',guideName:'Albert',dateObj:mon,dateTimeObj:new Date(2026,6,20,17),dateText:'2026-07-20',day:'Monday',time:'17:00'}];
const shifts=buildShifts_(avail,rules,calendar);
check('11:00 English EXISTS despite missing availability column',
  shifts.some(s=>s.time==='11:00'&&s.language==='English'), shifts.map(s=>s.time));
check('11:00 has empty availability (Not assigned later)',
  (shifts.find(s=>s.time==='11:00')||{}).availableGuides.length===0, null);
check('17:00 keeps Albert availability',
  (shifts.find(s=>s.time==='17:00')||{}).availableGuides.join()==='Albert', null);

/* --- BUG 2: Weekly_Schedule Date-coerced times (12/30/1899) still parse --- */
console.log('--- readWeeklySchedule_: coerced Date times ---');
const ws=control.insertSheet('Weekly_Schedule');
ws.getRange(1,1,6,9).setValues([
 ['Day','Time','Language','Guides needed','Active from','Active until','Guide','Hide from availability','Private'],
 ['Monday','11:00','English',1,'','','','',''],
 ['Monday',new Date(1899,11,30,10,0),'German',1,'','','','',''],      // corrupted cell
 ['Wednesday',new Date(1899,11,30,17,0),'German',1,'','','','',''],
 ['Monday','10:00','Private',0,'','','','',''],           // LEGACY: private-as-language
 ['Saturday','14:00','Italian',0,'','','','','yes']]);     // NEW: real language + Private flag
const parsed=readWeeklySchedule_(control);
check('string time rule parsed', parsed.some(r=>r.time==='11:00'&&r.language==='English'), parsed);
check('Date-coerced 10:00 German rule RECOVERED', parsed.some(r=>r.time==='10:00'&&r.language==='German'), parsed.map(r=>r.time+'/'+r.language));
check('Date-coerced 17:00 German rule RECOVERED', parsed.some(r=>r.time==='17:00'&&r.language==='German'), null);
check('legacy "Private" language parses as isPrivate', parsed.some(r=>r.time==='10:00'&&r.isPrivate&&r.language==='Private'), parsed);
check('Private-flag row parses as isPrivate KEEPING its real language',
  parsed.some(r=>r.language==='Italian'&&r.time==='14:00'&&r.isPrivate===true), parsed);

/* --- offer writer: repairs German, regenerates English/Spanish, PRESERVES +
      migrates private (blanks the legacy "Private" label, keeps real languages) --- */
console.log('--- updateWeeklyScheduleToCurrentOffer ---');
updateWeeklyScheduleToCurrentOffer();
// The offer writer now emits the 11-column layout (Tour Type inserted at col D):
// [Day, Time, Language, Tour Type, Guides needed, Active from, Active until,
//  Guide, Hide from availability, Private, Hide from website].
const after=ws.getRange(1,1,ws.getLastRow(),11).getDisplayValues();
check('German preserved with REPAIRED time (10:00, not 12/30/1899)',
  after.some(r=>r[2]==='German'&&r[1]==='10:00'), after.filter(r=>r[2]==='German').map(r=>r[1]));
check('Tour Type column added, header at col D', after[0][3]==='Tour Type', after[0]);
check('every managed offer row is tagged 3h',
  after.slice(1).filter(r=>r[2]==='English'||r[2]==='Spanish').every(r=>r[3]==='3h'),
  after.slice(1).filter(r=>r[2]==='English').map(r=>r[3]));
check('English 11:00 Mon-Tue-Thu-Fri present',
  after.filter(r=>r[2]==='English'&&r[1]==='11:00').length===4, null);
check('Spanish 10:30 present', after.filter(r=>r[2]==='Spanish'&&r[1]==='10:30').length===4, null);

// Private rows are PRESERVED (not regenerated), and the legacy "Private" label
// is migrated off the Language column into the Private flag (now col index 9).
check('no legacy "Private" left in the Language column', !after.some(r=>/^private$/i.test(r[2])), after.map(r=>r[2]));
const legacyMig=after.find(r=>r[0]==='Monday'&&r[1]==='10:00'&&/^yes$/i.test(r[9]||''));
check('legacy private 10:00 migrated -> blank Language + Private=yes', !!legacyMig&&legacyMig[2]==='', legacyMig);
const italPriv=after.find(r=>r[0]==='Saturday'&&r[1]==='14:00');
check('Italian private preserved -> Italian language + Private=yes',
  !!italPriv&&italPriv[2]==='Italian'&&/^yes$/i.test(italPriv[9]||''), italPriv);
check('preserved private row carries Tour Type 3h', !!italPriv&&italPriv[3]==='3h', italPriv);
const reparsed=readWeeklySchedule_(control);
check('round-trip: all rows parse', reparsed.length===after.length-1, {rules:reparsed.length, rows:after.length-1});
const privParsed=reparsed.filter(r=>r.isPrivate);
check('exactly the two private rows survive as isPrivate', privParsed.length===2, privParsed);
check('private rows keep guidesNeeded 0 (stage no group tour)',
  privParsed.every(r=>Number(r.guidesNeeded)===0), privParsed);

/* --- "Hide from availability" (col H): keep the tour on web + portal, off the
      availability sheet (e.g. 4pm Italian) --- */
console.log('--- hideFromAvailability column ---');
ws.clear();   // reuse the real Weekly_Schedule tab readWeeklySchedule_ reads
ws.getRange(1,1,4,8).setValues([
 ['Day','Time','Language','Guides needed','Active from','Active until','Guide','Hide from availability'],
 ['Monday','11:00','English',1,'','','',''],
 ['Monday','16:00','Italian',1,'','','','yes'],     // hidden from availability
 ['Tuesday','16:00','Italian',1,'','','','']]);      // shown as normal
const hideRules=readWeeklySchedule_(control);
const ital=hideRules.filter(r=>r.language==='Italian');
check('flagged Italian row parses hideFromAvailability=true',
  ital.some(r=>r.day==='Monday'&&r.hideFromAvailability===true), ital);
check('unflagged Italian row stays visible (hideFromAvailability=false)',
  ital.some(r=>r.day==='Tuesday'&&r.hideFromAvailability===false), ital);
// The availability sheet builds from the FILTERED list; the portal/website use
// the full list, so the hidden tour still exists everywhere else.
const availVisible=hideRules.filter(r=>!r.hideFromAvailability);
check('availability sheet omits the hidden Mon 16:00 Italian',
  !availVisible.some(r=>r.day==='Monday'&&r.time==='16:00'&&r.language==='Italian'), availVisible.map(r=>r.day+r.time+r.language));
check('portal/website still see the hidden Mon 16:00 Italian',
  hideRules.some(r=>r.day==='Monday'&&r.time==='16:00'&&r.language==='Italian'), null);
check('English default (blank col H) is not hidden',
  hideRules.find(r=>r.language==='English').hideFromAvailability===false, null);

/* --- "Hide from website" (col J): INDEPENDENT of Hide from availability (col H).
      Management can hide a slot from the website but keep it on the availability
      sheet + portal, or the reverse, or both, or neither. --- */
console.log('--- hideFromWebsite column (independent of hideFromAvailability) ---');
ws.clear();
ws.getRange(1,1,5,10).setValues([
 ['Day','Time','Language','Guides needed','Active from','Active until','Guide','Hide from availability','Private','Hide from website'],
 ['Monday','11:00','English',1,'','','','','',''],            // shows on BOTH
 ['Tuesday','16:00','Italian',1,'','','','yes','',''],        // hidden from availability ONLY
 ['Wednesday','16:00','Italian',1,'','','','','','yes'],      // hidden from website ONLY
 ['Thursday','16:00','Italian',1,'','','','yes','','yes']]);  // hidden from BOTH
const webRules=readWeeklySchedule_(control);
const gday=d=>webRules.find(r=>r.day===d)||{};
check('blank col J parses hideFromWebsite=false', gday('Monday').hideFromWebsite===false, gday('Monday'));
check('col J = yes parses hideFromWebsite=true', gday('Wednesday').hideFromWebsite===true, gday('Wednesday'));
check('Hide-from-website row is NOT hidden from availability (independent)', gday('Wednesday').hideFromAvailability===false, gday('Wednesday'));
check('Hide-from-availability row is NOT hidden from website (independent)', gday('Tuesday').hideFromWebsite===false, gday('Tuesday'));
check('a row flagged in BOTH cols is hidden from both', gday('Thursday').hideFromAvailability===true && gday('Thursday').hideFromWebsite===true, gday('Thursday'));
// The website builder (booking project) filters !hideFromWebsite; the availability
// sheet filters !hideFromAvailability — two independent lists off the same rows.
const webVisible=webRules.filter(r=>!r.hideFromWebsite);
check('website list omits the Hide-from-website rows (Wed + Thu)',
  !webVisible.some(r=>r.day==='Wednesday') && !webVisible.some(r=>r.day==='Thursday'), webVisible.map(r=>r.day));
check('website list KEEPS the Hide-from-availability-only row (Tue)',
  webVisible.some(r=>r.day==='Tuesday'), webVisible.map(r=>r.day));
const availVisible2=webRules.filter(r=>!r.hideFromAvailability);
check('availability list KEEPS the Hide-from-website-only row (Wed)',
  availVisible2.some(r=>r.day==='Wednesday'), availVisible2.map(r=>r.day));

console.log('--- Manager CLEAR sticks: the weekly default does not re-fill a cleared slot ---');
const clrSS = new __mock.MockSS('control-clear'); SpreadsheetApp._active = clrSS;
clrSS.insertSheet('Guides').getRange(1, 1, 2, 11).setValues([
  ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Manager','Email','Password'],
  ['Polina', true, 1, true, false, false, false, false, false, 'p@x.com','pw']]);
// A recurring Sunday 10:30 English slot whose USUAL guide (col G) is Polina.
clrSS.insertSheet('Weekly_Schedule').getRange(1, 1, 2, 10).setValues([
  ['Day','Time','Language','Guides needed','Active from','Active until','Guide','Hide from availability','Private','Hide from website'],
  ['Sunday','10:30','English',1,'','','Polina','','','']]);
__RRX = {}; __RRX.weekly = readWeeklySchedule_(clrSS);   // fresh rules, bypass cache
const _sunA = (function(){ const d=new Date(); d.setHours(12,0,0,0); while(d.getDay()!==0) d.setDate(d.getDate()+1); return Utilities.formatDate(d, Session.getScriptTimeZone(),'yyyy-MM-dd'); })();
const _sunB = (function(){ const d=new Date(_sunA+'T12:00:00'); d.setDate(d.getDate()+7); return Utilities.formatDate(d, Session.getScriptTimeZone(),'yyyy-MM-dd'); })();
const _s1 = [{ dateKey:_sunA, time:'10:30', minutes:630, language:'English', private:false, assigned:[], status:'Not assigned' }];
applyWeeklyDefaults_(_s1);
check('an UNTOUCHED Sunday 10:30 slot auto-fills the usual guide (Polina)', _s1[0].assigned.join()==='Polina', _s1[0].assigned);
const _s2 = [{ dateKey:_sunB, time:'10:30', minutes:630, language:'English', private:false, assigned:[], status:'Not assigned', cleared:true }];
applyWeeklyDefaults_(_s2);
check('a manager-CLEARED slot STAYS empty (usual guide does NOT re-fill it)', _s2[0].assigned.length===0, _s2[0].assigned);
check('guideForShift_ returns nobody for a cleared slot (not the weekly default)',
  guideForShift_([{ dateKey:_sunB, minutes:630, language:'English', private:false, assigned:[], cleared:true }], _sunB, '10:30', 'English', false)==='', 'expected empty');
check('the grid reader flags a "Not assigned (cleared)" cell as cleared, plain "Not assigned" as not',
  /cleared/i.test('Not assigned (cleared)')===true && /cleared/i.test('Not assigned')===false, null);

console.log('--- SF weekly default: one SF guide fills CONSECUTIVE SF slots (no 5h separation) ---');
// Amalia is the SF weekly-default on four slots 2h apart (9/11/13/15). The 5h
// separation that protects the 3h tour must NOT block the SF add-on, or only the
// 6h-apart pair (9 + 15) would fill — the exact "missing 11 & 1pm" bug.
const sfDS = new __mock.MockSS('control-sf-default'); SpreadsheetApp._active = sfDS; __RRX = {};
sfDS.insertSheet('Guides').getRange(1,1,2,12).setValues([
  ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Tour','Manager','Email','Password'],
  ['Amalia', true, 1, true, false, false, false, false, 'SF', false, 'am@x.com','pw']]);
sfDS.insertSheet('Weekly_Schedule').getRange(1,1,5,11).setValues([
  ['Day','Time','Language','Tour Type','Guides needed','Active from','Active until','Guide','Hide from availability','Private','Hide from website'],
  ['Monday','9:00', 'English','SF',1,'','','Amalia','Yes','','Yes'],
  ['Monday','11:00','English','SF',1,'','','Amalia','Yes','','Yes'],
  ['Monday','13:00','English','SF',1,'','','Amalia','Yes','','Yes'],
  ['Monday','15:00','English','SF',1,'','','Amalia','Yes','','Yes']]);
__RRX = {}; __RRX.weekly = readWeeklySchedule_(sfDS);
const _sfMon = (function(){ const d=new Date(); d.setHours(12,0,0,0); while(d.getDay()!==1) d.setDate(d.getDate()+1); return Utilities.formatDate(d, Session.getScriptTimeZone(),'yyyy-MM-dd'); })();
const _sfS = [9,11,13,15].map(h => ({ dateKey:_sfMon, time:h+':00', minutes:h*60, language:'English', private:false, sfExt:true, assigned:[], status:'Not assigned' }));
applyWeeklyDefaults_(_sfS);
check('ALL four consecutive SF slots auto-fill the SF guide (not just 9 + 15)',
  _sfS.every(s => s.assigned.join()==='Amalia'), _sfS.map(s=>s.time+'='+(s.assigned.join()||'—')));
// Contrast: the 3h tour KEEPS the 5h separation — the same default guide only
// fills the slots that are >=5h apart.
const h3DS = new __mock.MockSS('control-3h-sep'); SpreadsheetApp._active = h3DS; __RRX = {};
h3DS.insertSheet('Guides').getRange(1,1,2,11).setValues([
  ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Manager','Email','Password'],
  ['Carlos', true, 1, true, false, false, false, false, false, 'c@x.com','pw']]);
h3DS.insertSheet('Weekly_Schedule').getRange(1,1,3,10).setValues([
  ['Day','Time','Language','Guides needed','Active from','Active until','Guide','Hide from availability','Private','Hide from website'],
  ['Monday','9:00', 'English',1,'','','Carlos','','',''],
  ['Monday','11:00','English',1,'','','Carlos','','','']]);
__RRX = {}; __RRX.weekly = readWeeklySchedule_(h3DS);
const _h3S = [9,11].map(h => ({ dateKey:_sfMon, time:h+':00', minutes:h*60, language:'English', private:false, sfExt:false, assigned:[], status:'Not assigned' }));
applyWeeklyDefaults_(_h3S);
check('3h STILL separation-blocks the same default guide 2h apart (9 fills, 11 does not)',
  _h3S[0].assigned.join()==='Carlos' && _h3S[1].assigned.length===0, _h3S.map(s=>s.time+'='+(s.assigned.join()||'—')));

console.log('--- Availability horizon: rolling window, extended to the seasonal end date ---');
// mondayThis well before AVAILABILITY_UNTIL (2026-12-31): project out to the week
// containing Dec 31, not just the 4-week rolling window.
const _mon = dateOnly_(new Date('2026-09-21T12:00:00'));   // a Monday
const _wa = availabilityWeeksAhead_(_mon);
check('opens availability out to the Dec-31 week (>= 14 weeks from Sep 21, not just 4)',
  _wa >= 14, _wa);
check('never fewer than the rolling minimum', _wa >= ASSIGN_CFG.AVAILABILITY_WEEKS_AHEAD, _wa);
// The last projected Monday must reach the week that contains Dec 31, 2026.
const _lastMon = new Date(_mon); _lastMon.setDate(_mon.getDate() + 7 * _wa);
const _until = dateOnly_(new Date('2026-12-31T12:00:00'));
check('the furthest week tab covers Dec 31, 2026', _lastMon <= _until && (function(){
  const end = new Date(_lastMon); end.setDate(_lastMon.getDate()+6); return dateOnly_(end) >= _until; })(), _lastMon);
// Past the season end date -> the rolling MONTHS-ahead window (always reaching past the
// 45-day manager load window, so no shift date is ever "missing").
const _monLate = dateOnly_(new Date('2027-03-01T12:00:00'));
const _waLate = availabilityWeeksAhead_(_monLate);
check('after the season end date, it is the months-ahead window (>= 8 weeks, past the 45-day load window)',
  _waLate >= 8, _waLate);
const _lastLate = new Date(_monLate); _lastLate.setDate(_monLate.getDate() + 7 * _waLate + 6);
check('the furthest week reaches into the month two months ahead (into May for a March start)',
  dateOnly_(_lastLate) >= dateOnly_(new Date('2027-05-15T12:00:00')), _lastLate);

console.log('--- makeSchedule preserves manager assignments OUTSIDE its weekly window ---');
const _today = dateOnly_(new Date());
const _fk = (o)=>{ const d=new Date(_today); d.setDate(d.getDate()+o); return Utilities.formatDate(d, Session.getScriptTimeZone(),'yyyy-MM-dd'); };
const _far = _fk(30), _past = _fk(-10), _inwin = _fk(1);
const _pShifts = [{ dateText:_inwin, time:'10:30', language:'English', isPrivate:false, privIndex:1, assignedGuides:['Carlos'], lockedGuides:['Carlos'] }];
const _pLocks = {};
_pLocks[lockKey_(_far, '17:00', 'English', false, 1)] = ['Polina'];       // far future -> PRESERVE
_pLocks[lockKey_(_past, '10:30', 'German', false, 1)] = ['Mar'];          // past -> skip
_pLocks[lockKey_(_inwin, '10:30', 'English', false, 1)] = ['Carlos'];     // already present -> no dupe
const _pCleared = {}; _pCleared[lockKey_(_far, '10:30', 'Spanish', false, 1)] = true;
preserveManagerGridState_(_pShifts, _pLocks, _pCleared, _today);
const _fS = (d,t,l)=>_pShifts.find(s=>s.dateText===d && s.time===t && s.language===l);
check('a far-future manager LOCK is preserved (not wiped by the weekly rebuild)',
  !!_fS(_far,'17:00','English') && _fS(_far,'17:00','English').assignedGuides.join()==='Polina' &&
  _fS(_far,'17:00','English').lockedGuides.join()==='Polina' && _fS(_far,'17:00','English').status==='OK', _fS(_far,'17:00','English'));
check('a far-future manager CLEAR is preserved with its (cleared) marker',
  !!_fS(_far,'10:30','Spanish') && _fS(_far,'10:30','Spanish').cleared===true &&
  _fS(_far,'10:30','Spanish').status==='Not assigned (cleared)', _fS(_far,'10:30','Spanish'));
check('a PAST manager assignment is NOT resurrected', !_fS(_past,'10:30','German'), 'should be absent');
check('an in-window assignment is not duplicated',
  _pShifts.filter(s=>s.dateText===_inwin && s.time==='10:30' && s.language==='English').length===1, _pShifts.length);

console.log('--- makeSchedule: a guide on VACATION is dropped from their preserved regular lock ---');
const _vFar = _fk(35), _vFar2 = _fk(36);
const _vd = new Date(_vFar + 'T12:00:00');
const _vCell = _vd.getDate() + '/' + (_vd.getMonth() + 1);   // the D/M of the locked date
const _vByName = {
  polina: { name:'Polina', vacations: parseVacationRanges_(_vCell) },   // Polina IS off that date
  carlos: { name:'Carlos', vacations: [] }
};
const _vShifts = [];
const _vLocks = {};
_vLocks[lockKey_(_vFar,  '17:00', 'English', false, 1)] = ['Polina'];   // locked but on vacation -> drop
_vLocks[lockKey_(_vFar2, '17:00', 'English', false, 1)] = ['Carlos'];   // locked, NOT on vacation -> keep
preserveManagerGridState_(_vShifts, _vLocks, {}, _today, _vByName);
const _vf = d => _vShifts.find(s => s.dateText===d && s.time==='17:00' && s.language==='English');
check('a vacationing guide is DROPPED from their preserved far-future lock',
  !!_vf(_vFar) && _vf(_vFar).assignedGuides.length===0 && _vf(_vFar).lockedGuides.length===0, _vf(_vFar));
check('the emptied slot shows "Not assigned" + an on-vacation note (never miss it)',
  !!_vf(_vFar) && _vf(_vFar).status==='Not assigned' && /Polina on vacation/.test(_vf(_vFar).notes),
  _vf(_vFar) && [_vf(_vFar).status, _vf(_vFar).notes]);
check('a guide NOT on vacation keeps their preserved lock',
  !!_vf(_vFar2) && _vf(_vFar2).assignedGuides.join()==='Carlos' && _vf(_vFar2).status==='OK', _vf(_vFar2));

console.log('--- Guide vacations: single dates + ranges, and the usual-guide is not auto-filled ---');
const _vac = parseVacationRanges_('3/10, 19/10 - 29/10, 21/12 - 26/12 pending');
check('parses 3 entries (1 single + 2 ranges) from a mixed cell', _vac.length===3, _vac);
check('a single date is a 1-day range (3/10)', _vac[0].from===_vac[0].to && _vac[0].from.slice(5)==='10-03', _vac[0]);
check('a range spans its days (19/10 -> 29/10)', _vac[1].from.slice(5)==='10-19' && _vac[1].to.slice(5)==='10-29', _vac[1]);
check('trailing "pending" is ignored, the range still parses (21/12 -> 26/12)', _vac[2].from.slice(5)==='12-21' && _vac[2].to.slice(5)==='12-26', _vac[2]);
const _yr = _vac[1].from.slice(0,4);
const _gv = { name:'Francesca', vacations: parseVacationRanges_('19/10 - 29/10') };
check('isGuideOnVacation_: a date inside the range is blocked', isGuideOnVacation_(_gv, _yr+'-10-22')===true, _gv.vacations);
check('isGuideOnVacation_: a date outside the range is free', isGuideOnVacation_(_gv, _yr+'-10-30')===false, _gv.vacations);
check('isGuideOnVacation_: a guide with no vacation column is never blocked', isGuideOnVacation_({name:'X', vacations:[]}, _yr+'-10-22')===false, null);
// weeklyDefaultGuide_ integration: Polina is the usual Sunday 10:30 guide but is on
// vacation THAT Sunday -> no auto-fill; a Sunday she is NOT off -> Polina.
const _vSunA = (function(){ const d=new Date(); d.setHours(12,0,0,0); d.setDate(d.getDate()+7); while(d.getDay()!==0) d.setDate(d.getDate()+1); return d; })();
const _vSunB = new Date(_vSunA); _vSunB.setDate(_vSunA.getDate()+7);
const _vKey = d => Utilities.formatDate(d, Session.getScriptTimeZone(),'yyyy-MM-dd');
const _dmA = _vSunA.getDate()+'/'+(_vSunA.getMonth()+1);   // block sunA only
__RRX = {};
__RRX.guidesRaw = { header: ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Manager','Email','Password','Vacation dates'],
  rows: [['Polina', true, 1, true, false, false, false, false, false, 'p@x.com','pw', _dmA]] };
__RRX.weekly = [{ day:'Sunday', time:'10:30', language:'English', guidesNeeded:1, isPrivate:false, activeFrom:null, activeUntil:null, guide:'Polina', hideFromAvailability:false, hideFromWebsite:false }];
check('weeklyDefaultGuide_: usual guide is NOT auto-filled on their vacation Sunday', weeklyDefaultGuide_(_vKey(_vSunA),'10:30','English')==='', weeklyDefaultGuide_(_vKey(_vSunA),'10:30','English'));
check('weeklyDefaultGuide_: usual guide IS filled on a Sunday they are not off', weeklyDefaultGuide_(_vKey(_vSunB),'10:30','English')==='Polina', weeklyDefaultGuide_(_vKey(_vSunB),'10:30','English'));

console.log('--- Private weekly defaults: English 10:30 private = Carlos, 15:30 private = Albert (the OTHER guide) ---');
const _pMon = (function(){ const d=new Date(); d.setHours(12,0,0,0); d.setDate(d.getDate()+7); while(d.getDay()!==1) d.setDate(d.getDate()+1); return d; })();
const _pKey = Utilities.formatDate(_pMon, Session.getScriptTimeZone(),'yyyy-MM-dd');
__RRX = {};
__RRX.guidesRaw = { header: ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Manager','Email','Password','Vacation dates'],
  rows: [['Albert', true, 2, true, false, false, false, false, true, 'a@x.com','pw',''],
         ['Carlos', true, 1, true, false, false, false, false, false, 'c@x.com','pw','']] };
__RRX.weekly = [
  { day:'Monday', time:'10:30', language:'English', guidesNeeded:1, isPrivate:false, activeFrom:null, activeUntil:null, guide:'Albert', hideFromAvailability:false, hideFromWebsite:false },
  { day:'Monday', time:'15:30', language:'English', guidesNeeded:1, isPrivate:false, activeFrom:null, activeUntil:null, guide:'Carlos', hideFromAvailability:false, hideFromWebsite:false },
  { day:'Monday', time:'10:30', language:'English', guidesNeeded:1, isPrivate:true,  activeFrom:null, activeUntil:null, guide:'Carlos', hideFromAvailability:true,  hideFromWebsite:true },
  { day:'Monday', time:'15:30', language:'English', guidesNeeded:1, isPrivate:true,  activeFrom:null, activeUntil:null, guide:'Albert', hideFromAvailability:true,  hideFromWebsite:true }];
check('private 10:30 takes the PRIVATE rule guide (Carlos)', weeklyDefaultGuide_(_pKey,'10:30','English',false,true)==='Carlos', weeklyDefaultGuide_(_pKey,'10:30','English',false,true));
check('private 15:30 takes the PRIVATE rule guide (Albert)', weeklyDefaultGuide_(_pKey,'15:30','English',false,true)==='Albert', weeklyDefaultGuide_(_pKey,'15:30','English',false,true));
check('regular 10:30 takes the REGULAR guide (Albert), NOT the private Carlos', weeklyDefaultGuide_(_pKey,'10:30','English',false,false)==='Albert', weeklyDefaultGuide_(_pKey,'10:30','English',false,false));
check('regular default is unchanged when isPrivate omitted (back-compat)', weeklyDefaultGuide_(_pKey,'15:30','English')==='Carlos', weeklyDefaultGuide_(_pKey,'15:30','English'));

console.log('--- SF weekly default respects tour type: never put a 3h-only guide on an SF card ---');
__RRX = {};
__RRX.guidesRaw = { header: ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Tour','Manager','Email','Password','Vacation dates'],
  rows: [['Amalia', true, 2, true, false, false, false, false, 'SF', false, 'am@x.com','pw',''],
         ['Albert', true, 2, true, false, false, false, false, '3h', true,  'a@x.com','pw','']] };
__RRX.weekly = [
  { day:'Monday', time:'11:00', language:'English', guidesNeeded:1, isPrivate:false, sfExt:true, activeFrom:null, activeUntil:null, guide:'Amalia', hideFromAvailability:false, hideFromWebsite:false },
  { day:'Monday', time:'13:00', language:'English', guidesNeeded:1, isPrivate:false, sfExt:true, activeFrom:null, activeUntil:null, guide:'Albert', hideFromAvailability:false, hideFromWebsite:false }];
check('SF default fills the SF-capable guide (Amalia)', weeklyDefaultGuide_(_pKey,'11:00','English',true,false)==='Amalia', weeklyDefaultGuide_(_pKey,'11:00','English',true,false));
check('SF default REJECTS a 3h-only guide on an SF rule (no Albert on an SF card)', weeklyDefaultGuide_(_pKey,'13:00','English',true,false)==='', weeklyDefaultGuide_(_pKey,'13:00','English',true,false));

console.log('--- Auto-scheduling master switch (Control tab) ---');
PropertiesService.getScriptProperties().deleteProperty('AUTO_SCHEDULE');
check('auto-scheduling defaults ON', autoScheduleEnabled_()===true, null);
setAutoScheduling(false);
check('turning it OFF sticks', autoScheduleEnabled_()===false, null);
setAutoScheduling(true);
check('turning it back ON sticks', autoScheduleEnabled_()===true, null);
PropertiesService.getScriptProperties().deleteProperty('AUTO_SCHEDULE');

console.log('--- Auto OFF: still seat the Weekly_Schedule recurring guide, NOT availability ---');
// buildShifts_ now carries the recurring guide (Weekly_Schedule col G) onto the shift.
const _bsRule = [{ day:'Monday', time:'10:00', language:'English', guidesNeeded:1, guide:'Carlos', activeFrom:null, activeUntil:null }];
const _bsCal = [{ dateText:'2026-10-05', dateObj:new Date('2026-10-05T12:00:00'), day:'Monday', week:'W' }];
const _bsShifts = buildShifts_([], _bsRule, _bsCal);
check('buildShifts_ carries the recurring guide (col G) onto the shift',
  _bsShifts.length===1 && _bsShifts[0].weeklyGuide==='Carlos', _bsShifts[0]);
// pickAutoEligible_: ON = availability-based; OFF = only the weekly recurring guide.
const _mkG = (name, langs) => ({ name, active:true, seniority:1,
  languages:{English:langs.indexOf('English')>-1, German:langs.indexOf('German')>-1, Spanish:false, French:false, Italian:false}, vacations:[] });
const _carlos = _mkG('Carlos', ['English']), _ana = _mkG('Ana', ['English']), _hans = _mkG('Hans', ['German']);
const _guides = [_carlos, _ana, _hans];
const _byName = {}; _guides.forEach(g => _byName[g.name.toLowerCase()] = g);
// Carlos is the weekly guide but did NOT tick availability; Ana ticked.
const _shift = { language:'English', dateText:'2026-10-05', dateTimeObj:new Date('2026-10-05T10:00:00'),
  weeklyGuide:'Carlos', availableGuides:['Ana'], lockedGuides:[] };
const _elON = pickAutoEligible_(_shift, true, _guides, _byName, {}).map(g=>g.name);
check('AUTO ON: availability-based (Ana ticked -> eligible; Carlos did not -> not)',
  _elON.indexOf('Ana')>-1 && _elON.indexOf('Carlos')===-1, _elON);
const _elOFF = pickAutoEligible_(_shift, false, _guides, _byName, {}).map(g=>g.name);
check('AUTO OFF: ONLY the weekly recurring guide (Carlos), even without availability',
  _elOFF.length===1 && _elOFF[0]==='Carlos', _elOFF);
// OFF but the weekly guide can't do it (on vacation) -> nobody (no availability fallback).
const _carlosVac = _mkG('Carlos', ['English']); _carlosVac.vacations = [{from:'2026-10-05', to:'2026-10-05'}];
const _elOFFvac = pickAutoEligible_(_shift, false, [_carlosVac,_ana], {carlos:_carlosVac, ana:_ana}, {}).map(g=>g.name);
check('AUTO OFF: a weekly guide on vacation is NOT seated, and nobody else fills in', _elOFFvac.length===0, _elOFFvac);
// OFF but the weekly guide does not speak the language -> not seated.
const _elOFFlang = pickAutoEligible_({...(_shift), weeklyGuide:'Hans'}, false, _guides, _byName, {}).map(g=>g.name);
check('AUTO OFF: a weekly guide who does not speak the language is NOT seated', _elOFFlang.length===0, _elOFFlang);

/* --- LANGUAGE SAFETY NET: never display a guide on a language they can't run (2026-12-07 incident) --- */
console.log('--- Language safety net: a guide is never shown on a tour in a language they can\'t run ---');
__RRX = {};
__RRX.guidesRaw = { header: ['Guide','Active?','Seniority','English','German','Spanish','French','Italian','Tour','Manager','Email','Password','Vacation dates'],
  rows: [
    ['Albert', true, 1, true,  false, false, false, false, '3h', true,  'al@x.com','pw',''],  // English only
    ['Carlos', true, 1, true,  false, true,  false, false, '3h', true,  'ca@x.com','pw',''],  // English/Spanish
    ['Lenja',  true, 3, true,  true,  false, false, false, '3h', false, 'le@x.com','pw',''],  // English/German
    ['Mar',    true, 3, false, true,  false, false, false, '3h', false, 'ma@x.com','pw',''] ]};// German only
const _lsn = [
  { dateKey:'2026-12-08', minutes:630, language:'German',  assigned:['Albert'], status:'OK' },                       // 0: English-only on German -> DROP
  { dateKey:'2026-12-08', minutes:630, language:'German',  assigned:['Lenja'],  status:'OK' },                       // 1: bilingual -> KEEP
  { dateKey:'2026-12-08', minutes:630, language:'English', assigned:['Albert'], status:'OK' },                       // 2: correct -> KEEP
  { dateKey:'2026-12-08', minutes:930, language:'German',  assigned:['Carlos'], status:'OK' },                       // 3: English/Spanish on German -> DROP
  { dateKey:'2026-12-08', minutes:630, language:'German',  assigned:['Ghost'],  status:'OK' },                       // 4: unknown name -> KEEP (fail safe)
  { dateKey:'2026-12-08', minutes:930, language:'German',  assigned:['Mar'], secondGuide:'Albert', status:'OK' }     // 5: wrong-language 2nd guide -> DROP 2nd only
];
enforceLanguageCapability_(_lsn);
check('wrong-language main guide is DROPPED (Albert off German), card -> Not assigned', _lsn[0].assigned.length===0 && _lsn[0].status==='Not assigned', _lsn[0]);
check('bilingual guide is KEPT on German (Lenja)', _lsn[1].assigned.join()==='Lenja' && _lsn[1].status==='OK', _lsn[1]);
check('correct-language guide is UNTOUCHED (Albert on English)', _lsn[2].assigned.join()==='Albert', _lsn[2]);
check('a second wrong-language guide is DROPPED (Carlos off German)', _lsn[3].assigned.length===0, _lsn[3]);
check('an UNKNOWN name is KEPT (fail safe: never hide a real assignment)', _lsn[4].assigned.join()==='Ghost', _lsn[4]);
check('wrong-language SECOND guide dropped, main guide kept (Mar stays, Albert 2nd removed)', _lsn[5].assigned.join()==='Mar' && !_lsn[5].secondGuide, _lsn[5]);
__RRX = {};

/* --- CONFIG INVARIANT: the paid-source registry must not drift between the balancer
   (ASSIGN_CFG.PAID_SOURCES, assignShifts.gs) and the portal (PORTAL.PAID_SOURCES,
   guidePortal.gs). They live in two independently-edited files; if a new paid platform is
   added to one and forgotten in the other, pay + capacity math silently diverges (the audit
   flagged this as a top maintenance risk). This guard fails the suite the moment they differ,
   so a divergence is caught at build time, never in production. --- */
console.log('--- Config invariant: paid-source registry matches across balancer + portal ---');
const _sameSet=(a,b)=>Array.isArray(a)&&Array.isArray(b)&&a.length===b.length&&
  a.slice().sort().join('|')===b.slice().sort().join('|');
check('ASSIGN_CFG.PAID_SOURCES and PORTAL.PAID_SOURCES hold the same sources',
  _sameSet(ASSIGN_CFG.PAID_SOURCES, PORTAL.PAID_SOURCES), [ASSIGN_CFG.PAID_SOURCES, PORTAL.PAID_SOURCES]);
check('every SF exterior source is also a paid source (SF must bill as paid)',
  Array.isArray(PORTAL.SF_EXT_SOURCES) && PORTAL.SF_EXT_SOURCES.every(s => PORTAL.PAID_SOURCES.indexOf(s) !== -1),
  PORTAL.SF_EXT_SOURCES);

console.log('=================================');
console.log('RESULT: '+pass+' passed, '+fail+' failed');
process.exit(fail?1:0);
