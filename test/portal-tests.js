/* ===== Guide portal client logic: pending-assignment overlay =====
   Extracts the REAL functions from guide/index.html (no copy, no drift) and
   proves the "reverts to the old guide" bug is fixed: a stale server read that
   still shows the old guide can never undo the assignment you just made. */
const fs = require('fs');
const path = require('path');

let pass = 0, fail = 0;
const check = (l, c, g) => { if (c) { pass++; console.log('PASS  ' + l); } else { fail++; console.log('FAIL  ' + l + '  (got: ' + JSON.stringify(g) + ')'); } };

const html = fs.readFileSync(path.join(__dirname, '..', 'guide', 'index.html'), 'utf8');
const start = html.indexOf('const PENDING_TTL = 90000;');
const end = html.indexOf('function renderAll(r){');
if (start < 0 || end < 0) { console.error('Could not locate the pending-assignment block in guide/index.html'); process.exit(1); }
const block = html.slice(start, end);
// A minimal localStorage so the persist-across-reload logic is exercised.
const LS = {}; global.localStorage = { getItem: k => (k in LS ? LS[k] : null), setItem: (k, v) => { LS[k] = String(v); }, removeItem: k => { delete LS[k]; } };
// Run the extracted block in its own scope and expose the functions for testing.
const A = (new Function(block + '\n;return { shiftIdKey, setPendingAssign, applyPendingAssigns, loadPending, pending: () => PENDING_ASSIGN };'))();

console.log('--- Pending assignment SURVIVES a full page reload (persisted) ---');
A.setPendingAssign({ dateKey: '2026-08-10', time: '17:00', language: 'English', isPrivate: '' }, 'Carlos');
const reloaded = A.loadPending();   // what a freshly reloaded page would read back
check('the just-assigned guide is still remembered after a reload', reloaded['2026-08-10|17:00|English|R'] && reloaded['2026-08-10|17:00|English|R'].guide === 'Carlos', reloaded);
check('an expired pending is dropped on reload', (function(){ LS['rr_pending'] = JSON.stringify({ x: { guide: 'Old', until: Date.now() - 1 } }); return Object.keys(A.loadPending()).length === 0; })(), null);
delete A.pending()['2026-08-10|17:00|English|R']; LS['rr_pending'] = '{}';   // reset for the flip-flop tests below

console.log('--- The save payload carries children (so the ledger records them) ---');
check('the save payload sends children in each booking', /children:\s*b\.children/.test(html), null);

console.log('--- esc() escapes the single quote so an apostrophe name cannot break check-in ---');
// A guest like O'Brien used to break the single-quoted data-mv attribute, so JSON.parse
// threw in bindTours and the MANAGER's check-in buttons never got a handler ("click, no
// reaction"). esc must escape ' so the attribute stays intact.
const esc = eval('(' + html.split('const esc = ')[1].split(/;\r?\n/)[0] + ')');
check("esc escapes the single quote (O'Brien -> O&#39;Brien)", esc("O'Brien") === "O&#39;Brien", esc("O'Brien"));
check('an apostrophe name yields a data-mv payload with NO raw single quote', esc(JSON.stringify({ name: "O'Brien", bookingId: "X" })).indexOf("'") === -1, null);
check('esc still escapes the other HTML-significant chars', esc('a<b>&"c') === 'a&lt;b&gt;&amp;&quot;c', esc('a<b>&"c'));
// Defense in depth: even a malformed data attribute must not abort handler binding.
check('the move-box JSON.parse is guarded (cannot kill check-in binding)', /let info; try\{ info=JSON\.parse\(box\.dataset\.mv\); \}catch\(e\)\{ return; \}/.test(html), null);
check('the assign JSON.parse is guarded too', /let info; try\{ info=JSON\.parse\(sel\.dataset\.assign\); \}catch\(e\)\{ return; \}/.test(html), null);

console.log('--- A successful check-in is HELD so a stale read cannot flip it back (the check-in double-refresh) ---');
// applyPendingCheckins calls ckQueueLoad (defined later in the file); pass a stub.
const CK = (new Function('ckQueueLoad', block + '\n;return { setPendingCheckin, applyPendingCheckins, pendingCk: () => PENDING_CHECKIN };'))(() => []);
CK.setPendingCheckin('GYG1', '2026-09-15', 3);
const staleCk = { tours: [{ dateKey: '2026-09-15', bookings: [{ bookingId: 'GYG1', checked: false, checkedIn: 0 }] }], allTours: [] };
CK.applyPendingCheckins(staleCk);
check('a stale read showing NOT-checked is overridden to checked', staleCk.tours[0].bookings[0].checked === true, staleCk.tours[0].bookings[0]);
check('the held check-in count is restored on the stale read', staleCk.tours[0].bookings[0].checkedIn === 3, staleCk.tours[0].bookings[0].checkedIn);
// A correction DOWN must stick: after setting the count to 3, a stale read that still
// shows the OLD higher 5 is held to my 3, so the decrease isn't flipped back up (lets a
// guide/manager record who actually came). The hold is display-only + TTL'd; the saved
// ledger/feed value is the real record, so nothing is lost.
const corrDown = { tours: [{ dateKey: '2026-09-15', bookings: [{ bookingId: 'GYG1', checked: true, checkedIn: 5 }] }], allTours: [] };
CK.applyPendingCheckins(corrDown);
check('a correction DOWN is held through the settle window (not flipped back up)', corrDown.tours[0].bookings[0].checkedIn === 3, corrDown.tours[0].bookings[0].checkedIn);
check('the check-in button records the hold (setPendingCheckin on tap)', /setPendingCheckin\(b\.bookingId, t\.dateKey, n\)/.test(html), null);
check('a manager undo clears the hold (so undo is not fought)', /delete PENDING_CHECKIN\[b\.bookingId\+"\|"\+t\.dateKey\]/.test(html), null);

console.log('--- A count edit is PERSISTED (survives a hard reload), deduped per tour, dropped on confirm ---');
const qBlock = html.slice(html.indexOf('function ckQueueLoad()'), html.indexOf('function ckPending()'));
const Q = (new Function(qBlock + '\n;return { ckQueueLoad, ckEnqueueTour, ckDequeueTour };'))();
LS['rr_ckqueue'] = '[]';
const d1 = { dateKey: '2026-09-15', time: '10:00', language: 'English', bookings: [{ bookingId: 'B1', checked: true, checkedIn: 4 }] };
Q.ckEnqueueTour(d1);
Q.ckEnqueueTour(Object.assign({}, d1, { bookings: [{ bookingId: 'B1', checked: true, checkedIn: 2 }] }));   // a later tap on the SAME tour
const q1 = Q.ckQueueLoad();
check('rapid edits keep ONE queued entry per tour (the latest wins)', q1.length === 1 && q1[0].data.bookings[0].checkedIn === 2, q1.map(x => x.data.bookings[0].checkedIn));
check('the staged edit is persisted to localStorage (survives a hard reload)', JSON.parse(LS['rr_ckqueue']).length === 1, LS['rr_ckqueue']);
Q.ckDequeueTour(d1);   // server confirmed -> drop the safety copy for this tour
check("a confirmed save drops exactly that tour's queued copy", Q.ckQueueLoad().length === 0, Q.ckQueueLoad());
LS['rr_ckqueue'] = '[]';

console.log('--- Freshness indicator + manager window controls exist ---');
check('freshness element is in the page', /id="fresh"/.test(html), null);
check('setFresh runs on load (loading/ok/stale states)', /setFresh\("loading"\)/.test(html) && /setFresh\("ok"/.test(html) && /setFresh\("stale"\)/.test(html), null);
check('loadTours passes the manager window days', /params\.days\s*=\s*MANAGER_DAYS/.test(html), null);
check('a "Load more" button appears when the server says hasMore', /HAS_MORE/.test(html) && /loadMoreBtn/.test(html), null);
check('the overlay holds through the settle window (no clear-on-match flip-back)', !/cur===p\.guide/.test(html), null);

console.log('--- Check-in only confirms "✓" once the ledger write succeeds ---');
check('saveTour reports whether the write succeeded', /return ok;/.test(html) && /ok=!!\(r&&r\.ok\)/.test(html), null);
console.log('--- Offline check-in queue: held on the phone, retried until it lands ---');
check('a check-in that fails to save is QUEUED (not lost)', /function ckEnqueue/.test(html) && /ckEnqueue\(buildTourData\(tid\)\)/.test(html), null);
check('the check-in queue flushes on boot, poll, focus and reconnect', /addEventListener\("online", ?\(\)=>\{ ?ckFlush\(\); ?asgFlush\(\)/.test(html) && /ckFlush\(\); asgFlush\(\);\s*\/\/ push any check-ins/.test(html), null);
check('a queued check-in shows a syncing state, not a revert', /✓ ⏳/.test(html), null);

console.log('--- Assign queue: a burst of changes never loses the last few (same net as check-ins) ---');
check('a transient assign failure is QUEUED, not dropped', /function asgEnqueue/.test(html) && /asgEnqueue\(info, ?newGuide\)/.test(html), null);
check('"Server busy"/timeout/network are treated as TRANSIENT (queued), real rejections are not',
  /!\/busy\|try again\/i\.test\(errMsg\)/.test(html) && /err\.kind==="timeout" ?\|\| ?err\.kind==="network"/.test(html), null);
check('a queued assign keeps its optimistic overlay (setPendingAssign on enqueue AND on each retry)',
  /asgEnqueue\(info, ?newGuide\);\s*setPendingAssign\(info, ?newGuide\)/.test(html) &&
  // asgFlush refreshes the RIGHT slot's hold on each retry (slot 2 -> setPendingAssign2, else slot 1)
  /for\(const item of q\)\{[\s\S]*?setPendingAssign2\(item\.info, ?item\.guide\)[\s\S]*?setPendingAssign\(item\.info, ?item\.guide\)/.test(html), null);
check('the assign queue flushes on boot, poll, focus and reconnect',
  /ckFlush\(\); asgFlush\(\);\s*\/\/ push any check-ins/.test(html) &&           // boot
  /setTimeout\(\(\)=>\{ ckFlush\(\); asgFlush\(\);/.test(html) &&                 // poll
  /focus", ?\(\)=>\{ checkForUpdate\(\); ckFlush\(\); asgFlush\(\)/.test(html) && // focus
  /online", ?\(\)=>\{ ?ckFlush\(\); ?asgFlush\(\)/.test(html), null);            // reconnect
check('a conflict in the queue is NOT retried forever (needs a human), only transient stays queued',
  /r\.conflict.*stop retrying/i.test(html) && /else \{ keep\.push\(item\); \}/.test(html), null);

console.log('--- Pending assignment survives a stale read (the Albert->Carlos bug) ---');
const shift = g => ({ dateKey: '2026-07-31', time: '17:00', language: 'English', isPrivate: false, assigned: g ? [g] : [], guide: g || '', status: g ? 'OK' : 'Not assigned' });
const info = { dateKey: '2026-07-31', time: '17:00', language: 'English', isPrivate: '' };

A.setPendingAssign(info, 'Carlos');                 // manager just picked Carlos
const stale = { allTours: [shift('Albert')], tours: [], schedule: [] };   // server replica still says Albert
A.applyPendingAssigns(stale);
check('a stale "Albert" read is overridden by the pending Carlos', stale.allTours[0].assigned.join() === 'Carlos', stale.allTours[0]);
check('the old guide is gone, not merged', stale.allTours[0].assigned.indexOf('Albert') === -1, stale.allTours[0].assigned);
check('pending is still held', Object.keys(A.pending()).length === 1, A.pending());

// A read that MATCHES must NOT clear the pending — a later lagging replica could
// still return the old value, and we must keep overriding it.
const matched = { allTours: [shift('Carlos')], tours: [], schedule: [] };
A.applyPendingAssigns(matched);
check('a matching read still shows Carlos', matched.allTours[0].assigned.join() === 'Carlos', matched.allTours[0]);
check('pending is STILL held after a match (guards a lagging replica)', Object.keys(A.pending()).length === 1, A.pending());
const laggard = { allTours: [shift('Albert')], tours: [], schedule: [] };  // replica flips back to old
A.applyPendingAssigns(laggard);
check('a LATER lagging "Albert" read is still overridden to Carlos (no flip-back)', laggard.allTours[0].assigned.join() === 'Carlos', laggard.allTours[0]);

// Once the settle window passes the pending expires and the real value flows.
Object.keys(A.pending()).forEach(k => { A.pending()[k].until = Date.now() - 1; });
const settled = { allTours: [shift('Carlos')], tours: [], schedule: [] };
A.applyPendingAssigns(settled);
check('after the settle window the pending clears', Object.keys(A.pending()).length === 0, A.pending());

console.log('--- A later stale poll cannot resurrect the old guide mid-flight ---');
A.setPendingAssign(info, 'Carlos');
[shift('Albert'), shift('Albert'), shift('Carlos')].forEach((s, i) => {
  const r = { allTours: [s], tours: [], schedule: [] };
  A.applyPendingAssigns(r);
  check('poll #' + (i + 1) + ' shows Carlos', r.allTours[0].assigned.join() === 'Carlos', r.allTours[0]);
});

console.log('--- Unassign is honoured the same way ---');
A.setPendingAssign(info, '');                        // cleared to Not assigned
const stillAssigned = { allTours: [shift('Albert')], tours: [], schedule: [] };
A.applyPendingAssigns(stillAssigned);
check('a stale read showing Albert is overridden to unassigned', stillAssigned.allTours[0].assigned.length === 0, stillAssigned.allTours[0]);

console.log('--- A different shift is untouched by an unrelated pending ---');
A.setPendingAssign(info, 'Carlos');
const other = { allTours: [{ dateKey: '2026-08-01', time: '11:00', language: 'English', isPrivate: false, assigned: ['Polina'], guide: 'Polina', status: 'OK' }], tours: [], schedule: [] };
A.applyPendingAssigns(other);
check('an unrelated shift keeps its own guide', other.allTours[0].assigned.join() === 'Polina', other.allTours[0]);

console.log('--- Manager stays on their tab across reloads ---');
check('the active tab is persisted (rr_tab)', /store\.tab/.test(html) && /rr_tab/.test(html), null);
check('switchTab records the choice', /function switchTab\(t, remember\)\{[\s\S]*store\.tab = want;/.test(html), null);
check('restoreTab re-applies WITHOUT clobbering the remembered tab (SF survives reload)',
  /if\(remember!==false\) store\.tab = want;/.test(html) && /function restoreTab\(\)\{ switchTab\(store\.tab \|\| "tours", false\)/.test(html), null);
check('renderAll restores the last tab (no jump back to My tours)', /function restoreTab/.test(html) && /restoreTab\(\);/.test(html), null);

console.log('--- SF tour: managers get three tabs (My tours / 3h tours / SF tours) ---');
check('an SF tab button and its pane exist', /id="tabSf"/.test(html) && /id="sfPane"/.test(html), null);
check('the SF tab is hidden by default (managers-only, shown at render)', /id="tabSf" class="tab hidden"/.test(html), null);
check('switchTab handles the "sf" tab (show/hide its pane)', /\$\("sfPane"\)\.classList\.toggle\("hidden",v!=="sf"\)/.test(html), null);
check('a non-manager "sf" tab falls back visually to the schedule tab', /\(want==="sf" && \$\("tabSf"\)\.classList\.contains\("hidden"\)\) \? "sched" : want/.test(html), null);
check('within a day, tours sort NUMERICALLY by time (9:00 before 11:00, not string order)',
  /au-bu \|\| \(_mins\(a\.time\)-_mins\(b\.time\)\)/.test(html) && !/localeCompare\(String\(b\.time\)\)/.test(html), null);
check('managers split the full list by sfExt into 3h + SF panes',
  /all\.filter\(t=>!t\.sfExt\)/.test(html) && /all\.filter\(t=>t\.sfExt\)/.test(html), null);
check('the manager tabs are labelled "3h tours" and "SF tours", and the SF tab is shown',
  /textContent="3h tours"/.test(html) && /textContent="SF tours"/.test(html) && /\$\("tabSf"\)\.classList\.remove\("hidden"\)/.test(html), null);
check('a non-manager (guide) hides the SF tab', /else \{[\s\S]*renderSchedule[\s\S]*\$\("tabSf"\)\.classList\.add\("hidden"\)/.test(html), null);
check('the SF "Open a schedule" form passes sfExt to the assign call', /sfExt:isSf\?"1":""/.test(html), null);
check('each opener is bound by type and every opener is bound (two manager panes)', /querySelectorAll\(".openform"\)/.test(html) && /form\.dataset\.sf==="1"/.test(html), null);
check('the opener guide list is filtered to the pane\'s tour type', /function guidesForType\(names, isSf\)/.test(html) && /guidesForType\(\(GUIDES_BY_LANG\|\|\{\}\)\[langSel\.value\]/.test(html), null);
check('a background poll never clobbers an SF-pane dropdown mid-use', /#toursPane,#schedPane,#sfPane/.test(html), null);

console.log('--- Resilient loads: one miss must not show "Can\'t reach the server" ---');
check('a single failed load is gated (banner only after 2 in a row)', /LOAD_FAILS\s*<\s*2/.test(html), null);
check('a miss schedules a quiet auto-retry instead of an error', /RETRY_TIMER=setTimeout\(\(\)=>\{ RETRY_TIMER=null; loadTours\("retry"\)/.test(html), null);
check('a cached screen is kept on failure (error UI only when nothing cached)', /if\(!store\.cache\)\{ showLoadError/.test(html), null);
check('a failed Load-more restores the cached view + falls back to its window', /MANAGER_DAYS\s*=\s*cachedWin;[\s\S]*renderAll\(store\.cache\)/.test(html), null);

console.log('--- A queued (offline) check-in survives a reload on screen ---');
check('a pending-check-in overlay exists and runs in renderAll', /function applyPendingCheckins\(r\)/.test(html) && /applyPendingCheckins\(r\);/.test(html), null);
check('the overlay reads the offline queue and marks bookings pending', /ckQueueLoad\(\)/.test(html) && /b\.pending=true/.test(html), null);
check('a pending check-in renders as "✓ ⏳", not "Check in"', /b\.pending\?'✓ ⏳'/.test(html), null);

console.log('--- Manager can undo a check-in from the portal ---');
check('a confirmed check-in is tappable ONLY for a manager (guides/pending stay locked)', /!\(MANAGER && !b\.pending\)/.test(html), null);
check('the undo binds on confirmed ✓ buttons for managers and calls action=uncheckin', /if\(MANAGER\) document\.querySelectorAll\("\.ckin\.done:not\(\[disabled\]\)"\)/.test(html) && /"uncheckin"/.test(html), null);
check('undo confirms before deleting and refreshes after', /Undo the check-in for/.test(html) && /loadTours\("undo"\)/.test(html), null);

console.log('--- Load analytics: reload-early vs real slowness is reported ---');
check('a client telemetry beacon exists', /function beacon\(ev, ms, nav\)/.test(html) && /"clientlog"/.test(html), null);
check('an early reload mid-load reports an abort', /pagehide[\s\S]*beacon\("abort"/.test(html), null);
check('the initial load is tagged so completed-load times are measurable', /loadTours\("initial"\)/.test(html), null);

console.log('--- Resilient writes: one quiet retry, and reconcile after any move ---');
check('api() retries once on a transient drop but NOT on auth or timeout', /async function api\(action, params\)\{[\s\S]*catch\(err\)\{[\s\S]*if\(err && \(err\.kind==="auth" \|\| err\.kind==="timeout"\)\) throw err;[\s\S]*return await apiCall\(action, params\);/.test(html), null);
check('a timeout does NOT fall back to JSONP (no second server execution)', /if\(timedOut \|\| \(err && \(err\.name==="AbortError" \|\| err\.kind==="timeout"\)\)\)\s*throw mkErr\("timeout"/.test(html), null);
check('a timeout skips the quiet fast-retry (waits for the next poll)', /LOAD_FAILS < 2 && !\(err && err\.kind==="timeout"\)/.test(html), null);
check('the fetch + JSONP load timeout is 60s (a slow-but-alive load finishes)', /setTimeout\(\(\)=>\{ timedOut=true; ctrl\.abort\(\); \}, 60000\)/.test(html) && /reject\(mkErr\("timeout","TIMEOUT"\)\);\} \}, 60000\)/.test(html), null);
check('the auto-refresh poll base is 30s (fewer serialized executions)', /POLL_MS = 30000;/.test(html), null);
check('the passive poll is adaptive (self-rescheduling on the computed delay)', /setTimeout\(\(\)=>\{ ckFlush\(\); asgFlush\(\); if\(canAutoRefresh\(\)\) loadTours\("poll"\); scheduleNextPoll\(\); \}, pollDelayMs\(\)\)/.test(html), null);
check('the client adopts the server pollHint (backpressure) and reschedules', /if\(r\.pollHint\)\{[\s\S]*?POLL_MS=next; if\(window\._rrReschedulePoll\) window\._rrReschedulePoll\(\)/.test(html), null);
check('pollHint is clamped so a bad value cannot wedge the poll', /Math\.max\(20000, Math\.min\(180000, Number\(r\.pollHint\)\*1000\)\)/.test(html), null);
// Backpressure stays SILENT: pollHint still widens the poll under load (asserted
// above), but the freshness line must NOT be rewritten with "server busy"/"busier
// than usual" — the owner asked for the plain "Up to date / Updating…" wording.
check('the freshness indicator stays plain (no "busy" text appended)', !/server busy|busier than usual/.test(html), null);
// The remembered tab is applied BEFORE first paint (guarded so it can never abort
// the load), and again after each render — so a reload never flashes "My tours".
check('showDash restores the last tab early, guarded so it cannot block the load', /try\{ restoreTab\(\); \}catch\(e\)\{\}/.test(html), null);
check('a move reconciles with loadTours whether it succeeds OR fails', /\.mvbox[\s\S]*?loadTours\(\);\s+\/\/ reconcile either way/.test(html), null);
check('one Move applies BOTH language and time in a single call', /api(?:Busy)?\("move",\{[\s\S]*?toLanguage:toLanguage,[\s\S]*?toTime: timeChange/.test(html), null);
check('the Move button shows only after a dropdown is changed', /go\.hidden = \(langSel\.value===info\.fromLanguage && timeSel\.value===info\.fromTime && \(!dateSel \|\| dateSel\.value===info\.fromDate\)\)/.test(html), null);
// Assign dropdown shows an availability dot per guide (info only) but every guide
// stays assignable; the option VALUE is still the plain name so assign sends it.
check('the assign dropdown computes a status dot per guide ON THE PAGE (guideStatus)', /DOT=\{free:"🟢",overlap:"🟡",busy:"🔴",unavailable:"⚪",vacation:"🌴"\}/.test(html) && /status:\s*guideStatus\(t, ?n\)/.test(html), null);
check('a guide with no availability shows the ⚪ grey dot (no explanatory legend — managers know)', /unavailable:"⚪"/.test(html) && !/not marked avail/.test(html), null);
check('a guide on vacation shows the 🌴 dot (and stays selectable)', /vacation:"🌴"/.test(html) && /on vacation — you can still pick anyone/.test(html), null);

// Client-side dot computation (guideStatus) — must match the server's guideStatusesForShift_.
// Extract the REAL functions (no copy) and feed them the module vars they read.
(function(){
  const s = html.indexOf('function _dotMins(time){');
  const e = html.indexOf('/* Manager-only: dropdown of guides who SPEAK');
  if (s < 0 || e < 0 || e < s) { check('could locate the client dot block', false, [s,e]); return; }
  const mk = new Function('GUIDE_VACATIONS','AVAIL_SLOTS','BUSY_MAP',
    html.slice(s, e) + '\nreturn { guideStatus:guideStatus, buildBusyMap:buildBusyMap };');
  const D = '2027-06-15';
  const shift = { dateKey:D, time:'12:00', language:'English', sfExt:false, isPrivate:false, privIndex:1 };
  // Availability that CONFIRMS all three guides for this slot (12:00 -> AM bucket), so the
  // clash dots (busy/overlap/free) are exercised on genuinely-available guides. FAIL-SAFE:
  // green/yellow require a tick, so without this seed these guides would (correctly) be grey.
  const AV = { fromKey:D, toKey:D, bySlot:{ [D+'|AM']:{ carlos:true, albert:true, polina:true } } };
  const busy = mk({},null,{}).buildBusyMap([
    { dateKey:D, time:'12:00', language:'French',  assigned:['Carlos'] },   // DIFFERENT tour, SAME time -> busy
    { dateKey:D, time:'14:00', language:'English', assigned:['Albert'] }    // 2h later -> overlap
  ]);
  check('client dot: a SAME-time guide is busy',    mk({},AV,busy).guideStatus(shift,'Carlos')==='busy', null);
  check('client dot: a within-5h guide is overlap', mk({},AV,busy).guideStatus(shift,'Albert')==='overlap', null);
  check('client dot: an available guide with no tours is free', mk({},AV,busy).guideStatus(shift,'Polina')==='free', null);
  check('client dot: a guide on vacation -> vacation', mk({Carlos:[{from:D,to:D}]},AV,{}).guideStatus(shift,'Carlos')==='vacation', null);
  check('client dot: availability data present but no tick -> unavailable', mk({},{fromKey:D,toKey:D,bySlot:{}},{}).guideStatus(shift,'Polina')==='unavailable', null);
  // FAIL-SAFE: no availability data for the date at all -> NOT available (grey), never green.
  check('client dot: no availability data for the date -> unavailable (fail-safe, not free)', mk({},null,{}).guideStatus(shift,'Polina')==='unavailable', null);
  // ...but a hard same-time double-book is still surfaced (red), even with no availability data.
  check('client dot: no availability data + same-time tour still shows busy', mk({},null,busy).guideStatus(shift,'Carlos')==='busy', null);
  const self = mk({},AV,{}).buildBusyMap([{ dateKey:D, time:'12:00', language:'English', assigned:['Carlos'] }]);
  check('client dot: own assignment on THIS shift does not mark busy', mk({},AV,self).guideStatus(shift,'Carlos')==='free', null);
})();
check('the assign option value stays the plain guide name (dot is display-only)', /value="'\+esc\(o\.name\)\+'"[\s\S]*?>'\+d\+esc\(o\.name\)/.test(html), null);
check('a day move is offered (date input) and passed to the move call', /class="mvsel mv-date"/.test(html) && /toDate: dateChange\? toDate : ""/.test(html), null);
check('guides (not managers) get a green tour with guests, red when empty', /const peopleCls = MANAGER \? '' : \(Number\(t\.bookedGuests\)>0 \? ' has-people' : ' no-people'\)/.test(html) && /\.tour\.has-people\{/.test(html) && /\.tour\.no-people\{/.test(html), null);
// A FULL (20+) tour is flagged red ONLY while it still lacks guides for the 20-per-guide
// rule (t.understaffed). The red outline + "Full — add a guide" badge both key off that flag.
check('the red outline + Full badge show ONLY while a full tour is understaffed',
  /const understaffed = \(t\.understaffed!==undefined\) \? !!t\.understaffed : !!t\.full/.test(html) &&
  /const fullCls = understaffed \? ' full' : ''/.test(html) && /\.tour\.full\{/.test(html) &&
  /if\(understaffed\)\{/.test(html) &&
  /chips = '<span class="chip fullbadge"/.test(html), null);
// B: a full card offers one labelled guide dropdown PER WANTED GUIDE (20->2, 40->3, 60->4),
// rendered in a loop up to guidesWanted; each select posts its slot.
check('a full card renders one labelled Guide row per wanted guide (loop over guidesWanted, posts slot)',
  /function assignSelect\(t, slot\)\{/.test(html) &&
  /const want=Math\.max\(2, Number\(t\.guidesWanted\)\|\|2, \(t\.extraGuides\?t\.extraGuides\.length\+1:0\)\)/.test(html) &&
  /for\(let gs=1; gs<=want; gs\+\+\)\{ rows\+='<div class="asgrow"><span class="asglbl">Guide '\+gs\+'<\/span>'\+assignSelect\(t,gs\)/.test(html) &&
  /sfExt:t\.sfExt\?1:"",slot:slot/.test(html), null);
// escalation: an understaffed full tour names the NEXT guide to add (from how many are on);
// a full tour that already has enough guides drops the red for a calm "Full · N guides" chip.
check('understaffed full tour names the next guide; a staffed one gets the calm fullok chip',
  /const ord=n=>n===2\?'2nd':n===3\?'3rd':n===4\?'4th':\(n\+'th'\)/.test(html) &&
  /have===0 \? ' — assign a guide, reopen'/.test(html) &&
  /' guide, reopen'/.test(html) &&
  /chips = '<span class="chip fullok"/.test(html) && /\.chip\.fullok\{/.test(html), null);
check('an extra-guide change (slot 2/3/4) uses the optimistic overlay path and preserves other slots',
  /if\(\+info\.slot>=2\)\{/.test(html) &&
  /\(s\.extraGuides\|\|\(s\.secondGuide\?\[s\.secondGuide\]:\[\]\)\)\.forEach\(g=>\{/.test(html), null);
// C: a MULTI-guide tour shows one check-in button per guide (1/2/3/4); the tap carries
// guideIndex, the sibling locks during save, and the save payload carries guideIndex +
// secondGuide + extraGuides.
check('a multi-guide tour renders one check-in button per guide (loop) that carries guideIndex',
  /function checkinButtons\(tourId,b,i,tour\)\{/.test(html) && /if\(guides\.length>1\)\{/.test(html) &&
  /for\(let gi=1; gi<=guides\.length; gi\+\+\)\{/.test(html) && /ckBtn\(tourId,i,b,gi,/.test(html) &&
  /const gi=parts\.length>2\?\(\+parts\[2\]\|\|1\):1;/.test(html) && /b\.guideIndex=gi;/.test(html), null);
check('the split save sends extraGuides (slots 2..4) alongside secondGuide + per-booking guideIndex',
  /guideIndex:Number\(b\.guideIndex\)\|\|1/.test(html) && /secondGuide:t\.secondGuide\|\|""/.test(html) &&
  /extraGuides:t\.extraGuides\|\|\[\]/.test(html), null);
check('the split save sends guideIndex per booking + secondGuide, and locks the sibling button',
  /guideIndex:Number\(b\.guideIndex\)\|\|1/.test(html) && /secondGuide:t\.secondGuide\|\|""/.test(html) &&
  /wrap\.querySelectorAll\('\.ckin'\)\.forEach\(x=>\{ if\(x!==btn\) x\.disabled=true; \}\)/.test(html), null);
// D: a "No-one showed · €10" control appears when guests were expected and none are
// checked in; it posts action=noshow (and clear:1 to undo), and hides check-ins.
// The amount is deliberately NOT shown to guides (policy may change) — label reads "Total no-show".
check('a full no-show control offers "Total no-show" and undo, with no € amount shown',
  /function noShowControl\(t, canAssign\)\{/.test(html) && /Total no-show/.test(html) && !/€10/.test(html) &&
  /if\(!t\.bookedGuests \|\| t\.checkedGuests>0 \|\| !nsGuide\) return "";/.test(html) &&
  /if\(tour && tour\.noShow\) return '';/.test(html), null);
check('the no-show control posts action=noshow (set + clear) and shows a badge',
  /api(?:Busy)?\("noshow",Object\.assign\(\{token:store\.token\},extra,info\)\)/.test(html) &&
  /noShowCall\(btn, \{clear:1\}, "Undoing"\)/.test(html) && /\.chip\.noshowchip\{/.test(html), null);

console.log('--- HISTORY (manager: last 2 days) — mark no-shows + undo check-ins after a tour ran ---');
check('a History button + overlay exist, shown to everyone (guides see their own)',
  /id="historyBtn" class="histbtn hidden"/.test(html) && /id="historyView" class="histview hidden"/.test(html) &&
  /hb\.classList\.remove\("hidden"\)/.test(html) && /html\+=tourCard\(t, MANAGER, dayTimes\)/.test(html), null);
check('guide History row shows WhatsApp + a clear checked-in/not status (no steppers)',
  /if\(HISTORY_RENDER && !MANAGER\)\{/.test(html) &&
  /'<span class="ckst in">✓ Checked in'/.test(html) && /'<span class="ckst out">Not checked in<\/span>'/.test(html) &&
  /\(wa\?'<div class="nmicons">'\+wa\+'<\/div>':''\)\+ note\+mn\+'<\/div>'\+\s*inOut \+/.test(html) && /\.ckst\.in\{/.test(html) && /\.ckst\.out\{/.test(html), null);
check('WhatsApp icon sits next to the phone (inside .nm), not in the 2-guide button cluster',
  /const icons = \(wa\|\|noteBtn\|\|moveBtn\) \? '<div class="nmicons">'\+wa\+noteBtn\+moveBtn\+'<\/div>' : '';/.test(html) &&
  /icons \+ note \+ mnote \+ '<\/div>'\+/.test(html) && !/wa\+checkinButtons/.test(html), null);
check('the stepper + check-in are ONE right-hand cluster (.bkctrl) so check-in never drops below the name',
  /'<div class="bkctrl">'\+\s*\n?\s*stepper\(tourId[\s\S]*?checkinButtons\(tourId,b,i,tour\)\+\s*\n?\s*'<\/div>'/.test(html) &&
  /\.bkctrl\{[^}]*flex-wrap:wrap/.test(html) && /\.bk\{[^}]*flex-wrap:nowrap/.test(html), null);
check('History cards are collapsed by default, with a remembered open set',
  /let HISTORY_OPEN_CARDS=new Set\(\);/.test(html) &&
  /b\.style\.display = HISTORY_OPEN_CARDS\.has\(card\.dataset\.tour\) \? "" : "none";/.test(html) &&
  /if\(nowOpen\) HISTORY_OPEN_CARDS\.add\(card\.dataset\.tour\); else HISTORY_OPEN_CARDS\.delete\(card\.dataset\.tour\);/.test(html) &&
  /HISTORY_OPEN_CARDS\.clear\(\)/.test(html), null);
check('a guide history is read-only: no-show/undo bindings + controls are manager-gated (and past months are read-only)',
  /const histGuide = HISTORY_RENDER && \(!MANAGER \|\| !HISTORY_EDITABLE\);/.test(html) &&
  /const dis = HISTORY_RENDER \? \(!done \|\| !MANAGER \|\| !HISTORY_EDITABLE\) :/.test(html) &&
  /\/\/ No-show \+ undo-check-in are MANAGER-only in History[\s\S]*?if\(!MANAGER\) return;/.test(html), null);
check('opening History fetches action=history for the chosen month and renders cards in history mode',
  /function openHistory\(\)\{/.test(html) && /api\("history",\{token:store\.token, month:HISTORY_MONTH\|\|""\}\)/.test(html) &&
  /HISTORY_RENDER=true;/.test(html) && /tourCard\(t, MANAGER, dayTimes\)/.test(html), null);
check('history mode drops the editing UI (close / assign / 2nd-guide) from the card',
  /const closeBtn=\(canAssign && !HISTORY_RENDER\)\?/.test(html) &&
  /if\(canAssign && !HISTORY_RENDER\)\{/.test(html) && /chips \+= assignSelect\(t,1\);/.test(html) &&
  /const canEdit = canAssign && !HISTORY_RENDER;/.test(html), null);
check('history keeps no-show + undo live: stepper read-only, check-in button undo-only',
  /const dis = HISTORY_RENDER \? \(!done \|\| !MANAGER \|\| !HISTORY_EDITABLE\) :/.test(html) &&
  /const dis = HISTORY_RENDER \? ' disabled' : '';/.test(html) &&
  /root\.querySelectorAll\("\.ckin\.done:not\(\[disabled\]\)"\)/.test(html) &&
  /api(?:Busy)?\("uncheckin",\{token:store\.token,bookingId:b\.bookingId\}\)/.test(html), null);
check('history lets management REMOVE a no-show (explicit label, bound undo)',
  /const undoLabel = HISTORY_RENDER \? 'Remove no-show' : 'Undo';/.test(html) &&
  /root\.querySelectorAll\("\.noshowundo"\)\.forEach\(btn=>\{ btn\.onclick=\(e\)=>\{ e\.stopPropagation\(\); noShowCall\(btn,\{clear:1\},"Undoing"\)/.test(html), null);
check('the live poll pauses while the History or Calendar overlay is open',
  /if\(HISTORY_OPEN \|\| CAL_OPEN\) return false;/.test(html), null);
check('closing History empties the pane so a poll never touches its cards',
  /\$\("historyPane"\)\.innerHTML="";/.test(html), null);
check('History has a month picker (any month), filled from the server and re-fetching on change',
  /id="histMonth" class="histmonth"/.test(html) &&
  /function fillMonthPicker\(months,current\)\{/.test(html) &&
  /\$\("histMonth"\)\.onchange=\(e\)=>\{ HISTORY_MONTH=e\.target\.value\|\|""; HISTORY_OPEN_CARDS\.clear\(\); historyRefresh\(\); \};/.test(html) &&
  /HISTORY_EDITABLE=\(r\.editable!==false\);/.test(html), null);

console.log('--- Per-booking manager note shows INLINE (no tap), post-it is edit-only ---');
check('a manager note renders inline below the name (like the source note)',
  /const mnote = hasN \? '<div class="bnote mnote">'\+esc\(b\.manualNote\)\+'<\/div>' : '';/.test(html) &&
  /icons \+ note \+ mnote \+ '<\/div>'\+/.test(html) && /\.bnote\.mnote\{/.test(html), null);
check('the post-it is now edit-only (managers), no read-only popup for guides',
  /const noteBtn = canEdit && b\.bookingId/.test(html) &&
  /title="'\+\(hasN\?'Edit note':'Add a note'\)\+'"/.test(html) &&
  !/<div class="noteread">/.test(html), null);

console.log('--- Compact booking rows + ordered two-guide controls ---');
// The 3 move dropdowns were the main row-height hog. They now live in a panel that
// is COLLAPSED behind a ⇄ button, so a normal row is just name · source · phone · check-in.
check('move controls are collapsed behind a ⇄ toggle (not inline in the row)',
  /const moveBtn = mvbox\s*\n?\s*\? '<button class="bmovebtn" data-bmove="'\+ref\+'"/.test(html) &&
  /const movePanel = mvbox\s*\n?\s*\? '<div class="bmovepanel" data-bmvp="'\+ref\+'" hidden>/.test(html) &&
  /\.bmovepanel\[hidden\]\{display:none\}/.test(html), null);
check('the ⇄ toggle opens/closes the move panel, and the panel is shown below the row',
  /document\.querySelectorAll\("\.bmovebtn"\)\.forEach\(btn=>\{/.test(html) &&
  /const panel=btn\.closest\("\.bkwrap"\)\.querySelector\("\.bmovepanel"\);\s*\n?\s*if\(panel\) panel\.hidden=!panel\.hidden;/.test(html) &&
  /'<\/div>'\+ noteEditor \+ movePanel \+ '<\/div>'/.test(html), null);
// For a manager the dropdown IS the guide, so we no longer ALSO print the guide as a
// chip (that redundant pile was the "jumble"). Read-only chips stay for the guide/history view.
check('managers see ordered dropdowns (no redundant guide chips); chips are read-only elsewhere',
  /if\(canAssign && !HISTORY_RENDER\)\{[\s\S]*?chips = needsGuide \? '<span class="chip needs">⚠ Needs a guide<\/span>' : '';/.test(html) &&
  /\} else \{[\s\S]*?chips = assigned\.map\(n=>'<span class="chip">/.test(html) &&
  /\.asgrow\{display:flex;align-items:center;gap:8px;width:100%/.test(html), null);

console.log('--- Remove / cancel a booking (lives INSIDE the collapsed move panel) ---');
// No new always-visible row button: the destructive remove sits in the move panel,
// which is itself collapsed behind ⇄. It confirms, then removes everywhere.
check('the move panel holds a Remove option (not a new top-level row button)',
  /movePanel = mvbox[\s\S]*?class="bmvremove" data-bkill=/.test(html) &&
  /🗑 Remove \/ cancel this booking/.test(html) && /\.bmvremove\{/.test(html), null);
check('Remove confirms first, then calls api("removeBooking") and reloads',
  /document\.querySelectorAll\("\.bmvremove"\)\.forEach/.test(html) &&
  /if\(!confirm\(/.test(html) &&
  /api(?:Busy)?\("removeBooking",\{token:store\.token,bookingId:info\.bookingId,language:info\.language/.test(html) &&
  /loadTours\(\);/.test(html), null);

console.log('--- No user action is silently dropped (queue the refresh, retry the write) ---');
// A refresh asked for WHILE one is in flight must be remembered + run, not swallowed (the
// "note took several Updating cycles to show" bug). A passive poll/focus is still skipped.
check('a refresh requested mid-load is QUEUED (PENDING_RELOAD), not dropped',
  /if\(LOADING\)\{ if\(nav!=="poll" && nav!=="focus"\) PENDING_RELOAD=true; return; }/.test(html) &&
  /function drainPendingReload\(\)\{ if\(PENDING_RELOAD\)/.test(html) &&
  (html.match(/drainPendingReload\(\);/g)||[]).length>=2, null);
check('Load more waits for an in-flight load instead of being swallowed (one tap works)',
  /for\(let i=0;i<40 && LOADING;i\+\+\)\{ await new Promise/.test(html) && /loadTours\("more"\)/.test(html), null);
// Every non-queued mutation retries a transient "Server busy" (lock timeout), so the user
// never has to redo it; a real (non-busy) error still returns at once.
check('mutations auto-retry a transient "Server busy" via apiBusy',
  /async function apiBusy\(action, params, tries\)\{/.test(html) &&
  /if\(!\/busy\/i\.test\(\(r&&r\.error\)\|\|""\)\) return r;/.test(html), null);
check('move / removeBooking / noshow / uncheckin all route through apiBusy',
  /apiBusy\("move"/.test(html) && /apiBusy\("removeBooking"/.test(html) &&
  /apiBusy\("noshow"/.test(html) && /apiBusy\("uncheckin"/.test(html), null);
// The 2nd-guide (slot 2) assign is OPTIMISTIC like slot 1: hold the co-guide (setPendingAssign2) +
// render instantly, write via api() in the background, and queue on a transient failure — a
// stronger guarantee than apiBusy's few synchronous retries (asgFlush retries on every poll).
check('an extra-guide (slot 2/3/4) assign is optimistic (instant hold + background write + queue)',
  /if\(\+info\.slot>=2\)\{\s*setPendingAssign2\(info, ?newGuide\)/.test(html) &&
  /if\(\+info\.slot>=2\)\{[\s\S]*?await api\("assign",Object\.assign\(\{token:store\.token, guide:newGuide\}/.test(html) &&
  /if\(\+info\.slot>=2\)\{[\s\S]*?asgEnqueue\(info, ?newGuide\)/.test(html), null);

console.log('--- A deleted card STAYS deleted (no "do it twice") ---');
// The close handler must hold the card hidden AND block polls, or a slow in-flight poll
// (10-20s under load) returns with the card still present and re-adds it.
check('deleting a tour sets a pending-close hold and raises MUTATING',
  /setPendingClose\(id\);\s*\/\/ hold it hidden/.test(html) &&
  /const r=await api\("closeShift",\{token:store\.token, id:id\}\);/.test(html) &&
  /}\s*finally\{ MUTATING--; }/.test(html), null);
check('a failed delete clears the hold so the card comes back',
  /if\(!r\.ok\)\{ clearPendingClose\(id\); alert/.test(html) &&
  /catch\(err\)\{ clearPendingClose\(id\); alert\("Network problem"\); loadTours\(\); }/.test(html), null);
// The hold is applied on EVERY render, and persisted so a reload can't resurrect the card.
check('applyPendingCloses runs in renderAll and drops the held ids from every list',
  /applyPendingCloses\(r\);/.test(html) &&
  /function applyPendingCloses\(r\)\{/.test(html) &&
  /r\.tours=r\.tours\.filter\(keep\)/.test(html) &&
  /r\.allTours=r\.allTours\.filter\(keep\)/.test(html) &&
  /localStorage\.getItem\("rr_pendclose"\)/.test(html), null);
// Maxim: never hide a booking — a closed slot that now has a real reservation re-surfaces.
check('applyPendingCloses NEVER hides a card that has bookings (re-surfaces it)',
  /const hasBookings=\(t\.bookings&&t\.bookings\.length\)\|\|Number\(t\.bookedGuests\)>0;/.test(html) &&
  /if\(hasBookings\)\{ delete PENDING_CLOSE\[t\.id\]; return true; }/.test(html), null);
check('removing a booking also holds the poll (MUTATING) so it cannot race the write',
  /btn\.textContent="Removing…"; MUTATING\+\+/.test(html), null);

// Behavioural check on the REAL applyPendingCloses (extract it, feed it mock payloads).
(function(){
  const s=html.indexOf('function applyPendingCloses(r){');
  const e=html.indexOf('function renderAll(r){', s);
  if(s<0||e<0||e<s){ check('could locate applyPendingCloses', false, [s,e]); return; }
  const mk=new Function('PENDING_CLOSE', 'function savePendingClose(){}\n'+html.slice(s,e)+'\nreturn applyPendingCloses;');
  const ID='2027-06-15|720|english|R', now=Date.now();
  // held + EMPTY -> dropped
  let r1={ allTours:[{id:ID,bookings:[],bookedGuests:0},{id:'OTHER',bookings:[]}] };
  mk({[ID]:{until:now+90000}})(r1);
  check('a just-deleted EMPTY card is dropped from the payload', r1.allTours.length===1 && r1.allTours[0].id==='OTHER', r1.allTours.map(t=>t.id));
  // held but NOW has a booking -> kept, and the hold is cleared (maxim: never hide a booking)
  let pc={[ID]:{until:now+90000}};
  let r2={ tours:[{id:ID,bookings:[{bookingId:'b1'}],bookedGuests:2}] };
  mk(pc)(r2);
  check('a held card that now has a booking is KEPT (re-surfaces)', r2.tours.length===1, r2.tours.length);
  check('and its hold is cleared so it is never hidden again', !pc[ID], JSON.stringify(pc));
  // expired hold -> no effect
  let r3={ tours:[{id:ID,bookings:[],bookedGuests:0}] };
  mk({[ID]:{until:now-1}})(r3);
  check('an expired close-hold stops hiding the card', r3.tours.length===1, r3.tours.length);
})();

console.log('--- Auto-refresh never interrupts a mid-action user (no wiped forms) ---');
check('the poll pauses while the "Open a schedule" form is open', /details\.openform\[open\]"\)\) return false;/.test(html), null);
check('choosing in a SELECT also holds the poll', /INPUT\|TEXTAREA\|SELECT/.test(html), null);
check('the create-tour form fields count as editing', /\.of-date,\.of-time,\.of-lang,\.of-guide/.test(html), null);
check('a version-check hard-reload will not fire mid-action', /openform\[open\]"\) \|\| Date\.now\(\)-LAST_EDIT<8000\) return;/.test(html), null);
check('a move holds the poll (MUTATING) so it cannot race the write', /go\.textContent="Moving…"; MUTATING\+\+/.test(html), null);
check('an OPEN tour card stays open across a poll re-render (OPEN_CARDS restore)',
  /OPEN_CARDS\.has\(card\.dataset\.tour\)/.test(html) && /b\.style\.display = open \? "" : "none"/.test(html), null);
check('toggling a card updates the remembered open set', /nowOpen\) OPEN_CARDS\.add\(card\.dataset\.tour\); else OPEN_CARDS\.delete\(card\.dataset\.tour\)/.test(html), null);

console.log('--- Typed tour time: bare afternoon hours read as PM (4:30 = 16:30) ---');
const ptStart = html.indexOf('function parseTypedTime(raw){');
const parseTypedTime = (new Function(html.slice(ptStart, html.indexOf('\n}', ptStart) + 2) + '\n;return parseTypedTime;'))();
check('"4:30" -> 16:30 (PM), labelled 4:30 PM', (function(){ const r=parseTypedTime('4:30'); return r && r.t24==='16:30' && r.label==='4:30 PM'; })(), parseTypedTime('4:30'));
check('"16:30" -> 16:30 PM (explicit 24h respected)', (function(){ const r=parseTypedTime('16:30'); return r && r.t24==='16:30' && r.label==='4:30 PM'; })(), parseTypedTime('16:30'));
check('"10:00" -> 10:00 AM (morning stays AM)', (function(){ const r=parseTypedTime('10:00'); return r && r.t24==='10:00' && r.label==='10:00 AM'; })(), parseTypedTime('10:00'));
check('"11:00" -> 11:00 AM', (function(){ const r=parseTypedTime('11:00'); return r && r.t24==='11:00' && r.label==='11:00 AM'; })(), parseTypedTime('11:00'));
check('"12:30" -> 12:30 PM (noon stays PM)', (function(){ const r=parseTypedTime('12:30'); return r && r.t24==='12:30' && r.label==='12:30 PM'; })(), parseTypedTime('12:30'));
check('"4:30 PM" explicit is honoured', (function(){ const r=parseTypedTime('4:30 PM'); return r && r.t24==='16:30'; })(), parseTypedTime('4:30 PM'));
check('"9 am" and "5pm" shorthand parse', parseTypedTime('9 am').t24==='9:00' && parseTypedTime('5pm').t24==='17:00', [parseTypedTime('9 am'), parseTypedTime('5pm')]);
check('garbage input is rejected (null), never a wrong time', parseTypedTime('later')===null && parseTypedTime('25:99')===null, [parseTypedTime('later'), parseTypedTime('25:99')]);

console.log('--- Near tour start: poll FASTER so last-minute sign-ups show ---');
const nearSrc = html.slice(html.indexOf('const NEAR_POLL_MS'), html.indexOf('function pollDelayMs(){'))
  + 'function pollDelayMs(){ return nearTourNow() ? Math.min(POLL_MS, NEAR_POLL_MS) : POLL_MS; }';
const makeNear = (tours, pollMs) => (new Function('TOURS_CACHE','POLL_MS', nearSrc + '\n;return {nearTourNow, pollDelayMs};'))(tours, pollMs);
const _n = new Date();
const _dk = d => d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');
const _t24 = d => String(d.getHours()).padStart(2,'0')+':'+String(d.getMinutes()).padStart(2,'0');
const _soon = new Date(_n.getTime()+5*60000), _far = new Date(_n.getTime()+3*3600000);
const _N1 = makeNear([{dateKey:_dk(_soon), time:_t24(_soon)}], 30000);
check('a tour starting in 5 min -> nearTourNow true, poll uses the 15s fast interval', _N1.nearTourNow()===true && _N1.pollDelayMs()===15000, _N1.pollDelayMs());
const _N2 = makeNear([{dateKey:_dk(_far), time:_t24(_far)}], 30000);
check('far from any tour -> normal cadence (30s)', _N2.nearTourNow()===false && _N2.pollDelayMs()===30000, _N2.pollDelayMs());
check('the fast interval never goes below the server-adaptive floor when it is tighter', makeNear([{dateKey:_dk(_soon), time:_t24(_soon)}], 12000).pollDelayMs()===12000, null);

console.log('=================================');
console.log('RESULT: ' + pass + ' passed, ' + fail + ' failed');
process.exit(fail ? 1 : 0);
