/* ============================================================================
   GUIDE PORTAL BACKEND — CRISIS PLAYBOOK  (read this first when something looks wrong)
   ----------------------------------------------------------------------------
   THE MAXIM: NEVER miss a check-in or an assignment. Money and staffing depend on it.

   HOW "never miss a check-in" is guaranteed: apiSave_ writes the check-in to BOTH
   the Portal Feed (cols M/N) AND the guide's Ledger tab, under ONE LockService lock,
   and flushes before returning. Every read UNIONS feed ∪ ledger, so a check-in shows
   if it landed in EITHER. The hourly reconcilePortalFeed_ keeps the two in step.

   ── DIAGNOSE FROM A PHONE/BROWSER (no login needed; read-only, no secrets) ──
   • …/exec?action=health            -> server up? Control + BookingSheet + Ledger
                                         reachable? timezone right? contention level.
   • …/exec?action=timings&n=40      -> per-action p50/p95/max + the slow-load log.
                                         This is how you tell a slow SERVER from a
                                         slow phone. "tours (slow)" logs loads > 6s.

   ── WHEN SOMETHING IS WRONG, RUN ONE OF THESE (Apps Script editor) ──
   • Feed and ledger disagree / a check-in  -> updateManagementQueues()  (runs
       looks missing on one surface             reconcilePortalFeed_ + guide sync + queues)
   • Duplicate / malformed ledger rows       -> repairLedgers()
   • Schedule grids need a rebuild           -> runWeeklyScheduling()  (see assignShifts.gs)

   ── KNOWN, EXPECTED BEHAVIOURS (not bugs) ──
   • Loads can be 7-10s at busy times: every request runs AS the owner and Google
     SERIALISES the owner's executions, so N guides polling queue up. Mitigated by 3
     cache versions (global/feed/config), a 180s TTL, and the client backing its poll
     off under load. It is contention, not an error — check ?action=timings.
   • Right after an assign/check-in, the NEXT read can hit a lagging Sheets replica
     and show the old value. The CLIENT masks this for the settle window
     (PENDING_ASSIGN / PENDING_CHECKIN); the server bumps the cache version so the
     load after that is correct. Don't "fix" this by slowing or removing the poll.

   ── GOLDEN RULES when editing ──
   • apiSave_ / apiAssign_ must keep writing feed + ledger under the lock and bumping
     the cache version — that is what makes a change appear on the next read.
   • Reads that a check-in must not miss go through the feed ∪ ledger UNION.
   • Keep heavy work OFF the per-request path (it serialises on the owner). Cache it,
     or move it to the hourly updateManagementQueues trigger.
   • `node test/run-tests.js` must stay green (reference check fails on undefined calls).
   ============================================================================ */

/******************************************************
 * ROOTS & ROADS — GUIDE PORTAL BACKEND  (Apps Script Web App)
 *
 * WHERE THIS LIVES
 *   Bind this script to the "Roots_Roads_Control_v1" spreadsheet
 *   (Extensions -> Apps Script inside that sheet), then Deploy as a Web App.
 *
 * WHAT IT DOES
 *   Serves the guide portal on your website as a JSON(P) API. The website
 *   (rootsandroadsbcn.com/guide) calls these actions:
 *     ?action=login   &email=&password=            -> validates, returns a token
 *     ?action=tours   &token=                       -> that guide's upcoming tours,
 *                                                       guests per source, contacts,
 *                                                       co-guides, and everyone's schedule
 *     ?action=save    &token=&data=<json>           -> writes check-ins to the ledger
 *
 *   Guides never open Control_v1. The script runs AS management (deploy setting),
 *   reads Control_v1 + BookingSheet server-side, and writes check-ins to a separate
 *   "Guide_Ledger_v1" spreadsheet (auto-created in the Guide Management folder,
 *   one tab per guide + a Rates tab you can edit).
 *
 * WHY JSONP (not fetch/POST)
 *   A static GitHub Pages site can't read a normal Apps Script response
 *   cross-origin (no CORS headers). JSONP (a <script> callback) works everywhere.
 *   Check-in payloads are tiny, so GET is fine.
 *
 * MONEY MODEL (editable in the ledger's "Rates" tab)
 *   Paid tours (Viator / GetYourGuide / Airbnb): WE OWE the guide 10 € per
 *     checked-in person.
 *   Free tours (Guruwalk / Free Tour / Website): the guide OWES US 6 € per
 *     checked-in person.
 *
 * MULTI-LANGUAGE
 *   Languages are read from the Guides header row (columns between "Seniority"
 *   and "Email"), so adding a "French"/"Italian" column just works. Tour language
 *   matching is by name, so a new BookingSheet language tab is picked up too.
 ******************************************************/


/******************************************************
 * 1. CONFIGURATION  — set these once.
 ******************************************************/

const PORTAL = {
  // The BookingSheet (upcoming tours + guests). Same id used by the booking script.
  BOOKING_SHEET_ID: '1rGCfe138BeRXrcyvx6H-9y7IGg-BTCi_-N1-AEM0BCw',

  // Guide Management Drive folder (parent of Control_v1). The ledger is created here.
  LEDGER_FOLDER_ID: '1AkSO3hS5aoUP8vZXXIBKCjQrhmavUz5j',
  LEDGER_NAME: 'Guide_Ledger_v1',

  // Ledger "time machine": dated copies of the whole ledger file kept in a
  // "Ledger Backups" subfolder, so a corrupted/mis-edited ledger can be rolled
  // back to any point. Weekly points cover recent recovery; monthly points are
  // the long archive. (installLedgerBackupTriggers sets the schedule.)
  LEDGER_BACKUP_FOLDER: 'Ledger Backups',
  LEDGER_BACKUP_KEEP_WEEKLY: 12,     // ~3 months of weekly restore points
  LEDGER_BACKUP_KEEP_MONTHLY: 24,    // 2 years of monthly restore points

  // Secret used to sign login tokens. CHANGE THIS to any long random string once.
  TOKEN_SECRET: 'CHANGE_ME_to_a_long_random_string',
  TOKEN_TTL_HOURS: 720,   // 30 days — guides stay logged in on their phones

  // Which sources are "paid" (we owe the guide). Everything else is "free".
  // "GYG" is our second GetYourGuide account — same paid model as GetYourGuide.
  // "GYG-SF"/"Viator-SF" are the prepaid Sagrada Família EXTERIOR product on each
  // platform (guests pay ~8€ to join the first hour): paid model, but each with
  // its OWN per-person guide rate (below) and its own platform commission (already
  // reflected in the parsed net income).
  PAID_SOURCES: ['Viator', 'GetYourGuide', 'GYG', 'GYG-SF', 'Viator-SF', 'Airbnb'],
  SF_EXT_SOURCES: ['GYG-SF', 'Viator-SF'],   // Sagrada exterior product, per platform

  // Default rates (€ per checked-in person). The Rates tab overrides these.
  DEFAULT_PAID_RATE: 10,       // paid tours: we owe the guide, € per checked-in person
  DEFAULT_FREE_RATE: 6,        // free tours: the guide owes us, € per checked-in person
  DEFAULT_PRIVATE_PAY: 75,     // private tours: flat € we owe the guide who runs it
  DEFAULT_SF_EXT_PAY: 3,       // SF exterior tour: € per checked-in person we owe the guide (per platform, editable)

  // Free-tour platform commission the platform charges US, € per CHECKED-IN
  // person (a cost to R&R). We charge the guide DEFAULT_FREE_RATE/person and
  // keep the difference. Editable per platform on the Rates tab. Keys are
  // matched case-insensitively against the booking Source; '' is the default.
  DEFAULT_FREE_COMMISSIONS: {
    guruwalk: 4.70,
    'free tour': 2.5,           // Freetour.com account #1 — €2.5/checked-in to the platform
    'free-tour': 3.5,           // Freetour.com account #2 (DB Tours) — €3.5/checked-in
    website: 0,
    '': 0                       // any other free source
  },

  // Show tours from today up to this many days ahead.
  UPCOMING_DAYS: 45,

  // A GROUP tour is "full" at this PEOPLE count, via fullTourCount_(adults,
  // children): adults always count, children are FREE up to 5, then each counts
  // as HALF an adult (a child-heavy group is still big to lead). At the cap the
  // portal outlines the card red and prompts a second guide + reopen. Private
  // tours are never capped. Re-declared here because the portal is a SEPARATE
  // Apps Script project and cannot read the booking project's property; the
  // booking capacity-alert email uses an IDENTICAL fullTourCount_, so the email
  // and the red outline always agree.
  TOUR_FULL_THRESHOLD: 20,

  // One guide assigned OVERLAPPING tours (e.g. 10:00 + 10:30) is leading both groups
  // at once, so their headcounts add toward the 20 cap. Two tours count as concurrent
  // when their start times are less than this many hours apart (a 3h tour still
  // running when the next starts). Within a half-day this catches 10:00/10:30/11:00
  // and 15:30/16:00; across half-days (10:30 vs 15:30 = 5h) it does not.
  OVERLAP_LOAD_HOURS: 3,

  // Flat € we owe a guide who showed up and ran a tour where NOBODY in the whole
  // group turned up (a full no-show). Any tour type / platform. Logged once per
  // tour as a 'No-show' ledger line via apiNoShow_. Editable here.
  NO_SHOW_PAY: 10,

  // MANAGER HISTORY: how many days BACK the "History" button shows (today-N .. yesterday),
  // so a manager can mark no-shows (Guruwalk / Freetour) and undo check-ins after a tour
  // ran. The Past2Days feed snapshot in the BookingSheet and the no-show overlay prune are
  // both kept this wide. Keep it small — it governs how long past tour detail is retained.
  HISTORY_DAYS: 2,

  // DEFAULT load window for EVERYONE (guides + managers): today .. this many days
  // ahead. Guides used to load the full UPCOMING_DAYS horizon (45 days of their
  // tours, with every booking's detail) on every load — the biggest avoidable
  // cost. Now both roles load a small near window and pull further days on demand
  // via "Load more" (+MANAGER_WINDOW_MORE days each tap).
  MANAGER_WINDOW_DAYS: 3,
  MANAGER_WINDOW_MORE: 3,

  // A tour stays visible on the portal until this hour (24h) of its own day,
  // so management can check prepaid/free guests after it ran.
  TOUR_VISIBLE_UNTIL_HOUR: 23,

  // BookingSheet tab name pattern per language, e.g. "English Tours".
  BOOKING_TAB_SUFFIX: ' Tours',

  // Control_v1 tab that holds the generated assignments.
  SCHEDULE_TAB: 'Schedule',
  GUIDES_TAB: 'Guides',

  // Shifts a manager has CLOSED. Keyed by tour id, this durably hides a shift
  // from the portal no matter which source produced it (grid, live booking, or
  // a Weekly_Schedule offer rule). Reversible: delete the row to reopen.
  CLOSED_TAB: 'Closed_Shifts',

  // Timing budget (ms). An operation slower than this is flagged for review in
  // the timing report, and a slow tours READ is logged (normal fast reads are
  // not, to keep the auto-refresh cheap).
  SLOW_MS: 6000,

  // ADAPTIVE BACKPRESSURE — detect an execution queue forming and drain it
  // automatically. Every request runs as the owner and Google serialises those
  // executions, so N guides polling is what builds a queue; when it does, load
  // times climb. We keep a smoothed recent-load-time signal (EWMA) and, per band,
  // tell clients how often to poll: busier -> poll less often -> fewer concurrent
  // executions -> the queue drains -> back to fast. User actions stay immediate;
  // only the passive auto-refresh backs off. Level changes are logged so a queue
  // is never a surprise. (These are smoothed ms thresholds, not single loads.)
  CONTENTION_BUSY_MS: 4000,
  CONTENTION_OVER_MS: 9000,
  POLL_NORMAL_SEC: 30,
  POLL_BUSY_SEC: 60,
  POLL_OVER_SEC: 120,

  // DATA RETENTION (GDPR): after this many months, guest name + phone are blanked
  // from the booking language tabs and the guide ledger — the row (and its
  // anonymized counts/money) is KEPT, only the two personal fields are cleared.
  // The Done tab already stores no name/phone. Run runDataRetentionDryRun() to see
  // what WOULD be cleared; runDataRetentionPurge() to clear it. Nothing auto-runs
  // until a manager installs the monthly trigger (installDataRetentionTrigger_()).
  DATA_RETENTION_MONTHS: 12,

  // Seconds the slow, shared cross-file reads (schedule grids, BookingSheet,
  // Completed Log) are cached so the frequent auto-refresh does not re-open
  // those spreadsheets every time. Invalidated immediately on any assignment /
  // move / note change (bumpCacheVersion_), so a longer TTL is safe: the only
  // untracked change is a NEW booking (the feed already lags its 5-min rebuild)
  // or a manual grid edit — both tolerate <=TTL. With the 20s poll, TTL=180 lets
  // ~8-9 polls serve from cache instead of re-reading every grid every time, so a
  // guide who just opened the portal — and every poll after — hits warm reads
  // instead of paying a fresh 8s+ cold load (the loads that were timing out).
  // Check-ins are NEVER cached beyond the ledger safety-net key (which a check-in
  // bumps), so a guest ticked in shows on the next poll.
  CACHE_TTL: 180,

  // Longer TTL for CONFIG reads that change ONLY via a manager action (which bumps
  // the cache version immediately) or a rare direct sheet edit: the Guides tab,
  // the Weekly_Schedule, and Closed_Shifts. A 5-min TTL means far fewer cold reads
  // (the main source of the Google I/O stalls that spiked `assemble` to 30-100s),
  // and the only cost is a direct sheet edit taking <=5 min to show.
  CONFIG_TTL: 300,

  // Wall-clock budget (ms) for the hourly updateManagementQueues run. Apps Script
  // hard-kills an execution at ~6 min with "Exceeded maximum execution time" — a
  // termination that no try/catch can trap, so it always emails a failure summary.
  // Every queue step is idempotent and rebuilt hourly, so once we cross this budget
  // we STOP cleanly and let the next hourly run finish. 3.5 min leaves a wide (2.5
  // min) margin for the heavy step already in flight (a big ledger/feed read on a
  // slow-I/O night) to finish under the 6-min hard kill — the one time it overran at
  // 4.5 min it was a single step crossing the wall. Deferred work just lands next hour.
  QUEUES_BUDGET_MS: 210000
};

// The LIVE guide-portal deployment guides actually hit (the info@ "B" lane). The daily
// watchdog + the SYSTEM HEALTH dashboard ping this so a primary-only break (lost sheet
// access / dead deployment) is VISIBLE even though client failover keeps guides working.
// Surfaced on the dashboard + preflight as a WARNING only — it never emails (owner asked
// for no new email alerts). If the primary is ever redeployed to a new URL, update this
// (or set a PRIMARY_EXEC_URL Script Property, which wins).
const PRIMARY_EXEC_URL_DEFAULT = 'https://script.google.com/macros/s/AKfycbx_4se8V6uS9xhv43rqNdBAhe4MrMecjAdAFTtUwqPLTgVzqCsOUUJh3BdYcTwzG6hN/exec';
function primaryExecUrl_() {
  try { return PropertiesService.getScriptProperties().getProperty('PRIMARY_EXEC_URL') || PRIMARY_EXEC_URL_DEFAULT; }
  catch (e) { return PRIMARY_EXEC_URL_DEFAULT; }
}
// Ping the primary's own health endpoint. Returns { ok, detail } — never throws. ok=false
// means the primary isn't serving (guides are on the failover backup, slower). Non-fatal.
function primaryPortalStatus_() {
  try {
    const res = UrlFetchApp.fetch(primaryExecUrl_() + '?action=health',
      { muteHttpExceptions: true, followRedirects: true, validateHttpsCertificates: true });
    const body = String(res.getContentText() || '');
    const j = JSON.parse(body);
    if (j && j.ok) return { ok: true, detail: 'responding (' + ((j.contention && j.contention.level) || '?') + ')' };
    return { ok: false, detail: 'responded not-ok' };
  } catch (e) { return { ok: false, detail: 'not responding: ' + String(e).slice(0, 80) }; }
}

// PER-EXECUTION memo. Apps Script re-creates globals on every request, so this
// lives exactly one doGet. It stops a SINGLE load from re-opening a spreadsheet
// (openById is ~1s each) or re-reading the Guides / Weekly_Schedule tabs the
// several times one tours build needs them. It never causes staleness: a
// memoised HANDLE still reads live cells, and the memoised tab VALUES (Guides,
// Weekly_Schedule) are ones no request mutates mid-build.
var __RRX = {};


/******************************************************
 * 2. WEB APP ENTRY POINT (JSONP)
 ******************************************************/

// Actions that CHANGE data — these get a timing/result line in the Portal Log
// so a manager can see, after the fact, how long each save took, whether it
// worked, and what went wrong. Reads (tours/login/ping) are not logged, to keep
// the frequent auto-refresh cheap.
const PORTAL_MUTATIONS = { assign: 1, save: 1, move: 1, setNote: 1, closeShift: 1, uncheckin: 1, noshow: 1 };

// POST routes to the same place as GET, so a sensitive action (login) can send the
// password in the request body instead of in the URL's query string.
function doPost(e) { return doGet(e); }

// The single entry point for every portal request: read ?action=, run the matching
// handler, time the request, and return a JSONP reply the browser can read.
function doGet(e) {
  // Start each request clean: reset the per-request memo and read the parameters.
  __RRX = {};                       // prod resets globals between requests anyway; explicit here for tests
  const p = (e && e.parameter) ? e.parameter : {};
  const callback = p.callback || '';
  const t0 = Date.now();

  // Route the action to its handler. Anything that throws becomes a clean error
  // reply, so a bug in one action can never take the whole web app down.
  let out;
  try {
    switch (p.action) {
      case 'login':  out = apiLogin_(p); break;
      case 'tours':  out = apiTours_(p); break;
      case 'guideopts': out = apiGuideOpts_(p); break;
      case 'guests': out = apiShiftGuests_(p); break;
      case 'save':   out = apiSave_(p);  break;
      case 'assign': out = apiAssign_(p); break;
      case 'move':   out = apiMoveBooking_(p); break;
      case 'moveTime': out = apiMoveBookingTime_(p); break;
      case 'removeBooking': out = apiRemoveBooking_(p); break;
      case 'setNote': out = apiSetNote_(p); break;
      case 'closeShift': out = apiCloseShift_(p); break;
      case 'uncheckin': out = apiUncheckin_(p); break;
      case 'noshow': out = apiNoShow_(p); break;
      case 'history': out = apiHistory_(p); break;
      case 'calendar': out = apiCalendar_(p); break;   // managers-only guests-per-shift grid (screenshot + share manually)
      case 'ping':   out = { ok: true, pong: true }; break;
      case 'clientlog': out = apiClientLog_(p); break;
      case 'health': out = apiHealth_(); break;
      case 'timings': out = apiTimings_(p); break;
      case 'reqstats': out = apiReqStats_(p); break;   // lane-split study: per-role request tally (temporary)
      case 'lanecheck': out = { ok: true, name: p.name || '', lane: laneForGuide_(p.name || '') }; break;   // lane-split: verify assignment live (no secrets)
      case 'setlanemap': out = setLaneMap_(p); break;   // lane-split: set/merge PORTAL_LANE_MAP (staging-open, manager-gated on live)
      case 'refreshstaging': out = refreshStagingToLive_(p); break;   // STAGING-ONLY one-shot (ENV-guarded)
      case 'buildreadmodel': out = requireManagerToken_(p) || buildReadModelFile_(); break;   // manager-gated: expensive rebuild
      case 'extendavail': out = requireManagerToken_(p) || extendAvailabilityNow_(); break;   // manager-gated: create/extend the availability week tabs out to the month horizon NOW (same work as the weekly trigger; ticks preserved)
      case 'readmodelcheck': out = requireManagerToken_(p) || readModelCheck_(); break;       // manager-gated: file check
      case 'rmset': out = rmSet_(p); break;                            // Stage 2: toggle READMODEL flags (staging only)
      case 'sharedstate': out = sharedStateDiag_(p); break;            // cross-lane shared store: toggle flag + self-test (staging only)
      case 'seedstate': out = requireManagerToken_(p) || seedPortalStateFromProps_(); break;   // cutover: seed shared tab from THIS lane's props (run on info before flipping the flag)
      case 'setflag': out = requireManagerToken_(p) || setSharedFlag_(p); break;                // cutover: flip PORTAL_SHARED_STATE on THIS lane (live-safe, manager-gated)
      case 'forcelane': out = setForceSingleLane_(p); break;                                     // rollback: force everyone to lane A (info), shared state stays ON (overlay-preserving); self-gated
      case 'toursbench': out = toursBench_(p); break;                  // Stage 2: time apiTours_ file-path vs sheet-path (staging)
      case 'loadtimes': out = loadTimes_(p); break;                    // Stage 3: the 4-scenario load benchmark (staging)
      case 'stamptest': out = stampTest_(p); break;                    // Stage 3: new-booking stamp accept/reject test (staging)
      case 'setstampfolder': out = setStampFolder_(p); break;          // Split: point the stamp at a shared-drive folder (staging)
      case 'stampread': out = stampRead_(p); break;                    // Split: show the stamp this account currently reads (staging)
      default:       out = { ok: false, error: 'Unknown action: ' + String(p.action || '(none)') };
    }
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err) };
  }

  // Measure how long the whole request took; the branches below record it.
  const ms = Date.now() - t0;

  // PLAN A — after ANY successful feed-writing mutation, pre-warm the feed cache with a FRESH
  // read, so the NEXT load serves a warm feed instead of re-reading the whole Portal Feed cold
  // (~1-3s). This is a fresh read (never a structural patch), so it is always correct; it runs
  // AFTER the handler (post-flush) and OUTSIDE its lock, so it never lengthens the lock hold.
  if (out && out.ok && (PORTAL_MUTATIONS[p.action] || p.action === 'removeBooking' || p.action === 'moveTime')) {
    try { prewarmFeedCache_(); } catch (e) { /* best-effort; next load just re-reads */ }
  }

  // A data-changing action gets a Portal Log line: what it touched, whether it
  // worked, and (for save) a per-phase breakdown of where the write spent its time.
  if (PORTAL_MUTATIONS[p.action]) {
    const detail = (out && out.error) ? out.error :
      ['date=' + (p.dateKey || ''), 'time=' + (p.time || ''), 'lang=' + (p.language || ''),
       'guide=' + (p.guide || ''), 'id=' + (p.bookingId || p.id || '')].filter(x => !/=$/.test(x)).join(' ');
    const wtim = (out && out.timings) ?
      ' | ' + Object.keys(out.timings).map(function (k) { return k + '=' + out.timings[k] + 'ms'; }).join(' ') : '';
    portalLog_(p.action, ms, !!(out && out.ok), detail + wtim);
    bumpReqStat_('write');                               // lane-split study (all mutations are manager)

  // A tours READ feeds the contention signal and carries back a poll hint; it is
  // only logged when slow, so the routine fast polls don't flood the log.
  } else if (p.action === 'tours') {
    // Fold a good load into the smoothed signal and tell the client how often to poll.
    if (out && out.ok) {
      const sig = recordLoadSignal_(ms);
      out.pollHint = sig.pollSec;
      out.loadLevel = sig.level;
      bumpReqStat_('poll:' + (out.manager ? 'mgr' : 'guide'));   // lane-split study: the poll role split
      bumpReqStat_('who:' + (out.guide || '?'));                 // lane-split study: per-person poll count
      if (out.guide) out.lane = laneForGuide_(out.guide);        // carry the lane so the phone can re-home mid-session
    }
  } else if (p.action === 'guests' || p.action === 'history' || p.action === 'calendar' || p.action === 'guideopts') {
    bumpReqStat_('other');                               // lane-split study: manager-side read actions
    // Log a slow load with its per-phase breakdown so we can see where the time went.
    if (ms > PORTAL.SLOW_MS) {
      const tim = (out && out.timings) ?
        ' | ' + Object.keys(out.timings).map(function (k) { return k + '=' + out.timings[k] + 'ms'; }).join(' ') : '';
      portalLog_('tours (slow)', ms, !!(out && out.ok), 'load exceeded ' + PORTAL.SLOW_MS + 'ms' + tim);
    }
  }

  // Wrap the result in the JSONP callback the browser named, and send it back.
  return jsonp_(callback, out);
}

// action=clientlog — the phone reports what a load actually did on its end: it
// completed (ok), timed out, errored, or was abandoned by an early reload (abort).
// The server can't see a client that reloaded before the reply arrived, so this is
// how the Portal Log tells a genuinely slow load from one the user cut short. It
// returns no data and is cheap; the client only beacons the first load + failures.
function apiClientLog_(p) {
  const ev = String(p.ev || '?').slice(0, 16);          // ok | timeout | error | abort
  const ms = Math.max(0, Number(p.ms) || 0);
  const nav = String(p.nav || '').slice(0, 16);         // initial | poll | focus | manual
  portalLog_('tours@client:' + ev, ms, ev === 'ok',
             'nav=' + nav + (p.days ? ' days=' + p.days : '') + ' (client-reported)');
  return { ok: true };
}

// Append one timing/result line to the "Portal Log" tab. Best-effort: a logging
// failure must never break the real request, so the whole body is in a try.
function portalLog_(action, ms, ok, detail) {
  try {
    // Find the log tab, creating it with a header row the first time.
    const ss = control_();
    let sh = ss.getSheetByName('Portal Log');
    if (!sh) {
      sh = ss.insertSheet('Portal Log');
      sh.getRange(1, 1, 1, 5).setValues([['When', 'Action', 'ms', 'Result', 'Detail']]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }

    // Keep the "When" column as literal TEXT (once). The control spreadsheet's own time zone
    // isn't Madrid, so a bare "yyyy-MM-dd HH:mm:ss" written here was auto-parsed into a Date
    // in THAT zone and read back shifted (it showed +9h on the timings endpoint). Forcing the
    // column to text stores the Madrid stamp verbatim — what we write is what you read.
    try {
      const props = PropertiesService.getScriptProperties();
      if (props.getProperty('PORTAL_LOG_WHEN_TEXT') !== '1') {
        sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
        props.setProperty('PORTAL_LOG_WHEN_TEXT', '1');
      }
    } catch (e) { /* best-effort; a non-text column only costs timestamp readability */ }

    // Append the line (detail is capped so one row can't blow up). Stamp explicitly in Madrid,
    // the same zone apiHealth_ uses, so the log and health always agree.
    sh.appendRow([
      Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm:ss'),
      action, ms, ok ? 'OK' : 'ERROR', String(detail || '').slice(0, 300)
    ]);

    // Trim the tab so it never grows without bound: keep the newest ~500 lines.
    const last = sh.getLastRow();
    if (last > 700) sh.deleteRows(2, last - 500);
  } catch (e) { /* never let logging break a request */ }
}

// --- lane-split study: cheap per-role request tally -------------------------
// Count requests by role so we can size a 2-lane split (guides vs managers). Uses
// CacheService, not the sheet: Apps Script serialises executions, so the read-add-write
// is effectively atomic (no lost increments under concurrency), and it adds ~1ms with
// zero sheet I/O. Cache-based, so treat the totals as a close approximation (a rare
// eviction would only undercount). TEMPORARY — remove once the split is decided.
function bumpReqStat_(key) {
  try {
    const c = CacheService.getScriptCache();
    const k = 'rs:' + key;
    c.put(k, String(Number(c.get(k) || 0) + 1), 21600);   // refresh a 6h window on each hit
  } catch (e) { /* best-effort; a dropped count never affects the request */ }
}

// ?action=reqstats — read the tally; &reset=1 zeroes it and stamps the window start.
// Reports the role split AND per-person poll counts (sorted, heaviest first) so we can
// rank managers + guides by load and balance them across the two lanes.
function apiReqStats_(p) {
  const c = CacheService.getScriptCache();
  const keys = ['poll:mgr', 'poll:guide', 'write', 'other'];
  const stamp = function () { return Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm:ss'); };
  const roster = function () { try { return (guidesParsed_().list || []).filter(function (g) { return g && g.name && g.active !== false; }); } catch (e) { return []; } };
  if (p && p.reset) {
    keys.forEach(function (k) { try { c.remove('rs:' + k); } catch (e) {} });
    roster().forEach(function (g) { try { c.remove('rs:who:' + g.name); } catch (e) {} });
    try { c.put('rs:since', stamp(), 21600); } catch (e) {}
    return { ok: true, reset: true, since: stamp() };
  }
  const out = { ok: true, since: c.get('rs:since') || '(unknown)', now: stamp() };
  keys.forEach(function (k) { out[k] = Number(c.get('rs:' + k) || 0); });
  out.pollTotal = out['poll:mgr'] + out['poll:guide'];
  out.total = out.pollTotal + out.write + out.other;
  // Per-person poll counts, heaviest first — the ranking we balance the lanes against.
  out.people = roster().map(function (g) {
    return { name: g.name, manager: !!g.manager, polls: Number(c.get('rs:who:' + g.name) || 0) };
  }).sort(function (a, b) { return b.polls - a.polls; });
  return out;
}

// --- Short-lived read cache -------------------------------------------------
// A tours load's heavy cost is re-opening the BookingSheet and reading every
// schedule grid, which is identical for every guide for many seconds. So we cache
// that JSON under a VERSION key and reuse it; any assign/move/note change bumps the
// version, so a real change is never hidden behind the cache. Fail-open: if the
// cache is unavailable or the value too big, the read just runs live. Check-ins are
// never cached — they read live every request.
//
// cacheVersion_ reads the current version; bumpCacheVersion_ advances it to
// invalidate everything cached under the old one.
function cacheVersion_() {
  // Shared across lanes when PORTAL_SHARED_STATE=ON (portalStateGet_ falls back to the
  // per-script property when OFF), so a write on one lane invalidates the other's caches.
  try { return portalStateGet_('PORTAL_CACHE_VER') || '0'; }
  catch (e) { return '0'; }
}
function bumpCacheVersion_() {
  try {
    // Monotonic millisecond clock, never below prior+1. Across lanes the only overlap left is
    // two writes in the SAME millisecond (was: any read-modify-write overlap); the cache TTL
    // backstops even that. Any change still invalidates both lanes (equality compare, not order).
    portalStateSet_('PORTAL_CACHE_VER', String(Math.max((Number(portalStateGet_('PORTAL_CACHE_VER')) || 0) + 1, Date.now())));
  } catch (e) { /* best-effort; a missed bump only means <=TTL staleness */ }
  bumpRespVersion_();   // a schedule change also invalidates the per-user whole-response view
}
// A SEPARATE version just for the Portal Feed read. A check-in changes ONLY the
// feed (M/N) — not the schedule / guides / weekly — so it bumps this, refreshing
// the feed on the very next load while leaving the expensive caches warm. That's
// what lets a check-in show immediately without making every post-check-in load
// cold (which would be the worst possible moment to slow down).
function feedCacheVersion_() {
  // Shared across lanes when PORTAL_SHARED_STATE=ON (see cacheVersion_): a check-in on one
  // lane must refresh the feed on the other, so this stamp lives in the shared store too.
  try { return portalStateGet_('PORTAL_FEED_VER') || '0'; }
  catch (e) { return '0'; }
}
function bumpFeedCacheVersion_() {
  try {
    // Same monotonic-ms scheme as bumpCacheVersion_ — this stamp has two writers on live
    // (info's funneled check-ins + main's booking trigger), so collision-resistance matters most here.
    portalStateSet_('PORTAL_FEED_VER', String(Math.max((Number(portalStateGet_('PORTAL_FEED_VER')) || 0) + 1, Date.now())));
  } catch (e) { /* best-effort */ }
  bumpRespVersion_();   // a feed change (check-in/move/note) also invalidates the per-user view
}
// PLAN A — a LIGHTWEIGHT "view version" for the whole-response (per-user) cache ONLY.
// Today the response cache is keyed on cacheVersion_+feedCacheVersion_, so a write both
// invalidates the per-user view AND discards the warm shared schedule/feed caches, forcing
// a cold rebuild. This version separates the two: bumping it invalidates only the per-user
// view, so a later stage can PATCH the shared caches in place and bump ONLY this — the view
// refreshes with NO cold rebuild. Stage 1 keeps behaviour identical: the two bumps above
// also bump this, so the response cache invalidates exactly when it used to.
function respVersion_() {
  try { return PropertiesService.getScriptProperties().getProperty('PORTAL_RESP_VER') || '0'; }
  catch (e) { return '0'; }
}
function bumpRespVersion_() {
  try {
    const p = PropertiesService.getScriptProperties();
    p.setProperty('PORTAL_RESP_VER', String((Number(p.getProperty('PORTAL_RESP_VER')) || 0) + 1));
  } catch (e) { /* best-effort */ }
}
// A THIRD version, for CONFIG reads (the Guides tab, the Closed_Shifts tab) that an
// assign / move / check-in never changes. Keying those on their own version means an
// assign burst only re-reads the feed; the config reads stay warm and refresh only on
// a close/reopen, a password change, or their TTL (a direct sheet edit shows within
// CONFIG_TTL). Keeping these reads warm is the main lever against load-time pileups.
function configVersion_() {
  try { return PropertiesService.getScriptProperties().getProperty('PORTAL_CONFIG_VER') || '0'; }
  catch (e) { return '0'; }
}
function bumpConfigVersion_() {
  try {
    const p = PropertiesService.getScriptProperties();
    p.setProperty('PORTAL_CONFIG_VER', String((Number(p.getProperty('PORTAL_CONFIG_VER')) || 0) + 1));
  } catch (e) { /* best-effort */ }
}
// Run fn() but serve a cached copy of its result when one exists. `name` identifies
// the read; the key also carries the global cache version, so a bump makes old
// entries unreachable. Fail-open throughout: any cache problem just runs fn() live.
function cachedRead_(name, ttlSeconds, fn) {
  // Try the cache first; a hit returns the stored JSON without touching the sheet.
  let cache = null, key = '';
  try {
    cache = CacheService.getScriptCache();
    key = 'rd:' + name + ':' + cacheVersion_();
    const hit = cache.get(key);
    if (hit) return JSON.parse(hit);
  } catch (e) { cache = null; }

  // Miss: do the real read.
  const val = fn();

  // Store it for next time, unless it's too big for the cache (100KB cap).
  try {
    if (cache) {
      const s = JSON.stringify(val);
      if (s.length < 95000) cache.put(key, s, ttlSeconds || PORTAL.CACHE_TTL);
    }
  } catch (e) { /* value not cacheable this time; live read already returned */ }
  return val;
}

// Same idea as cachedRead_, but keyed on the CONFIG version instead of the global
// one — so an assign/move/check-in (which bumps only global + feed) leaves it warm.
// Used for the Guides + Closed_Shifts reads, which change only on a close/reopen, a
// password change, or a direct sheet edit (shown within CONFIG_TTL).
function cachedReadConfig_(name, ttlSeconds, fn) {
  let cache = null, key = '';
  try {
    cache = CacheService.getScriptCache();
    key = 'rdc:' + name + ':' + configVersion_();
    const hit = cache.get(key);
    if (hit) return JSON.parse(hit);
  } catch (e) { cache = null; }
  const val = fn();
  try {
    if (cache) {
      const s = JSON.stringify(val);
      if (s.length < 95000) cache.put(key, s, ttlSeconds || PORTAL.CONFIG_TTL);
    }
  } catch (e) { /* value not cacheable this time; live read already returned */ }
  return val;
}

// Same idea as cachedRead_, but keyed on NEITHER version — only on `name` (which carries
// the guide set) + the TTL. For the manager's cross-guide LEDGER backstop, which is about
// PAST/today check-ins: a future ASSIGN/MOVE can't change a past check-in (so re-reading
// every guide ledger after each assign was pure waste — the worst offender when a manager
// assigns in a burst and every following poll then cold-reads every guide ledger, starving
// guides' loads behind it), and a CHECK-IN already lands on the FEED (the portal's union
// read shows it at once), so the backstop needn't re-open the ledger the instant guides are
// tapping check-ins either. It only has to CATCH a feed-less check-in eventually, which the
// TTL (and the hourly reconcile) cover. Version-independent = warm through both bursts.
function cachedReadStable_(name, ttlSeconds, fn) {
  let cache = null, key = '';
  try {
    cache = CacheService.getScriptCache();
    key = 'rds:' + name;                 // no version — survives assign AND check-in bursts
    const hit = cache.get(key);
    if (hit) return JSON.parse(hit);
  } catch (e) { cache = null; }
  const val = fn();
  try {
    if (cache) {
      const s = JSON.stringify(val);
      if (s.length < 95000) cache.put(key, s, ttlSeconds || PORTAL.CACHE_TTL);
    }
  } catch (e) { /* value not cacheable this time; live read already returned */ }
  return val;
}

/******************************************************
 * ADAPTIVE BACKPRESSURE — detect a forming execution queue and drain it.
 *
 * Every request runs as the owner, and Apps Script serialises those executions,
 * so a burst of guides polling builds a queue and CPU-throttles each load (its
 * time climbs). We keep a smoothed recent-load-time signal (EWMA) in the script
 * cache and map it to a level + a poll interval. When it's busy we tell clients
 * to poll LESS often — fewer concurrent executions, the queue drains, and the
 * level falls back to normal on its own. Level changes are logged, so a queue is
 * never a surprise. User actions are never throttled; only the passive refresh.
 ******************************************************/

// Pure: a smoothed load time -> {level, pollSec} (normal / busy / overloaded).
function contentionLevelFor_(ewmaMs) {
  const m = Number(ewmaMs || 0);
  if (m >= PORTAL.CONTENTION_OVER_MS) return { level: 'overloaded', pollSec: PORTAL.POLL_OVER_SEC };
  if (m >= PORTAL.CONTENTION_BUSY_MS) return { level: 'busy',       pollSec: PORTAL.POLL_BUSY_SEC };
  return { level: 'normal', pollSec: PORTAL.POLL_NORMAL_SEC };
}

// Read the current contention signal WITHOUT updating it (for health / timings views).
function readContention_() {
  try {
    const raw = CacheService.getScriptCache().get('portal:ewma');
    if (raw) {
      const parts = String(raw).split('|');
      const ewma = Number(parts[0]) || 0;
      const d = contentionLevelFor_(ewma);
      return { level: d.level, pollSec: d.pollSec, ewmaMs: ewma };
    }
  } catch (e) { /* ignore */ }
  const d = contentionLevelFor_(0);
  return { level: d.level, pollSec: d.pollSec, ewmaMs: 0 };
}

// Fold this request's total time into the EWMA, decide the contention level, and — only
// when the level CHANGES — log it to the Portal Log so a forming/clearing queue is visible.
// Returns {level, pollSec}. Best-effort; a cache miss just treats this load on its own.
function recordLoadSignal_(ms) {
  const now = Math.max(0, Number(ms) || 0);
  let ewma = now, prevLevel = '';
  try {
    const cache = CacheService.getScriptCache();
    const raw = cache.get('portal:ewma');
    if (raw) {
      const parts = String(raw).split('|');
      const prev = Number(parts[0]) || now;
      prevLevel = parts[1] || '';
      // Alpha 0.4: responsive to a building queue, not twitchy on a single blip.
      ewma = Math.round(0.4 * now + 0.6 * prev);
    }
    const decided = contentionLevelFor_(ewma);
    cache.put('portal:ewma', ewma + '|' + decided.level, 600);   // 10-min memory
    if (prevLevel && prevLevel !== decided.level) {
      portalLog_('loadLevel', ewma, true, prevLevel + ' -> ' + decided.level + ' (poll ' + decided.pollSec + 's)');
    }
    return decided;
  } catch (e) {
    return contentionLevelFor_(ewma);
  }
}

/******************************************************
 * DATA RETENTION (GDPR) — after PORTAL.DATA_RETENTION_MONTHS, clear guest NAME +
 * PHONE from the booking language tabs and the guide ledger. The row and its
 * anonymized data (counts, money, dates) are KEPT; only the two personal fields
 * are blanked. The Done tab already stores no name/phone. Guest PII in Gmail is
 * NOT touched here (a separate decision). Dry-run by default; nothing auto-runs
 * until a manager installs the monthly trigger.
 *   runDataRetentionDryRun()  -> report only, changes nothing
 *   runDataRetentionPurge()   -> actually clears
 *   installDataRetentionTrigger_() / removeDataRetentionTrigger_()
 ******************************************************/

// "yyyy-MM-dd" this many months ago — records strictly older than this get cleared.
function dataRetentionCutoffKey_(months) {
  const m = Number(months || PORTAL.DATA_RETENTION_MONTHS) || 12;
  const d = new Date(); d.setMonth(d.getMonth() - m);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

// Blank the given PII columns on rows whose date is older than the cutoff, keeping the row
// (counts/money/dates stay). Batched: one read + one write per PII column, and only on a
// real purge. Returns how many rows had PII cleared (or would be, on a dry run).
function purgeSheetPII_(sh, dateCol0, piiCols0, cutoffKey, dryRun) {
  if (!sh || sh.getLastRow() < 2) return 0;
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastCol <= Math.max(dateCol0, Math.max.apply(null, piiCols0))) return 0;
  const vals = sh.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const rows = [];
  for (let i = 0; i < vals.length; i++) {
    const dk = toDateKey_(vals[i][dateCol0]);
    if (!dk || dk >= cutoffKey) continue;                                  // recent or unparseable -> keep
    if (!piiCols0.some(c => String(vals[i][c] || '').trim() !== '')) continue;  // already anonymized
    rows.push(i);
  }
  if (!dryRun && rows.length) {
    piiCols0.forEach(c => {
      const col = sh.getRange(2, c + 1, lastRow - 1, 1).getValues();
      rows.forEach(i => { col[i][0] = ''; });
      sh.getRange(2, c + 1, lastRow - 1, 1).setValues(col);
    });
  }
  return rows.length;
}

function runDataRetentionDryRun() { return dataRetentionRun_(true); }
function runDataRetentionPurge() { return dataRetentionRun_(false); }

function dataRetentionRun_(dryRun) {
  const cutoff = dataRetentionCutoffKey_();
  const report = [];
  let total = 0;

  // 1) BookingSheet language tabs ("English Tours", …): Name(A)+Phone(B), Tour date(D).
  //    These normally hold only UPCOMING tours (completed ones move to the
  //    name/phone-free Done tab), so this mainly catches stale/stuck rows.
  try {
    bookingSS_().getSheets().forEach(sh => {
      const name = sh.getName();
      if (name.indexOf(PORTAL.BOOKING_TAB_SUFFIX) === -1 || /^done\b/i.test(name)) return;
      const n = purgeSheetPII_(sh, 3, [0, 1], cutoff, dryRun);
      if (n) { report.push('BookingSheet · ' + name + ': ' + n); total += n; }
    });
  } catch (e) { report.push('BookingSheet: read failed -> ' + e); }

  // 2) Guide ledger tabs (one per guide): Booking-name(E)+Phone(F), Date(A). This
  //    is the durable store of guest PII (check-in history kept for money records).
  try {
    const skip = { 'Rates': true, 'Unassigned': true };
    try { Object.keys(QUEUE_TABS).forEach(k => { skip[QUEUE_TABS[k]] = true; }); } catch (e) {}
    ledgerSS_().getSheets().forEach(sh => {
      const name = sh.getName();
      if (skip[name]) return;
      const header = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String) : [];
      if (header[0] !== 'Date' || header[4] !== 'Booking' || header[5] !== 'Phone') return;   // not a guide ledger tab
      const n = purgeSheetPII_(sh, 0, [4, 5], cutoff, dryRun);
      if (n) { report.push('Ledger · ' + name + ': ' + n); total += n; }
    });
  } catch (e) { report.push('Ledger: read failed -> ' + e); }

  writeDataRetentionReport_(dryRun, cutoff, total, report);
  console.log('Data retention (' + (dryRun ? 'DRY RUN' : 'PURGE') + '): ' + (dryRun ? 'WOULD clear' : 'cleared') +
    ' name+phone on ' + total + ' record(s) older than ' + cutoff + (report.length ? '\n  ' + report.join('\n  ') : ''));
  return { ok: true, dryRun: dryRun, cutoffDate: cutoff, records: total, byTab: report };
}

// Write a human-readable summary of the run onto the control sheet's "Data Retention" tab.
function writeDataRetentionReport_(dryRun, cutoff, total, report) {
  try {
    const ss = control_();
    const sh = ss.getSheetByName('Data Retention') || ss.insertSheet('Data Retention');
    const rows = [
      ['Last run', Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm:ss')],
      ['Mode', dryRun ? 'DRY RUN — nothing was changed' : 'PURGE — name + phone were cleared'],
      ['Retention period', PORTAL.DATA_RETENTION_MONTHS + ' months'],
      ['Cutoff (records older than this date are cleared)', cutoff],
      ['Records ' + (dryRun ? 'that WOULD be cleared' : 'cleared'), String(total)],
      ['By tab', report.length ? report.join('\n') : 'none'],
      ['', ''],
      ['How to use', 'runDataRetentionDryRun() shows what would be cleared (safe). ' +
        'runDataRetentionPurge() clears guest name+phone on records older than the cutoff, keeping ' +
        'counts + money. installDataRetentionTrigger_() turns on the monthly auto-purge; ' +
        'removeDataRetentionTrigger_() turns it off. Gmail confirmation emails are NOT touched here.']
    ];
    sh.clear();
    sh.getRange(1, 2, rows.length, 1).setNumberFormat('@');
    sh.getRange(1, 1, rows.length, 2).setValues(rows);
    sh.getRange(1, 1, rows.length, 1).setFontWeight('bold');
    sh.setColumnWidth(1, 340); sh.setColumnWidth(2, 560);
  } catch (e) { console.log('writeDataRetentionReport_: ' + e); }
}

// Enable the monthly auto-purge (a manager runs this ONCE; nothing auto-runs otherwise).
function installDataRetentionTrigger_() {
  removeDataRetentionTrigger_();
  ScriptApp.newTrigger('runDataRetentionPurge').timeBased().onMonthDay(1).atHour(4).create();
  return 'Data-retention monthly auto-purge INSTALLED (day 1, ~04:00 Madrid).';
}
function removeDataRetentionTrigger_() {
  let n = 0;
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'runDataRetentionPurge') { try { ScriptApp.deleteTrigger(t); n++; } catch (e) {} }
  });
  return 'Removed ' + n + ' data-retention trigger(s).';
}

// The p-th percentile (0-100) of a numeric array. Nearest-rank, no interpolation.
function percentile_(arr, p) {
  const a = (arr || []).filter(x => typeof x === 'number' && !isNaN(x)).slice().sort((x, y) => x - y);
  if (!a.length) return 0;
  const rank = Math.ceil((p / 100) * a.length);
  return a[Math.min(a.length - 1, Math.max(0, rank - 1))];
}

// Aggregate the raw Portal Log rows into per-action timing stats (count/p50/p95/max/
// errors/status). Pure and testable.
function summarisePortalTimings_(rows, slowMs) {
  const slow = Number(slowMs || 6000);
  const by = {};
  (rows || []).forEach(r => {
    const action = String((r[1] != null ? r[1] : '')).trim();
    if (!action) return;
    const ms = Number(r[2] || 0);
    const ok = String(r[3] || '') === 'OK';
    const g = by[action] || (by[action] = { ms: [], errors: 0 });
    g.ms.push(ms);
    if (!ok) g.errors++;
  });
  return Object.keys(by).sort().map(action => {
    const g = by[action];
    const p50 = percentile_(g.ms, 50), p95 = percentile_(g.ms, 95);
    const max = g.ms.reduce((m, x) => Math.max(m, x), 0);
    return { action, count: g.ms.length, errors: g.errors, p50, p95, max,
             status: (p95 > slow || g.errors > 0) ? 'REVIEW' : 'OK' };
  });
}

// Timing report: read the Portal Log and print it (and write a "Portal Timing" tab)
// showing how long each portal action really takes — count, p50, p95, max, and a REVIEW
// flag for anything slower than PORTAL.SLOW_MS or erroring. Run from the editor to judge,
// from real usage, whether the portal is fast enough.
function portalTimingReport() {
  const ss = control_();
  const log = ss.getSheetByName('Portal Log');
  if (!log || log.getLastRow() < 2) { console.log('No Portal Log data yet — use the portal, then run this.'); return []; }
  const rows = log.getRange(2, 1, log.getLastRow() - 1, 5).getValues();
  const stats = summarisePortalTimings_(rows, PORTAL.SLOW_MS);

  const table = [['Action', 'Count', 'Errors', 'p50 ms', 'p95 ms', 'max ms', 'Status']]
    .concat(stats.map(s => [s.action, s.count, s.errors, s.p50, s.p95, s.max, s.status]));
  let out = ss.getSheetByName('Portal Timing') || ss.insertSheet('Portal Timing');
  out.clear();
  out.getRange(1, 1, table.length, table[0].length).setValues(table);
  out.getRange(1, 1, 1, table[0].length).setFontWeight('bold');
  out.setFrozenRows(1);

  console.log('================ PORTAL TIMING (from ' + rows.length + ' logged ops) ================');
  table.forEach(r => console.log(r.join('  |  ')));
  const review = stats.filter(s => s.status === 'REVIEW');
  console.log(review.length ? ('REVIEW: ' + review.map(s => s.action).join(', ') + ' (slow or erroring)')
                            : 'All actions within the ' + PORTAL.SLOW_MS + 'ms budget.');
  return stats;
}

// action=timings -> read-only diagnostic. Returns the per-action aggregate
// (count/p50/p95/max/status) AND the newest raw Portal Log rows, so the portal's real
// speed can be checked on demand without opening the editor. `n` (default 40, max 200) =
// how many newest raw rows to return. No PII: the detail column holds only phase timings
// and a tour's date/time/language.
function apiTimings_(p) {
  const ss = control_();
  const log = ss.getSheetByName('Portal Log');
  if (!log || log.getLastRow() < 2) return { ok: true, count: 0, stats: [], recent: [] };
  const all = log.getRange(2, 1, log.getLastRow() - 1, 5).getValues();
  const stats = summarisePortalTimings_(all, PORTAL.SLOW_MS);
  const n = Math.max(1, Math.min(200, Number((p && p.n) || 40)));
  const recent = all.slice(-n).map(function (r) {
    return { when: String(r[0]), action: String(r[1]), ms: Number(r[2] || 0),
             result: String(r[3]), detail: String(r[4] || '') };
  });
  return { ok: true, count: all.length, slowMs: PORTAL.SLOW_MS, contention: readContention_(), stats: stats, recent: recent };
}

// Serialize the response for the browser. With a callback name it's JSONP (a
// <script> tag the page can load cross-origin); without one, it's plain JSON.
function jsonp_(callback, obj) {
  const json = JSON.stringify(obj);
  const body = callback ? `${callback}(${json});` : json;
  return ContentService
    .createTextOutput(body)
    .setMimeType(callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}


/******************************************************
 * 3. ACTIONS
 ******************************************************/

// Check a submitted password against the one stored for a guide. Passwords live in
// the Control sheet as PLAINTEXT on purpose: a manager logs in AS a guide by
// copy-pasting that guide's password, which only works if it stays readable. (These
// are staff portal credentials in an access-controlled sheet, not guest data.)
function verifyPassword_(stored, submitted) {
  const s = String(stored == null ? '' : stored);
  return s !== '' && s === String(submitted == null ? '' : submitted);   // non-empty and an exact match
}

// Management tool to set or reset a guide's password from the editor:
//   setGuidePassword('guide@email.com', 'new-password')
// Written as plaintext (see verifyPassword_) so a manager can read it back.
function setGuidePassword(email, newPassword) {
  // Validate the inputs before touching the sheet.
  const e = String(email || '').trim().toLowerCase();
  const pw = String(newPassword || '');
  if (!e || pw.length < 6) throw new Error('Give an email and a password of at least 6 characters.');

  // Open the Guides tab and work out which columns hold email + password.
  const sh = control_().getSheetByName(PORTAL.GUIDES_TAB);
  if (!sh) throw new Error('Guides tab not found');
  const values = sh.getDataRange().getValues();
  const cols = guideColumns_(values[0].map(function (h) { return String(h).trim(); }));

  // Find the matching guide row, write the new password as text, and refresh caches.
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][cols.emailCol] || '').trim().toLowerCase() === e) {
      sh.getRange(i + 1, cols.passwordCol + 1).setNumberFormat('@').setValue(pw);   // '@' forces text
      bumpCacheVersion_();
      bumpConfigVersion_();          // the Guides read is config-versioned, so bump that too
      return 'Password set for ' + e + ' (readable in the Guides tab).';
    }
  }
  throw new Error('No guide with email ' + e);
}

// action=login -> { ok, token, guide } : check the credentials, hand back a token.
// --- lane routing (2-lane split) -------------------------------------------
// Which execution lane a person belongs to: "A" (primary deployment) or "B" (the
// second account's deployment). BOTH lanes read the SAME live data; the split just
// stops guides and managers serializing against each other on one owner's runtime.
// The assignment is an editable config — Script Property PORTAL_LANE_MAP, a JSON map
// of { normalized-name: "A"|"B" } — so the LIVE partition can be set from measured
// load WITHOUT redeploying the front-end. Anyone not in the map falls back to a stable
// hash of their name, giving an even ~50/50 default split (what staging uses for now).
function laneForGuide_(name) {
  // HARD SAFETY GATE: the split only exists while shared state is ON. With the flag OFF every
  // person is lane "A" (the primary), so even if the lane-routing front-end is already live it
  // stays single-lane — the two-lane split literally cannot activate without the shared store
  // that makes it safe. Flipping PORTAL_SHARED_STATE ON is the one switch that turns it on.
  if (!sharedStateOn_()) return 'A';
  // OVERLAY-PRESERVING ROLLBACK: force everyone onto lane A (info) while shared state stays ON, so
  // the shared tab remains the source of truth and no overlay set during the split is lost. Read
  // from THIS script's own property (not the shared tab) so it works even if the tab is the thing
  // misbehaving; set it on BOTH lanes to collapse to single-lane. (vs flag OFF, which reverts.)
  try { if (String(PropertiesService.getScriptProperties().getProperty('PORTAL_FORCE_SINGLE_LANE') || '').toUpperCase() === 'ON') return 'A'; } catch (e) {}
  const key = normName_(name || '');
  let map = null;
  // Read the partition from SHARED state (when PORTAL_SHARED_STATE is ON both lanes read the
  // same map from the one Control tab — so a single setlanemap updates everyone, no hand-sync).
  try { const raw = portalStateGet_('PORTAL_LANE_MAP'); if (raw) map = JSON.parse(raw); } catch (e) { map = null; }
  // 1) Known guide (active or inactive) → their assigned lane.
  if (map && map[key]) return (map[key] === 'B') ? 'B' : 'A';
  // 2) NEW / unmapped guide → the lane with FEWER people (the lighter lane), so a newcomer
  //    lands where there's less work and the split self-balances as the team grows.
  if (map) {
    let a = 0, b = 0;
    Object.keys(map).forEach(function (k) { (map[k] === 'B') ? b++ : a++; });
    if (a !== b) return (a < b) ? 'A' : 'B';
  }
  // 3) No map yet (or a dead-even tie): a stable name hash keeps the split deterministic + even.
  let h = 0; for (let i = 0; i < key.length; i++) h = (h + key.charCodeAt(i)) % 1000003;
  return (h % 2 === 0) ? 'A' : 'B';
}

// Manager-gated on live (ENV-open on staging): set/merge the lane partition PORTAL_LANE_MAP.
// Pass map=<JSON {name:"A"|"B"}> to assign (merged onto the current map, so you can move ONE
// guide without resending everyone), or clear=1 to wipe it (back to the lighter-lane default).
function setLaneMap_(p) {
  const props = PropertiesService.getScriptProperties();
  const isStaging = String(props.getProperty('ENV') || '') === 'staging';
  if (!isStaging) { const gate = requireManagerToken_(p); if (gate) return gate; }   // live: managers only
  if (p.clear) { portalStateSet_('PORTAL_LANE_MAP', ''); return { ok: true, cleared: true }; }
  let incoming;
  try { incoming = JSON.parse(p.map || '{}'); } catch (e) { return { ok: false, error: 'map is not valid JSON' }; }
  let cur = {};
  try { const raw = portalStateGet_('PORTAL_LANE_MAP'); if (raw) cur = JSON.parse(raw) || {}; } catch (e) { cur = {}; }
  Object.keys(incoming).forEach(function (k) { cur[normName_(k)] = (String(incoming[k]).toUpperCase() === 'B') ? 'B' : 'A'; });
  portalStateSet_('PORTAL_LANE_MAP', JSON.stringify(cur));
  let a = 0, b = 0; Object.keys(cur).forEach(function (k) { (cur[k] === 'B') ? b++ : a++; });
  return { ok: true, count: Object.keys(cur).length, laneA: a, laneB: b };
}

function apiLogin_(p) {
  __RRX = {};

  // Require both fields.
  const email = String(p.email || '').trim().toLowerCase();
  const password = String(p.password || '');
  if (!email || !password) return { ok: false, error: 'Missing email or password' };

  // Look the guide up by email.
  const guide = findGuideByEmail_(email);
  if (!guide) return { ok: false, error: 'No guide with that email' };

  // Check the password (plaintext match), then that the account is still active.
  if (!verifyPassword_(guide.password, password)) return { ok: false, error: 'Wrong password' };
  if (!guide.active) return { ok: false, error: 'This guide account is inactive' };

  // Success: issue a signed token and return the guide's name + languages + lane.
  // `lane` tells the phone which deployment to talk to (the 2-lane split); the current
  // client ignores it until the lane-routing build lands, so this is safe to ship early.
  return {
    ok: true,
    token: makeToken_(guide.name),
    lane: laneForGuide_(guide.name),
    guide: { name: guide.name, languages: guide.languages }
  };
}


// action=tours -> { ok, guide, tours:[...], schedule:[...] } : the whole portal view
// for one logged-in user. A manager sees everyone; a guide sees only their own tours.
// WHOLE-RESPONSE cache for the tours load. A guide (or the manager) polling every ~30s
// with nothing changed is the common case; without this each such poll still re-opens the
// sheets and re-assembles. Here the entire prior response is served from CacheService,
// keyed on WHO is asking + the window + BOTH the global and feed versions — so an assign
// (global bump) or a check-in (feed bump) misses and rebuilds, and a stale assignment or
// check-in can never be served. A short TTL bounds the rare ledger-backstop edge. Fail-open
// and size-guarded (a big manager payload just isn't cached, so it falls back to a live
// build). This is the step that takes a routine poll fully OFF the sheets.
var RESP_CACHE_TTL = 25;            // seconds; correctness comes from the version keys, not this
function toursResponseCacheGet_(key) {
  try { const h = CacheService.getScriptCache().get(key); return h ? JSON.parse(h) : null; }
  catch (e) { return null; }
}
function toursResponseCachePut_(key, val) {
  try {
    const s = JSON.stringify(val);
    if (s.length < 95000) CacheService.getScriptCache().put(key, s, RESP_CACHE_TTL);
  } catch (e) { /* not cacheable this time; the live response already returned */ }
}

function apiTours_(p) {
  __RRX = {};                       // request boundary: fresh per-load memo (see doGet)

  // A tiny stopwatch. _t('name', fn) runs fn, adds how long it took under `name`, and
  // returns fn's result; the collected times go back as `timings`, so a slow load
  // shows exactly which phase cost the milliseconds. A cached phase reads ~0ms.
  const T = {};
  const _t = (k, fn) => { const s = Date.now(); const r = fn(); T[k] = (T[k] || 0) + (Date.now() - s); return r; };

  // Authenticate. No valid token -> ask the user to log in again.
  const name = _t('tok', function () { return requireToken_(p.token); });
  if (!name) return { ok: false, error: 'Session expired, please log in again' };

  const today = todayKey_();
  const windowDays = Math.min(PORTAL.UPCOMING_DAYS, Math.max(1, Number(p.days) || PORTAL.MANAGER_WINDOW_DAYS));

  // Whole-response cache: a repeated poll with nothing changed returns the prior response
  // instantly — before `me`, the feed read, or any assembly — so it does ZERO sheet work and
  // frees the serialized runtime for loads that actually have changes. `now` is re-stamped
  // so the phone's "Updated" time stays truthful. (We read both versions ONCE here; this
  // execution is read-only and the runtime is serialized, so they can't change under us.)
  // ⚠ WHAT MIGHT FAIL: this serves a WHOLE prior response, so correctness rests entirely on
  // the key. It is safe ONLY while every change that alters the response bumps one of these
  // two versions: a portal assign/move/close/no-show bumps cacheVersion_, a check-in/uncheckin
  // bumps feedCacheVersion_. A change that bumps NEITHER would be served stale for up to
  // RESP_CACHE_TTL (25 s). (A NEW BOOKING arriving from the Booking project writes the shared
  // BookingSheet without bumping these — but that was already true of the bk:/asm: caches, and
  // the 25 s TTL bounds it; the manager sees it within the minute.) If you add a mutation,
  // bump a version in it or add a term here.
  const respKey = 'resp:' + normName_(name) + ':' + windowDays + ':' + respVersion_();
  const respHit = toursResponseCacheGet_(respKey);
  if (respHit) {
    respHit.now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm:ss');
    respHit.timings = { cache: 1 };
    return respHit;
  }

  // Work out who is asking and how many days to load. Both roles load a small near
  // window by default and widen it with "Load more"; UPCOMING_DAYS is only the
  // ceiling. Computed BEFORE the build, so we expand only the days actually shown.
  const me = _t('me', function () { return findGuideByName_(name); });
  const isManager = !!(me && me.manager);
  const offerHorizonDays = windowDays;

  // Read the bookings. Reservations, check-ins and the assigned guide all come from
  // the single "Portal Feed" tab in ONE cached read. Keying it on feedCacheVersion_
  // lets a check-in refresh just this read next load, leaving the schedule/guides/
  // weekly caches warm. If the feed tab is missing (first rollout or a broken feed),
  // fall back to scanning the language tabs instead.
  // Stage 2 (file read-model): when READMODEL_READ=ON and the file is CURRENT (same version), serve
  // the whole read-model from the private Drive file — no feed Sheet read, no assemble. Any problem
  // (flag off, missing/unreadable, or a mutation since the build) leaves RM null and the normal
  // Sheet path below runs unchanged, so a change is never missed. (Rebuild-on-mutation = Stage 3.)
  const RM = _t('rmfile', function () { return readModelFromFile_(offerHorizonDays); });

  const feedRead = RM ? { byKey: RM.feed, hasFeed: true } : _t('book', function () {
    // Same cache key cachedRead_('bk:'+feedVer) would build, but we manage it by hand so we
    // can cache ONLY a successful feed read. A hasFeed:false result must NOT be cached: the
    // feed read can miss transiently (the BookingSheet momentarily unreadable under
    // contention — "Service Spreadsheets failed" — or the feed empty for an instant mid-
    // rebuild), and a cached miss would poison the WHOLE TTL window: every poll in it would
    // drop to the slow no-feed + ledger fallback until a mutation or the TTL cleared it.
    // Not caching the miss makes one miss cost ONE load; the next poll re-reads and recovers.
    const ckey = 'rd:bk:' + feedCacheVersion_() + ':' + cacheVersion_();
    let cache = null;
    try { cache = CacheService.getScriptCache(); const hit = cache.get(ckey); if (hit) return JSON.parse(hit); }
    catch (e) { cache = null; }
    // Retry the open ONCE on a transient miss before giving up for this one load.
    let f = readPortalFeed_();
    if (!f) { try { Utilities.sleep(120); } catch (e) {} f = readPortalFeed_(); }
    if (f) {
      const val = { byKey: f, hasFeed: true };
      try { if (cache) { const s = JSON.stringify(val); if (s.length < 95000) cache.put(ckey, s, PORTAL.CACHE_TTL); } } catch (e) {}
      return val;
    }
    return { byKey: readBookingsIndex_(), hasFeed: false };   // miss: NOT cached, so the next poll recovers
  });
  const bookingsByKey = feedRead.byKey;
  const hasFeed = feedRead.hasFeed;

  // Build the shift list (which tours exist + who is assigned to each).
  let schedule;
  if (RM) {
    // The file already holds the full-horizon assembled schedule (built from the SAME feed in RM),
    // so just slice it to this load's window — no assemble, no Sheet read. Consistent by construction.
    const maxKey = addDaysKey_(today, offerHorizonDays);
    schedule = _t('rm.slice', function () {
      return RM.schedule.filter(function (x) { return x.dateKey >= today && x.dateKey <= maxKey && !shiftIsOver_(x.dateKey, x.minutes); });
    });
  } else if (hasFeed) {
    // Normal path: assignments come from the feed's Guide column, so a poll never
    // reads the schedule grids. The assembled STRUCTURE is cached because it is pure
    // CPU over already-read data that would otherwise re-run on every poll. It is NOT
    // keyed on feedCacheVersion_ — a check-in changes only M/N counts, not structure,
    // so tapping check-ins must not rebuild it. An assign/move/close bumps the global
    // version (via cachedRead_), which invalidates it at once, so it can never serve a
    // stale assignment. The fresh bookings + check-ins are attached per request below.
    schedule = _t('assemble', function () {
      return cachedRead_('asm:' + offerHorizonDays, PORTAL.CACHE_TTL, function () {
        // Fast path: use the pre-built "near-future Portal feed" tab when it is current
        // (same global version = no assign/move/overlay since it was built). It holds the
        // full horizon, so slice it to this load's window. This is what makes a normal
        // load and "Load more" fast — no cold assembly.
        const pre = _t('nfpf', function () { return readNearFuturePortalFeed_(); });
        if (pre && pre.schedule.length) {
          const maxKey = addDaysKey_(today, offerHorizonDays);
          const s = pre.schedule.filter(x =>
            x.dateKey >= today && x.dateKey <= maxKey && !shiftIsOver_(x.dateKey, x.minutes));
          // Reuse the snapshot's STRUCTURE but recompute assignments + overlays from the
          // FRESH feed, so a just-made assign/move/clear/2nd-guide/no-show shows at once
          // (no ~5-min stale window) without a cold assemble. reapply returns false when a
          // brand-new slot appeared that the snapshot lacks -> fall through to the cold build.
          if (s.length && _t('nfpf.reapply', function () { return reapplySnapshotMutations_(s, bookingsByKey, today, maxKey); })) {
            return s;
          }
        }
        // Fallback (tab absent / unreadable / stale right after a change): build the
        // window live. Each overlay is timed on its own so a cold load shows its cost.
        const s = _t('asm.build', function () { return buildScheduleFromFeed_(bookingsByKey, offerHorizonDays); });
        _t('asm.weekly', function () { appendWeeklyScheduleShifts_(s, offerHorizonDays); return 0; });  // empty recurring slots
        _t('asm.cleared', function () { applyClearedOverlay_(s); return 0; });   // a manager "clear" survives the feed path
        _t('asm.def', function () { applyWeeklyDefaults_(s); return 0; });       // recurring default guide
        _t('asm.2nd', function () { applySecondGuideOverlay_(s); return 0; });   // full-tour second guide
        _t('asm.nos', function () { applyNoShowOverlay_(s); return 0; });        // full no-show
        _t('asm.lang', function () { enforceLanguageCapability_(s); return 0; }); // SAFETY NET: drop wrong-language guides
        _t('asm.sort', function () { sortSchedule_(s); return 0; });
        return s;
      });
    });
  } else {
    // No-feed fallback: read the schedule grid directly, then apply the same overlays.
    schedule = _t('sched', function () { return cachedRead_('sched', PORTAL.CACHE_TTL, readSchedule_); });
    _t('assemble', function () {
      appendOrphanBookingShifts_(schedule, bookingsByKey);
      appendWeeklyScheduleShifts_(schedule, offerHorizonDays);
      applyClearedOverlay_(schedule);
      applyWeeklyDefaults_(schedule);
      applySecondGuideOverlay_(schedule);   // full-tour second guide
      applyNoShowOverlay_(schedule);        // full no-show
      enforceLanguageCapability_(schedule); // SAFETY NET: drop wrong-language guides
      sortSchedule_(schedule);
      return 0;
    });
  }

  // CHECK-INS come from the FEED, which is authoritative. apiSave_ writes every check-in
  // to the feed (cols M/N) the instant it happens, under the same lock as the ledger write;
  // and the guest list a manager checks in from (apiShiftGuests_) is itself built ONLY from
  // the feed — so a check-in can only ever target a booking that already has a feed row.
  // That lets us DROP the per-load ledger union: we no longer open each assigned guide's
  // monthly Ledger tab on every manager poll (the ~3s that dominated the load and
  // serialized against — and timed out — the guides' own reloads during an assign burst).
  //
  // Safety net, so "never miss a check-in" still holds without the union:
  //   • The feed write in apiSave_ now retries + logs on failure (writeFeedCheckins_), so a
  //     ledger-only check-in becomes rare AND visible instead of silent.
  //   • The hourly reconcilePortalFeed_ pushes ledger -> feed (line ~3715), re-adding any
  //     check-in that reached the ledger but not the feed.
  // The Ledger stays the durable money record. The file read-model, when present, still
  // carries baked-in check-ins (RM.checkins), so a warm manager load is feed + file, no
  // Sheet ledger read at all.
  const guidesForLedger = function () {
    const g = {}; g[name] = true;
    if (isManager) schedule.forEach(s => { if (s.dateKey <= today) (s.assigned || []).forEach(x => { if (x) g[x] = true; }); });
    return Object.keys(g);
  };
  // When the FEED is present (the normal path) it already carries every check-in — apiSave_
  // writes M/N under the same lock as the ledger, and the guest list a manager checks in from
  // (apiShiftGuests_) is itself feed-sourced — so we DON'T open each assigned guide's monthly
  // Ledger tab (the ~3s that dominated the manager load and serialized against the guides'
  // own reloads). The net for a feed write that ever missed: the write is now hardened
  // (writeFeedCheckins_ retries + logs) and the hourly reconcilePortalFeed_ pushes ledger ->
  // feed. When the feed is ABSENT (first rollout / broken feed) the fallback bookings come
  // from the language tabs, which have NO check-in column — so THERE we must still union the
  // ledger, exactly as before, or a check-in would vanish. Guides are always feed-only.
  const ledger = RM ? { checkins: RM.checkins || {}, reservations: {} }
    : (hasFeed || !isManager) ? { checkins: {}, reservations: {} }
    : _t('ledger', function () {
        try {
          const guides = guidesForLedger();
          // Keyed on the guide set + TTL alone (cachedReadStable_), independent of both cache
          // versions, so an assign/check-in burst can't force a cold re-read of every ledger.
          return cachedReadStable_('led:' + guides.slice().sort().join(','),
                                   PORTAL.CACHE_TTL, function () { return readLedgerForGuides_(guides); });
        } catch (e) {
          return { checkins: {}, reservations: {} };   // transient ledger error: degrade to feed-only
        }
      });
  let priorCheckins = ledger.checkins;              // feed-authoritative when hasFeed; ledger union only on the no-feed fallback
  const g2ck = checkinGuide2Set_();                 // bookingId -> dateKey for guests checked in under a 2nd guide

  // A finished tour's feed rows age out at 23:00, so a tour that already ran but lost
  // its feed rows pulls its guest list from the Completed Log (and the ledger).
  // Only STRICTLY-PAST days can be in that state: today's feed rows are still present
  // (they haven't aged out yet), so a today slot with no rows is simply empty — not
  // "lost" — and needs no backfill. Gating on `< today` (not `<= today`) means a normal
  // forward load (today..+3, no past dates) never backfills, so it never opens the ledger.
  const needBackfill = schedule.some(s => s.dateKey < today &&
    !((bookingsByKey[shiftKey_(s.dateKey, s.minutes, s.language)] || []).length));
  if (needBackfill) {
    _t('backfill', function () {
      const doneByKey = cachedRead_('cl', PORTAL.CACHE_TTL, readCompletedLogReservations_);
      // A finished tour aged its feed rows out AND isn't in the Completed Log yet — only
      // THEN open the Ledger for its roster. This is now the ONLY read-time ledger touch,
      // and it fires on a backfill (a past tour missing its rows), never on a normal load.
      // RM already carries reservations when the file read-model is on.
      let ledgerByKey = ledger.reservations || {};
      if (isManager && !Object.keys(ledgerByKey).length) {
        try { ledgerByKey = readLedgerForGuides_(guidesForLedger()).reservations || {}; }
        catch (e) { ledgerByKey = {}; }               // transient ledger error: fall back to Completed Log only
      }
      new Set(Object.keys(doneByKey).concat(Object.keys(ledgerByKey))).forEach(k => {
        if (!bookingsByKey[k] || !bookingsByKey[k].length) {
          bookingsByKey[k] = doneByKey[k] || ledgerByKey[k];
        }
      });
      return 0;
    });
  }

  // A closed (deleted) shift stays hidden ONLY while it is empty — closing frees
  // its guide and stops a Weekly_Schedule offer from re-surfacing an empty slot.
  // But a close must NEVER swallow a real booking: a NEW reservation landing on a
  // previously-closed slot (same date|time|language) has to resurface it, or the
  // guest is invisible and unassigned. Maxim: cannot miss a booking. So a closed
  // shift is dropped only when it has no matching (private/regular) reservation;
  // once one exists the slot reappears (Not assigned) for the manager to staff.
  schedule = _t('closed', function () {
    const closed = readClosedShifts_();
    return schedule.filter(s =>
      !isShiftClosed_(closed, s) ||                           // not closed -> show
      bookingsForShift_(bookingsByKey, s).length > 0);        // closed but has a real booking -> resurface
  });

  // Two private tours at the SAME slot become TWO cards (one per private booking),
  // each with its own guest + check-in — done here, per request, because the
  // pre-built feed only carries one private shell per slot.
  schedule = expandPrivateCards_(schedule, bookingsByKey);

  // PRIVATE tours only appear once someone is SIGNED UP: a private slot is never a
  // standing "empty card" (a manager may pre-assign the private guide, but the card
  // stays hidden until a real private booking exists). Regular/SF tours are
  // unaffected. Maxim: cannot miss a booking — a private card with a booking always
  // shows.
  schedule = schedule.filter(s => !s.private || bookingsForShift_(bookingsByKey, s).length > 0);

  const mine = schedule.filter(s => s.assigned.some(a => sameName_(a, name)));

  // A guide on OVERLAPPING tours (10:00 + 10:30) leads both groups at once, so their
  // guests combine toward the 20 cap -> both cards flag full. Computed over the WHOLE
  // schedule (not just `mine`) so every one of a guide's concurrent tours is counted.
  const overloaded = _t('overload', function () { return overloadedShiftKeys_(schedule, bookingsByKey); });

  const tours = _t('mine', function () { return mine.map(shift => {
    const key = shiftKey_(shift.dateKey, shift.minutes, shift.language);
    // A private shift shows only its private booking(s); a regular shift only
    // the non-private ones. That's what splits Fake (regular) from Fake 2 (private).
    const bookings = bookingsForShift_(bookingsByKey, shift)
      .map(b => {
        const kk = key + '|' + b.bookingId;
        const ck = priorCheckins[kk];                 // ledger check-in, if any
        const feedCk = (b.feedCheckedIn != null);     // feed check-in, if any
        const isCk = feedCk || !!ck;                  // UNION: checked in on either
        return {
          bookingId: b.bookingId,
          name: b.name,
          phone: b.phone,
          source: b.source,
          guests: b.guests,               // adults
          children: Number(b.children || 0),
          infants: Number(b.infants || 0),
          paid: isPaidSource_(b.source),
          income: Number(b.income || 0),
          isPrivate: /privat/i.test(b.note || ''),
          note: String(b.note || ''),
          manualNote: String(b.manualNote || ''),   // editable per-booking note
          checked: isCk,
          checkedIn: feedCk ? Number(b.feedCheckedIn)
                            : (ck ? Number(ck.n) : Number(b.guests || 0)), // feed, else ledger, else booked default
          checkedAt: feedCk ? String(b.feedCheckedAt || '') : (ck ? (ck.at || '') : ''),
          guideIndex: g2ck[b.bookingId] || 1          // which guide (1..4) checked them in
        };
      });

    const bookedGuests = bookings.reduce((s, b) => s + Number(b.guests || 0), 0);
    const bookedChildren = bookings.reduce((s, b) => s + Number(b.children || 0), 0);
    const checkedGuests = bookings.reduce((s, b) => s + (b.checked ? Number(b.checkedIn || 0) : 0), 0);
    // "Full" GROUP tour: at the cap the card is outlined red (assign a 2nd guide +
    // reopen). Private tours are never capped. Children free up to 5, then half each
    // (fullTourCount_). A guide's OVERLAPPING tours are combined (overloadedShiftKeys_),
    // so two concurrent tours can flag full even if neither alone reaches 20.
    const fullCount = shift.private ? 0 : (Number(overloaded[shiftKeyFull_(shift)]) || 0);
    const full = fullCount >= PORTAL.TOUR_FULL_THRESHOLD;
    const guidesWanted = full ? guidesWantedFor_(fullCount) : 1;   // 20->2, 40->3, 60->4

    const id = key + '|' + variantKey_(shift.sfExt, shift.private, shift.privIndex);
    return {
      id,
      dateKey: shift.dateKey,
      dateText: shift.dateText,
      day: shift.day,
      time: shift.time,          // display "11:00"
      timeLabel: shift.timeLabel, // display "11:00 AM"
      language: shift.language,
      coGuides: shift.assigned.filter(a => !sameName_(a, name)),
      status: shift.status,
      isPrivate: !!shift.private,
      sfExt: !!shift.sfExt, tourName: shift.tourName || (shift.sfExt ? 'SF' : '3h'),
      bookedGuests,
      bookedChildren,
      checkedGuests,
      full,
      needsSecondGuide: full && shift.assigned.length < 2,
      needsMoreGuides: full && shift.assigned.length < guidesWanted,
      understaffed: full && shift.assigned.length < guidesNeededFor_(fullCount),   // red outline ONLY until enough guides for 20/guide
      guidesWanted: guidesWanted,
      guide: shift.assigned[0] || '',   // slot-1 guide, so a co-guide's save credits the right tab
      secondGuide: shift.secondGuide || '',
      extraGuides: shift.extraGuides || [],
      noShow: !!shift.noShow,
      noShowGuide: shift.noShowGuide || '',
      bookings
    };
  }); });

  // Shared tour list (shown to every guide): only THIS WEEK (today .. Sunday),
  // so the compact list stays scannable. The manager "All tours" tab below uses
  // the full upcoming window instead.
  const weekEnd = weekEndKey_();
  let thisWeek = schedule.filter(s => s.dateKey <= weekEnd);

  // A guide sees every ASSIGNED tour (so they know who is working), plus the
  // UNASSIGNED ones they could actually take: their own language, and no clash
  // with their own shifts (same 5h separation rule the assigner uses). That way
  // they can offer to cover an open tour without being shown ones they can't do.
  // Managers keep seeing everything.
  thisWeek = visibleShiftsForGuide_(thisWeek, mine, me, isManager);

  const scheduleView = thisWeek.map(s => ({
    dateKey: s.dateKey, dateText: s.dateText, day: s.day,
    time: s.time, language: s.language, assigned: s.assigned, status: s.status,
    private: !!s.private
  }));

  // Managers get the full My-tours-style view of EVERY tour (with bookings +
  // check-ins), and can save on a guide's behalf.
  let allTours = [];
  let guidesByLanguage = null;
  let guideTourTypes = null;   // { name: {threeH, sf} } — lets the client's "Open a schedule" forms offer the right guides per type
  if (isManager) _t('mgrGuides', function () {
    const mg = RM ? { byLang: RM.guidesByLanguage || {}, tourTypes: RM.guideTourTypes || {}, vacations: RM.guideVacations || {} } : managerGuidesByLanguage_();
    guidesByLanguage = mg.byLang;
    guideTourTypes = mg.tourTypes;
    return 0;
  });
  // The manager "All tours" list is windowed too: build up to windowDays ahead, and
  // set hasMore while the window hasn't reached the full horizon, so the client can
  // offer "Load more" (a wider request regenerates the further-out slots + bookings).
  const managerHorizon = addDaysKey_(today, windowDays);
  const hasMore = windowDays < PORTAL.UPCOMING_DAYS;
  // The assign-dropdown's per-guide availability DOTS (free / overlap / busy / vacation /
  // unavailable) are NO LONGER computed here for every card. Computing a dot for every guide
  // on every shift — a wall of empty offer cards, all languages, every day — was the mgrOpts
  // cost that ran 4-6s on a manager poll under CPU throttling. Instead each card carries only
  // its cheap eligible-guide LIST (built inline below), and the DOTS are computed ON THE PAGE
  // from three small inputs we send ONCE per load — availSlots (who ticked which slot),
  // guideVacations, and the tours themselves (who is already assigned where). The client's
  // guideStatus() is a 1:1 mirror of guideStatusesForShift_ below, so a dot shows instantly on
  // every card (empty ones included) with zero per-poll server cost and nothing to fetch.
  // apiGuideOpts_ (action=guideopts) still computes the same dots server-side and stays as a
  // verified fallback, but the live client no longer calls it.
  if (isManager) _t('mgrTours', function () {
    // Check-ins come from the targeted ledger read above, so a check-in shows no
    // matter which assigned guide on the tour tapped it.
    allTours = schedule.filter(s => s.dateKey <= managerHorizon).map(shift => {
      const key = shiftKey_(shift.dateKey, shift.minutes, shift.language);
      const primary = shift.assigned[0] || '';
      const bookings = bookingsForShift_(bookingsByKey, shift)
        .map(b => {
          const kk = key + '|' + b.bookingId;
          const cke = priorCheckins[kk];              // ledger check-in, if any
          const feedCk = (b.feedCheckedIn != null);   // feed check-in, if any
          const isCk = feedCk || !!cke;               // UNION: checked in on either
          return {
            bookingId: b.bookingId, name: b.name, phone: b.phone, source: b.source, guests: b.guests,
            children: Number(b.children || 0), infants: Number(b.infants || 0),
            income: Number(b.income || 0),
            paid: isPaidSource_(b.source), isPrivate: /privat/i.test(b.note || ''),
            note: String(b.note || ''),
            manualNote: String(b.manualNote || ''),
            checked: isCk,
            checkedIn: feedCk ? Number(b.feedCheckedIn) : (cke ? Number(cke.n) : Number(b.guests || 0)),
            checkedAt: feedCk ? String(b.feedCheckedAt || '') : (cke ? (cke.at || '') : ''),
            guideIndex: g2ck[b.bookingId] || 1          // which guide (1..4) checked them in
          };
        });
      const bGuests = bookings.reduce((s, b) => s + Number(b.guests || 0), 0);
      const bChildren = bookings.reduce((s, b) => s + Number(b.children || 0), 0);
      // "Full" GROUP tour: outline red + prompt a 2nd guide. Private never capped.
      // Children free up to 5, then half each; a guide's OVERLAPPING tours combine
      // toward the cap (overloadedShiftKeys_), so two concurrent tours can flag full.
      const fullCount = shift.private ? 0 : (Number(overloaded[shiftKeyFull_(shift)]) || 0);
      const full = fullCount >= PORTAL.TOUR_FULL_THRESHOLD;
      const guidesWanted = full ? guidesWantedFor_(fullCount) : 1;   // 20->2, 40->3, 60->4
      const aid = key + '|' + variantKey_(shift.sfExt, shift.private, shift.privIndex);
      return {
        id: aid,
        dateKey: shift.dateKey, dateText: shift.dateText, day: shift.day,
        time: shift.time, timeLabel: shift.timeLabel, language: shift.language,
        privIndex: shift.privIndex || 1,
        eligible: eligibleGuidesForShift_(shift, guidesByLanguage),   // cheap: just the language's guides
        guideOptions: [],                                             // dots computed ON THE PAGE (guideStatus) from availSlots/guideVacations/tours
        assigned: shift.assigned, guide: primary, coGuides: shift.assigned, status: shift.status,
        isPrivate: !!shift.private,
        sfExt: !!shift.sfExt, tourName: shift.tourName || (shift.sfExt ? 'SF' : '3h'),
        bookedGuests: bGuests,
        bookedChildren: bChildren,
        checkedGuests: bookings.reduce((s, b) => s + (b.checked ? Number(b.checkedIn || 0) : 0), 0),
        full,
        needsSecondGuide: full && shift.assigned.length < 2,
        needsMoreGuides: full && shift.assigned.length < guidesWanted,
        understaffed: full && shift.assigned.length < guidesNeededFor_(fullCount),   // red outline ONLY until enough guides for 20/guide
        guidesWanted: guidesWanted,
        secondGuide: shift.secondGuide || '',
        extraGuides: shift.extraGuides || [],
        noShow: !!shift.noShow,
        noShowGuide: shift.noShowGuide || '',
        bookings
      };
    });
    return 0;
  });

  const resp = { ok: true, guide: name, manager: isManager, tours,
           schedule: scheduleView, allTours, guidesByLanguage, guideTourTypes,
           // Inputs for the CLIENT to compute the assign-dropdown dots itself (who ticked
           // availability per date+half-day, and each guide's vacation ranges). Sent once per
           // load; the page derives the busy/overlap dots from allTours. Manager-only.
           availSlots: isManager ? (RM ? (RM.availSlots || null) : availBySlot_()) : null,
           guideVacations: isManager ? (RM ? (RM.guideVacations || {}) : (managerGuidesByLanguage_().vacations || {})) : null,
           hasMore: hasMore, windowDays: windowDays,
           timings: T,   // per-phase ms (tok/sched/book/assemble/me/backfill/closed/mine/mgrGuides/mgrTours)
           // Freshness: the server's own clock at the moment this data was built,
           // so the phone can show "Updated HH:mm:ss" truthfully (not its own clock).
           now: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm:ss') };
  // Cache the whole response so the NEXT identical poll (same guide/window, no assign or
  // check-in since) is served from CacheService with no sheet work. Invalidated by the
  // version keys in respKey, so it can never serve a stale assignment or check-in.
  toursResponseCachePut_(respKey, resp);
  return resp;
}

// action=guideopts — MANAGER ONLY. The assign dropdown's per-guide availability DOTS
// (free / overlap / busy / vacation / unavailable) for ONE shift, fetched ON DEMAND the moment
// a manager opens that card's assign dropdown — so the dots are never computed for every card
// on every poll (that was the old mgrOpts 4-6s cost). Cheap: it reuses the SAME warm 'asm:'
// schedule cache a tours poll fills, builds the busy map once, and scores just this one shift.
//   params: token, dateKey, time, language, sfExt, isPrivate, privIndex
function apiGuideOpts_(p) {
  __RRX = {};
  const name = requireToken_(p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };
  const me = findGuideByName_(name);
  if (!me || !me.manager) return { ok: false, error: 'Managers only' };
  const dateKey = String(p.dateKey || '').trim();
  const language = String(p.language || '').trim();
  const time = normTime24_(String(p.time || ''));
  const isSf = String(p.sfExt || '') === '1';
  const isPriv = !isSf && String(p.isPrivate || '') === '1';
  const privIndex = Number(p.privIndex) || 1;
  if (!dateKey || !language || !time) return { ok: false, error: 'Missing shift info' };
  const minutes = timeToMinutes_(time);

  // The assembled schedule (only for the busy-overlap check) — the SAME cache key a manager
  // tours poll fills, so this is a cache hit in the normal case; a miss cold-builds it once.
  const horizon = PORTAL.MANAGER_WINDOW_DAYS;
  const schedule = cachedRead_('asm:' + horizon, PORTAL.CACHE_TTL, function () {
    const feed = readPortalFeed_();
    if (feed) return assembleSchedule_(feed, horizon);
    const s = readSchedule_();
    appendWeeklyScheduleShifts_(s, horizon);
    applyClearedOverlay_(s); applyWeeklyDefaults_(s); applySecondGuideOverlay_(s); applyNoShowOverlay_(s); sortSchedule_(s);
    return s;
  });
  const busyMap = buildBusyMap_(schedule);
  const guidesByLanguage = managerGuidesByLanguage_().byLang;
  const shift = { dateKey: dateKey, minutes: minutes, time: time, language: language, sfExt: isSf, private: isPriv, privIndex: privIndex };
  const id = shiftKey_(dateKey, minutes, language) + '|' + variantKey_(isSf, isPriv, privIndex);
  return { ok: true, id: id, guideOptions: guideStatusesForShift_(shift, guidesByLanguage, busyMap) };
}

// action=guests (static read path, Stage 2) — fetch ONE shift's guest list on demand. The public
// feed is counts-only, so names / phones / per-guest check-in marks are fetched HERE only when a
// card is opened. Manager, or a guide assigned to the shift. Check-in state comes from the FEED
// (writeFeedCheckins_ writes it on every check-in), so it matches what the card showed before.
function apiShiftGuests_(p) {
  __RRX = {};
  const name = requireToken_(p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };
  const me = findGuideByName_(name);
  if (!me) return { ok: false, error: 'Unknown guide' };
  const dateKey = String(p.dateKey || '').trim();
  const language = String(p.language || '').trim();
  const time = normTime24_(String(p.time || ''));
  const isSf = String(p.sfExt || '') === '1';
  const isPriv = !isSf && String(p.isPrivate || '') === '1';
  const privIndex = Number(p.privIndex) || 1;
  if (!dateKey || !language || !time) return { ok: false, error: 'Missing shift info' };
  const minutes = timeToMinutes_(time);
  const key = shiftKey_(dateKey, minutes, language);
  const shift = { dateKey: dateKey, minutes: minutes, time: time, language: language, sfExt: isSf, private: isPriv, privIndex: privIndex };
  const feed = readPortalFeed_() || {};
  // Authorize a non-manager: they must be the guide assigned to this shift (feed Guide col, or
  // the assembled schedule's weekly-default / overlay assignment).
  if (!me.manager) {
    let allowed = (feed[key] || []).some(r => String(r.feedGuide || '').trim() === name);
    if (!allowed) {
      const horizon = PORTAL.MANAGER_WINDOW_DAYS;
      const sched = cachedRead_('asm:' + horizon, PORTAL.CACHE_TTL, function () { const f = readPortalFeed_(); return f ? assembleSchedule_(f, horizon) : []; });
      const sh = (sched || []).find(s => s.dateKey === dateKey && s.minutes === minutes && s.language === language && !!s.sfExt === isSf && !!s.private === isPriv && (s.privIndex || 1) === privIndex);
      allowed = !!sh && (sh.assigned || []).indexOf(name) !== -1;
    }
    if (!allowed) return { ok: false, error: 'Not your tour' };
  }
  const g2ck = checkinGuide2Set_();
  const rows = bookingsForShift_(feed, shift).filter(r => (r.rowType || 'booking') !== 'shift');
  const guests = rows.map(function (b) {
    const feedCk = (b.feedCheckedIn != null);
    return {
      bookingId: b.bookingId, name: b.name, phone: b.phone, source: b.source, guests: b.guests,
      children: Number(b.children || 0), infants: Number(b.infants || 0),
      paid: isPaidSource_(b.source), isPrivate: /privat/i.test(b.note || ''),
      note: String(b.note || ''), manualNote: String(b.manualNote || ''),
      checked: feedCk, checkedIn: feedCk ? Number(b.feedCheckedIn) : Number(b.guests || 0),
      checkedAt: feedCk ? String(b.feedCheckedAt || '') : '',
      guideIndex: g2ck[b.bookingId] || 1
    };
  });
  return { ok: true, id: key + '|' + variantKey_(isSf, isPriv, privIndex), guests: guests,
           now: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm:ss') };
}

// Active guides grouped by language (most-senior first) + each guide's tour types. Shared by
// the manager tours path (mgrGuides) and the on-demand guideopts action so the two can't drift.
// Memoised per request; reads the Guides tab once.
function managerGuidesByLanguage_() {
  if (__RRX.mgrGuides) return __RRX.mgrGuides;
  const byLang = {}, tourTypes = {}, seniorityOf = {}, vacations = {};
  const raw = readGuidesRaw_();
  const cols = guideColumns_(raw.header);
  raw.rows.forEach(function (row) {
    const g = parseGuideRow_(row, cols);
    if (!g.name || !g.active) return;
    seniorityOf[g.name] = g.seniority;
    tourTypes[g.name] = g.tourTypes;
    if (g.vacations && g.vacations.length) vacations[g.name] = g.vacations;   // for the client dot
    Object.keys(g.languages).forEach(function (l) { if (g.languages[l] === true) (byLang[l] = byLang[l] || []).push(g.name); });
  });
  // Most senior first (then alphabetical) — the assign list's top choice is usually the pick.
  Object.keys(byLang).forEach(function (l) {
    byLang[l].sort(function (a, b) { return (seniorityOf[a] - seniorityOf[b]) || a.localeCompare(b); });
  });
  return (__RRX.mgrGuides = { byLang: byLang, tourTypes: tourTypes, vacations: vacations });
}


// action=setNote — MANAGER ONLY. Save or clear the note on a single BOOKING. The note
// lives in column J of the booking's row in the BookingSheet language tab (the booking
// sync writes only A:I, so column J belongs to the portal) and rides into the ledger's
// Note column when the guest is checked in.
//   params: token, bookingId, language (optional hint), note
function apiSetNote_(p) {
  __RRX = {};

  // Managers only.
  const name = requireToken_(p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };
  const me = findGuideByName_(name);
  if (!me || !me.manager) return { ok: false, error: 'Managers only' };

  // Read and clean the inputs.
  const bookingId = String(p.bookingId || '').trim();
  if (!bookingId) return { ok: false, error: 'Missing booking id' };
  const note = String(p.note || '').trim();
  const language = String(p.language || '').trim();

  // Write under a lock, then bump the cache so the note shows on the next load.
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, error: 'Server busy, try again' };
  try {
    const out = writeBookingNote_(bookingId, language, note);
    if (out && out.ok) bumpCacheVersion_();   // the note is a cached field
    return out;
  } finally {
    lock.releaseLock();
  }
}

// Write `note` into column J of the booking's active row (its per-booking note).
function writeBookingNote_(bookingId, language, note) {
  const ss = bookingSS_();
  const idNorm = bookingId.toUpperCase().replace(/\s+/g, '');

  // Prefer the hinted language tab, then scan every active language tab (a
  // manager may have moved the guest to another language).
  const tabs = [];
  if (language) { const s = ss.getSheetByName(language + PORTAL.BOOKING_TAB_SUFFIX); if (s) tabs.push(s); }
  ss.getSheets().forEach(sh => {
    const tab = sh.getName();
    if (tab.indexOf(PORTAL.BOOKING_TAB_SUFFIX) === -1 || /^done\b/i.test(tab)) return;
    if (tabs.indexOf(sh) === -1) tabs.push(sh);
  });

  for (const sh of tabs) {
    const last = sh.getLastRow();
    if (last < 2) continue;
    const ids = sh.getRange(2, 8, last - 1, 1).getValues();   // col H = Booking ID
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || '').toUpperCase().replace(/\s+/g, '') === idNorm) {
        if (String(sh.getRange(1, 10).getValue() || '').trim() !== 'Note') {
          sh.getRange(1, 10).setValue('Note').setFontWeight('bold');   // ensure the header once
        }
        sh.getRange(i + 2, 10).setValue(note);   // col J
        return { ok: true, bookingId: bookingId, note: note };
      }
    }
  }
  return { ok: false, error: 'Booking ' + bookingId + ' not found' };
}

// The id a shift is tracked under when closed. It MUST equal the id the client card
// carries (key + '|' + variantKey_), because apiCloseShift_ stores that id verbatim
// and the filter below looks a shift up by this id — regular = key|R, private =
// key|P<index>, SF = key|SF. (Earlier this returned a BARE key for regular tours,
// which never matched the key|R the client sends, so a closed regular card always
// came back — the "deleted cards reappear" bug.)
function shiftDomId_(s) {
  const k = shiftKey_(s.dateKey, s.minutes, s.language);
  return k + '|' + variantKey_(s.sfExt, s.private, s.privIndex);
}

// Is this shift one the manager closed? Matches the current variant id, and also a
// LEGACY bare-key entry for a regular tour (rows written before the id above was
// fixed), so an older closure keeps working. SF/private never used a bare key.
function isShiftClosed_(closed, s) {
  if (closed[shiftDomId_(s)]) return true;
  if (!s.sfExt && !s.private && closed[shiftKey_(s.dateKey, s.minutes, s.language)]) return true;
  return false;
}

// The set of tour ids a manager has closed (hidden from the portal). Cached on the
// config TTL — the Closed_Shifts tab changes only on a close/reopen, which bumps the
// version, so this read is skipped on the common poll.
function readClosedShifts_() {
  return cachedReadConfig_('closed', PORTAL.CONFIG_TTL, function () {
    const set = {};
    const sh = control_().getSheetByName(PORTAL.CLOSED_TAB);
    if (!sh || sh.getLastRow() < 2) return set;
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(r => {
      const id = String(r[0] || '').trim();
      if (id) set[id] = true;
    });
    return set;
  });
}

// action=closeShift — MANAGER ONLY. Hide a shift from the portal, or reopen it. The
// suppression is durable and source-agnostic: it outlives the weekly makeSchedule and
// also stops a Weekly_Schedule offer rule from re-surfacing the shift.
//   params: token, id (the tour id), reopen ("1" to un-hide)
function apiCloseShift_(p) {
  __RRX = {};

  // Managers only; a tour id is required.
  const name = requireToken_(p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };
  const me = findGuideByName_(name);
  if (!me || !me.manager) return { ok: false, error: 'Managers only' };
  const id = String(p.id || '').trim();
  if (!id) return { ok: false, error: 'Missing tour id' };
  const reopen = String(p.reopen || '') === '1';

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, error: 'Server busy, try again' };
  try {
    // Find the Closed_Shifts tab (create it with a header the first time), then find
    // any existing row for this id.
    const ss = control_();
    let sh = ss.getSheetByName(PORTAL.CLOSED_TAB);
    if (!sh) {
      sh = ss.insertSheet(PORTAL.CLOSED_TAB);
      sh.getRange(1, 1, 1, 3).setValues([['Tour id', 'Closed by', 'Closed at']]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    const last = sh.getLastRow();
    let row = -1;
    if (last >= 2) {
      const ids = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) { if (String(ids[i][0] || '').trim() === id) { row = i + 2; break; } }
    }

    // Reopen = just delete the row (if present) and refresh caches.
    if (reopen) {
      if (row !== -1) sh.deleteRow(row);
      bumpCacheVersion_();
      bumpConfigVersion_();          // the Closed_Shifts read is config-versioned
      return { ok: true, id, closed: false };
    }

    // Close = record the id (who/when), unless it's already there.
    if (row === -1) {
      const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
      sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setValues([[id, name, stamp]]);
    }

    // Clear the guide out of the grid cell, so they're freed for another tour.
    deleteShiftFromGrid_(id);

    // Mirror onto the feed: clear this shift's Guide and drop its 0-person placeholder.
    // (writeFeedGuide_/removeFeedShiftRow_ lowercase the language, matching the id.)
    (function () {
      const p = String(id).split('|');
      const mins = Number(p[1]);
      if (p[0] && Number.isFinite(mins) && p[2]) {
        const t = Math.floor(mins / 60) + ':' + String(mins % 60).padStart(2, '0');
        const isSf = /^SF$/i.test(p[3] || '');
        const isPriv = !isSf && /^P/i.test(p[3] || '');
        writeFeedGuide_(p[0], t, p[2], isPriv, '', isSf);
        removeFeedShiftRow_(p[0], t, p[2], isPriv, isSf);
      }
    })();
    SpreadsheetApp.flush();
    bumpCacheVersion_();
    bumpFeedCacheVersion_();
    bumpConfigVersion_();            // the Closed_Shifts read (config-versioned) changed
    return { ok: true, id, closed: true };
  } finally {
    lock.releaseLock();
  }
}

// Clear a shift's cell from its Schedule_<language> grid, which FREES the guide that
// was on it. Id = "dateKey|minutes|language[|P<index>|SF]".
function deleteShiftFromGrid_(id) {
  const parts = String(id).split('|');
  const dateKey = parts[0];
  const minutes = Number(parts[1]);
  const langLower = parts[2] || '';
  const isSf = /^SF$/i.test(parts[3] || '');
  const isPriv = !isSf && /^P/i.test(parts[3] || '');
  const privIndex = isPriv ? (Number((parts[3] || '').replace(/[^0-9]/g, '')) || 1) : 1;
  if (!dateKey || !Number.isFinite(minutes) || !langLower) return false;
  const language = LANGUAGES.find(l => l.toLowerCase() === langLower) ||
                   (langLower.charAt(0).toUpperCase() + langLower.slice(1));
  const time = minutesToTime_(minutes);

  const sh = control_().getSheetByName(scheduleTabName_(language, isSf));   // SF clears from its own grid
  if (!sh || sh.getLastRow() < 3) return false;
  const anchor = gridAnchor_(String(sh.getRange(1, 1).getDisplayValue() || ''));

  const timeRow = sh.getRange(2, 1, 1, Math.max(2, sh.getLastColumn())).getDisplayValues()[0];
  let colNum = -1;
  for (let c = 1; c < timeRow.length; c++) {
    const h = parseGridTimeHeader_(timeRow[c]);
    if (!h || h.time !== time) continue;
    if (isSf) { if (h.isSf) { colNum = c + 1; break; } continue; }
    if (h.isPrivate === isPriv && (!isPriv || (h.index || 1) === privIndex)) { colNum = c + 1; break; }
  }
  const colA = sh.getRange(3, 1, sh.getLastRow() - 2, 1).getDisplayValues();
  let rowNum = -1;
  for (let i = 0; i < colA.length; i++) {
    if (gridLabelToKey_(String(colA[i][0] || '').trim(), anchor) === dateKey) { rowNum = i + 3; break; }
  }
  if (colNum > -1 && rowNum > -1) sh.getRange(rowNum, colNum).clearContent();

  // The cell clear above is the whole job: it frees the guide in the grid (the source
  // of truth for the weekly makeSchedule and the guide grid-read path). We deliberately
  // do NOT prune empty columns/rows or re-style the grid here — that is cosmetic, costs
  // 10-20s of one-at-a-time deletes + a restyle, and would run inside closeShift's lock,
  // blocking every other request. A leftover empty column is harmless (the manager view
  // reads the feed; a guide grid-read of an empty cell yields no shift), and the weekly
  // makeSchedule prunes + restyles on its next run. A manager action must stay fast.
  return true;
}

// Surface a Weekly_Schedule offer rule in the portal immediately, before the weekly
// makeSchedule materialises it into a Schedule_<Language> grid. It expands the rules
// (RULES x DATES) across the visible window into "Not assigned" shifts, skipping any
// (date, time, language) the grids or live bookings already produced. "Private" rows
// are availability windows, not offered tours, so they are not surfaced here — a
// private tour appears only once a private booking exists.
function appendWeeklyScheduleShifts_(schedule, maxDaysAhead) {
  const rules = weeklyRules_();                       // read once per load; shared with applyWeeklyDefaults_
  if (!rules || !rules.length) return;               // no Weekly_Schedule tab -> nothing to add

  // Generate empty recurring slots only as far ahead as this load actually shows
  // (the caller's window), capped at the full horizon.
  const today = todayKey_();
  const days = Math.min(PORTAL.UPCOMING_DAYS, Math.max(1, Number(maxDaysAhead) || PORTAL.UPCOMING_DAYS));
  const maxKey = addDaysKey_(today, days);
  // Dedup key includes the variant (regular vs SF) so an SF slot and a 3h slot at
  // the same date/time/language are kept as two distinct cards.
  const have = new Set(schedule.filter(s => !s.private)
    .map(s => shiftKey_(s.dateKey, s.minutes, s.language) + '|' + (s.sfExt ? 'SF' : 'R')));

  for (let dateKey = today; dateKey <= maxKey; dateKey = addDaysKey_(dateKey, 1)) {
    const day = dayNameFromKey_(dateKey);
    rules.forEach(rule => {
      if (rule.day !== day) return;
      if (rule.isPrivate) return;
      if (rule.activeFrom && dateKey < toDateKey_(rule.activeFrom)) return;
      if (rule.activeUntil && dateKey > toDateKey_(rule.activeUntil)) return;
      const time = normTime24_(rule.time);
      const minutes = timeToMinutes_(time);
      if (shiftIsOver_(dateKey, minutes)) return;
      const isSf = !!rule.sfExt;
      const k = shiftKey_(dateKey, minutes, rule.language) + '|' + (isSf ? 'SF' : 'R');
      if (have.has(k)) return;
      have.add(k);
      schedule.push({
        dateKey, dateText: prettyDate_(dateKey), day, time, timeLabel: to12h_(time),
        minutes, language: rule.language, private: false,
        sfExt: isSf, tourName: isSf ? 'SF' : '3h', assigned: [], status: 'Not assigned'
      });
    });
  }
}

// action=assign — MANAGER ONLY. Put a guide on a shift, or clear it. Writing the name
// into the Schedule_<language> grid cell makes it a management LOCK that the weekly
// makeSchedule preserves; an empty guide clears the slot back to "Not assigned".
//   params: token, dateKey, time (24h), language, isPrivate/sfExt, privIndex, guide, slot
function apiAssign_(p) {
  __RRX = {};

  // Managers only.
  const name = requireToken_(p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };
  const me = findGuideByName_(name);
  if (!me || !me.manager) return { ok: false, error: 'Managers only' };

  // Read the shift coordinates and the guide ('' = unassign; slot 2 = second guide).
  const dateKey = String(p.dateKey || '').trim();
  const language = String(p.language || '').trim();
  const time = normTime24_(String(p.time || ''));
  const isSf = String(p.sfExt || '') === '1';
  const isPriv = !isSf && String(p.isPrivate || '') === '1';
  const privIndex = Number(p.privIndex) || 1;
  const guide = String(p.guide || '').trim();   // '' -> unassign
  const slot = Number(p.slot) || 1;             // 2 = the full-tour second guide (portal overlay)
  if (!dateKey || !language || !time) return { ok: false, error: 'Missing shift info' };

  // If a guide was named, check they exist, are active, and speak the language.
  if (guide) {
    const g = findGuideByName_(guide);
    if (!g) return { ok: false, error: 'Unknown guide: ' + guide };
    if (!g.active) return { ok: false, error: guide + ' is inactive' };
    if (g.languages[language] !== true) {
      return { ok: false, error: guide + ' does not speak ' + language };
    }
    // No overlap/separation check here on purpose: a manager may deliberately put one
    // guide on two nearby tours (so they hold both parties' contacts). The batch
    // auto-scheduler still spaces guides out; this manual assign is the override.
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, error: 'Server busy, try again' };
  try {
    // Slots 2..4 = the full-tour EXTRA guides (2nd on a 20+ tour, 3rd at 40, 4th at 60).
    // Stored as a portal-only overlay (a Script Property, like a cleared slot), so they
    // never touch the grid cell, the feed Guide column, or the weekly scheduler.
    if (slot >= 2) {
      if (slot > 4) return { ok: false, error: 'A tour has at most four guides' };
      if (isPriv) return { ok: false, error: 'Private tours have a single guide' };
      const key2 = shiftKey_(dateKey, timeToMinutes_(time), language) + '|' + variantKey_(isSf, isPriv, privIndex);
      setExtraGuide_(key2, slot, guide);
      paintCoGuideCell_(language, dateKey, time, isSf);   // reflect the co-guide onto the Control-sheet grid
      SpreadsheetApp.flush();                             // so the manager's sheet shows it right away
      bumpCacheVersion_();   // the assembled schedule (assigned array) changed -> next read rebuilds
      return { ok: true, assigned: guide || '', slot: slot };
    }
    const out = writeAssignmentToGrid_(language, dateKey, time, isPriv, privIndex, guide, isSf);
    // Mirror the assignment onto the feed's Guide column so the portal can read it
    // there (the grid stays the authority; this is the denormalised copy). If the
    // shift has NO feed rows yet (a bare slot with no booking), drop a 0-person
    // placeholder so the assignment still shows in the feed-only portal. On
    // unassign of such a bare slot, remove the placeholder. Best-effort — the
    // hourly syncFeedGuides_ is the backstop.
    if (out && out.ok) {
      const g = out.assigned || guide;
      const hadRows = writeFeedGuide_(dateKey, time, language, isPriv, g, isSf);
      if (g) {
        // Assigning: if the shift has no feed rows at all, drop a placeholder so
        // the bare assignment still shows.
        if (!hadRows) ensureFeedShiftRow_(dateKey, time, language, isPriv, g, isSf);
      } else {
        // Unassigning: remove any 0-person placeholder for this shift (a bare
        // slot fully disappears). removeFeedShiftRow_ only deletes Type='shift'
        // rows, so a shift that still has REAL bookings keeps them (now guideless).
        removeFeedShiftRow_(dateKey, time, language, isPriv, isSf);
      }
      bumpFeedCacheVersion_();
    }
    // Record/clear the manager's explicit "Not assigned" so it survives the feed
    // path (the feed carries no "(cleared)" marker). Empty guide => cleared.
    if (out && out.ok) {
      setClearedSlot_(shiftKey_(dateKey, timeToMinutes_(time), language) + '|' + variantKey_(isSf, isPriv, privIndex), !guide);
    }
    // writeAssignmentToGrid_ overwrote the whole cell, so re-paint any co-guides beneath the
    // new primary (keeps them visible after a slot-1 change). Private tours never have them.
    if (out && out.ok && !isPriv) paintCoGuideCell_(language, dateKey, time, isSf);
    SpreadsheetApp.flush();   // commit before returning, so the phone's next read is guaranteed fresh
    bumpCacheVersion_();      // the schedule changed -> next read must not serve a cached grid
    return out;
  } finally {
    lock.releaseLock();
  }
}


// action=move — MANAGER ONLY. Move a booking to another language's tour (e.g. a French
// guest who agrees to join the English tour), and/or to a different time or date. The
// row physically moves between BookingSheet language tabs with a "moved from X" note so
// it's traceable; the booking system treats the tab as authoritative once a row exists,
// so incoming emails won't move it back.
function apiMoveBooking_(p) {
  __RRX = {};
  const name = requireToken_(p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };
  const me = findGuideByName_(name);
  if (!me || !me.manager) return { ok: false, error: 'Managers only' };

  const bookingId = String(p.bookingId || '').trim();
  const fromLanguage = String(p.fromLanguage || '').trim();
  // toLanguage defaults to the current language, so this one action covers a
  // language change, a time change, or BOTH at once (no intermediate tour).
  const toLanguage = String(p.toLanguage || fromLanguage).trim();
  const toTimeRaw = String(p.toTime || '').trim();
  const t24 = toTimeRaw ? normTime24_(toTimeRaw) : '';
  const toDate = String(p.toDate || '').trim();   // yyyy-MM-dd, or '' to keep the day
  if (!bookingId || !fromLanguage || !toLanguage) return { ok: false, error: 'Missing booking info' };
  if (toTimeRaw && !/^\d{1,2}:\d{2}$/.test(t24)) return { ok: false, error: 'Enter a valid time like 12:30 or 12:30 PM' };
  if (toDate && !/^\d{4}-\d{2}-\d{2}$/.test(toDate)) return { ok: false, error: 'Pick a valid date' };
  if (toDate && toDate < todayKey_()) return { ok: false, error: 'Cannot move a guest to a past date' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, error: 'Server busy, try again' };
  try {
    let langMoved = false, timeMoved = false, dateMoved = false;

    // 1. Language: move the booking's row to the target language's Tours tab.
    //    moveBookingRowBetweenTabs_ checks both tabs exist BEFORE deleting, so a
    //    bad target can't lose the row.
    if (toLanguage !== fromLanguage) {
      const lm = moveBookingRowBetweenTabs_(bookingId, fromLanguage, toLanguage);
      if (!lm.ok) return lm;
      langMoved = !!lm.moved;
      if (langMoved) writeFeedLanguage_(bookingId, toLanguage);
    }

    // 2. Time: set it in the (possibly new) target tab, where the row now lives.
    let timeErr = null;
    if (t24) {
      const tm = moveBookingTimeInTab_(bookingId, toLanguage, t24);
      if (tm.ok && tm.moved) { timeMoved = true; writeFeedTime_(bookingId, to12h_(t24)); }
      else if (!tm.ok) timeErr = tm.error;   // surface, but the language move (if any) already stands
    }

    // 3. Day: rewrite the Tour date in the same target tab. The feed regroups the
    //    booking onto the new day (booking-driven), CREATING that day's tour if none
    //    existed — exactly like a time move, just the date cell instead.
    let dateErr = null;
    if (toDate) {
      const dm = moveBookingDateInTab_(bookingId, toLanguage, toDate);
      if (dm.ok && dm.moved) { dateMoved = true; writeFeedDate_(bookingId, toDate); }
      else if (!dm.ok) dateErr = dm.error;
    }

    const anyMove = langMoved || timeMoved || dateMoved;
    // A moved booking must not carry its old tour's guide into the new slot — the
    // new tour starts unassigned (the manager decides). The target keeps its own
    // guide if its other bookings already have one.
    if (anyMove) clearFeedGuide_(bookingId);

    // Reflect whatever changed on the very next poll (feed already updated above).
    if (anyMove) { bumpFeedCacheVersion_(); bumpCacheVersion_(); }

    const err = timeErr || dateErr;
    if (err) return { ok: false, error: err, moved: anyMove, to: toLanguage };
    return { ok: true, moved: anyMove, to: toLanguage, toTime: t24 ? to12h_(t24) : '', toDate: toDate };
  } finally {
    lock.releaseLock();
  }
}

// Move a booking's row from one language's Tours tab to another's. It checks BOTH tabs
// exist before deleting, so a bad target can't lose the row; appends a "moved from X"
// note; and never duplicates if the row somehow already exists in the target.
function moveBookingRowBetweenTabs_(bookingId, fromLanguage, toLanguage) {
  if (fromLanguage === toLanguage) return { ok: true, moved: false };
  const ss = bookingSS_();
  const fromSh = ss.getSheetByName(fromLanguage + PORTAL.BOOKING_TAB_SUFFIX);
  const toSh = ss.getSheetByName(toLanguage + PORTAL.BOOKING_TAB_SUFFIX);
  if (!fromSh) return { ok: false, error: fromLanguage + ' Tours tab not found' };
  if (!toSh) return { ok: false, error: toLanguage + ' Tours tab not found' };

  const idNorm = bookingId.toUpperCase().replace(/\s+/g, '');
  let vals = null;

  const last = fromSh.getLastRow();
  if (last >= 2) {
    const rows = fromSh.getRange(2, 1, last - 1, 9).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][7] || '').toUpperCase().replace(/\s+/g, '') === idNorm) {
        vals = rows[i];
        fromSh.deleteRow(i + 2);
      }
    }
  }
  if (!vals) return { ok: false, error: bookingId + ' not found in ' + fromLanguage + ' Tours' };

  // Never duplicate if it somehow already exists in the target tab.
  const tLast = toSh.getLastRow();
  let exists = false;
  if (tLast >= 2) {
    exists = toSh.getRange(2, 8, tLast - 1, 1).getValues()
      .some(r => String(r[0] || '').toUpperCase().replace(/\s+/g, '') === idNorm);
  }
  if (!exists) {
    const note = String(vals[8] || '');
    if (!/moved from/i.test(note)) {
      vals[8] = (note ? note + ' · ' : '') + 'moved from ' + fromLanguage;
    }
    const row = toSh.getLastRow() + 1;
    toSh.getRange(row, 2, 1, 1).setNumberFormat('@');
    toSh.getRange(row, 5, 1, 1).setNumberFormat('@');
    toSh.getRange(row, 8, 1, 1).setNumberFormat('@');
    toSh.getRange(row, 1, 1, 9).setValues([vals]);
  }
  return { ok: true, moved: true, to: toLanguage };
}

// action=moveTime — MANAGER ONLY. Move a booking to a different TIME on the same day
// (same language tab). It only rewrites the booking's Time cell; the feed rebuild then
// regroups the booking under the new time, creating that tour automatically if none
// existed (the feed is booking-driven). A brand-new time shows up unassigned. Locked
// and cache-bumped, because a wrong write here would misplace a paying guest.
function apiMoveBookingTime_(p) {
  __RRX = {};
  const name = requireToken_(p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };
  const me = findGuideByName_(name);
  if (!me || !me.manager) return { ok: false, error: 'Managers only' };

  const bookingId = String(p.bookingId || '').trim();
  const language = String(p.language || '').trim();
  const toTime = String(p.toTime || '').trim();
  if (!bookingId || !language || !toTime) return { ok: false, error: 'Missing booking info' };

  const t24 = normTime24_(toTime);
  if (!/^\d{1,2}:\d{2}$/.test(t24)) return { ok: false, error: 'Enter a valid time like 12:30 or 12:30 PM' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, error: 'Server busy, try again' };
  try {
    const out = moveBookingTimeInTab_(bookingId, language, t24);
    if (out && out.ok && out.moved) {
      // Update the Portal Feed row now (col B) and bump BOTH versions: the feed
      // version (the key the poll's reservation read is cached under) and the global
      // version (the schedule/config caches). Bumping both makes the change show on
      // the next poll instead of waiting for the 5-minute feed rebuild.
      writeFeedTime_(bookingId, out.to);
      clearFeedGuide_(bookingId);   // new time = new tour, so it starts unassigned
      bumpFeedCacheVersion_();
      bumpCacheVersion_();
    }
    return out;
  } finally {
    lock.releaseLock();
  }
}

// Rewrite one booking's Time cell in its language tab to the new 24h time. Returns
// { ok, moved, to }; moved is false when the booking is already at that time.
function moveBookingTimeInTab_(bookingId, language, t24) {
  const ss = bookingSS_();
  const sh = ss.getSheetByName(language + PORTAL.BOOKING_TAB_SUFFIX);
  if (!sh) return { ok: false, error: language + ' Tours tab not found' };

  const idNorm = bookingId.toUpperCase().replace(/\s+/g, '');
  const last = sh.getLastRow();
  if (last < 2) return { ok: false, error: bookingId + ' not found in ' + language + ' Tours' };

  // Columns (ACTIVE_HEADERS): E(5)=Time, H(8)=Booking ID.
  const rows = sh.getRange(2, 1, last - 1, 9).getValues();
  let rowNum = -1, curTime = '';
  for (let i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][7] || '').toUpperCase().replace(/\s+/g, '') === idNorm) {
      rowNum = i + 2;
      curTime = normTime24_(rows[i][4]);
      break;
    }
  }
  if (rowNum === -1) return { ok: false, error: bookingId + ' not found in ' + language + ' Tours' };
  if (curTime === t24) return { ok: true, moved: false };

  // Store in 12-hour form ("12:30 PM"), matching how times already appear in the
  // Tours tabs and the availability feed. All reads go through normTime24_.
  sh.getRange(rowNum, 5).setNumberFormat('@').setValue(to12h_(t24));
  return { ok: true, moved: true, to: to12h_(t24) };
}

// Manager: move a booking to a DIFFERENT DAY (same language tab). Only the booking's Tour
// date cell is rewritten; the feed rebuild then regroups it under the new date, creating
// that day's tour if none existed (the feed is booking-driven) — the mirror of
// moveBookingTimeInTab_. Manager-only, locked + cache-bumped by apiMoveBooking_.
function moveBookingDateInTab_(bookingId, language, dateKey) {
  const ss = bookingSS_();
  const sh = ss.getSheetByName(language + PORTAL.BOOKING_TAB_SUFFIX);
  if (!sh) return { ok: false, error: language + ' Tours tab not found' };

  const idNorm = bookingId.toUpperCase().replace(/\s+/g, '');
  const last = sh.getLastRow();
  if (last < 2) return { ok: false, error: bookingId + ' not found in ' + language + ' Tours' };

  // Columns (ACTIVE_HEADERS): D(4)=Tour date, H(8)=Booking ID.
  const rows = sh.getRange(2, 1, last - 1, 9).getValues();
  let rowNum = -1, curKey = '';
  for (let i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][7] || '').toUpperCase().replace(/\s+/g, '') === idNorm) {
      rowNum = i + 2;
      curKey = toDateKey_(rows[i][3]);
      break;
    }
  }
  if (rowNum === -1) return { ok: false, error: bookingId + ' not found in ' + language + ' Tours' };
  if (curKey === dateKey) return { ok: true, moved: false };

  // The Tours tabs hold real Date values (the booking sync writes a stripped date);
  // noon avoids any UTC/local off-by-one, and every read goes through toDateKey_.
  sh.getRange(rowNum, 4).setValue(new Date(dateKey + 'T12:00:00'));
  return { ok: true, moved: true, to: dateKey };
}

// Manager REMOVES a single booking — a cancellation that never arrived as an OTA/email
// cancellation (the guest told the guide, a no-show to clear, a duplicate). Unlike a move,
// the booking is GONE:
//   1. its row is deleted from the language Tours tab (so it stops counting),
//   2. its Portal Feed row is dropped (so the portal updates on the next poll),
//   3. its source confirmation email is trashed on the BOOKING side (that project owns
//      Gmail) — otherwise the reconcile floor re-adds this still-confirmed booking.
// It is NOT logged to Done/Completed, so the cancelled guest is never counted as attended.
// Manager-only, locked, cache-bumped.
function apiRemoveBooking_(p) {
  __RRX = {};
  const name = requireToken_(p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };
  const me = findGuideByName_(name);
  if (!me || !me.manager) return { ok: false, error: 'Managers only' };

  const bookingId = String(p.bookingId || '').trim();
  const language = String(p.language || '').trim();
  if (!bookingId || !language) return { ok: false, error: 'Missing booking info' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, error: 'Server busy, try again' };
  try {
    // 1. Delete the booking's row from its language Tours tab.
    const rowGone = deleteBookingRowFromTab_(bookingId, language);
    if (!rowGone.ok) return rowGone;

    // 1b. Keep a full record of the cancellation in the ledger's Cancellations tab
    //     (the row + its confirmation email are gone, so this is the only trace).
    logCancellationToLedger_(rowGone.row, language, name);

    // 2. Drop its Portal Feed row so the removal shows on the very next poll.
    removeFeedRowById_(bookingId);

    // 3. Trash the source confirmation on the booking side (it owns Gmail), or the
    //    reconcile floor re-adds this confirmed booking. Best-effort: if the bridge
    //    is down the row is still gone, and we warn that it may reappear on sync.
    const trash = callBookingAdmin_('trashBookingConfirmation', { bookingId: bookingId });
    const durable = !!(trash && trash.ok);

    bumpFeedCacheVersion_();
    bumpCacheVersion_();

    return { ok: true, removed: true, durable: durable,
      warning: durable ? '' :
        'Removed from the list, but the source email could not be cleared automatically — it may reappear on the next booking sync. Cancel it on the platform too.' };
  } finally {
    lock.releaseLock();
  }
}

// Delete a booking's row(s) from one language Tours tab (col H = Booking ID), returning
// the deleted row's values so the caller can log the cancellation.
function deleteBookingRowFromTab_(bookingId, language) {
  const ss = bookingSS_();
  const sh = ss.getSheetByName(language + PORTAL.BOOKING_TAB_SUFFIX);
  if (!sh) return { ok: false, error: language + ' Tours tab not found' };

  const idNorm = String(bookingId).toUpperCase().replace(/\s+/g, '');
  const last = sh.getLastRow();
  let found = false, captured = null;
  if (last >= 2) {
    const rows = sh.getRange(2, 1, last - 1, 9).getValues();   // H(8) = Booking ID
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][7] || '').toUpperCase().replace(/\s+/g, '') === idNorm) {
        if (!captured) captured = rows[i].slice();   // keep the row's full data for the cancellations log
        sh.deleteRow(i + 2);
        found = true;
      }
    }
  }
  if (!found) return { ok: false, error: bookingId + ' not found in ' + language + ' Tours' };
  return { ok: true, row: captured };
}

// Record a removed booking in the ledger's "Cancellations" tab (created on first use) so a
// manual removal stays auditable — the active row and its confirmation email are both gone,
// so this is the only remaining trace. Keeps who cancelled it + when, plus the tour
// date/time/language and the guest's name, phone, guests, source, income, id and notes.
// Best-effort.
function logCancellationToLedger_(rowVals, language, byName) {
  try {
    const ss = ledgerSS_();
    const TAB = 'Cancellations';
    const HEAD = ['Cancelled at', 'Cancelled by', 'Tour date', 'Time', 'Language',
                  'Name', 'Phone', 'Guests', 'Source', 'Income', 'Booking ID', 'Notes'];
    let sh = ss.getSheetByName(TAB);
    if (!sh) {
      sh = ss.insertSheet(TAB);
      sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
      try { sh.setFrozenRows(1); } catch (e) { /* cosmetic */ }
    }
    const r = rowVals || [];   // [Name, Phone, Guests, Tour date, Time, Source, Income, Booking ID, Notes]
    const when = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const tourDate = toDateKey_(r[3]) || String(r[3] || '');
    const row = [when, String(byName || ''), tourDate, String(r[4] || ''), String(language || ''),
                 String(r[0] || ''), String(r[1] || ''), (r[2] === '' || r[2] == null ? '' : r[2]),
                 String(r[5] || ''), (r[6] === '' || r[6] == null ? '' : r[6]),
                 String(r[7] || ''), String(r[8] || '')];
    const at = sh.getLastRow() + 1;
    sh.getRange(at, 7, 1, 1).setNumberFormat('@');    // Phone as text
    sh.getRange(at, 11, 1, 1).setNumberFormat('@');   // Booking ID as text
    sh.getRange(at, 1, 1, row.length).setValues([row]);
    return true;
  } catch (e) { return false; }
}

// Delete a booking's Portal Feed row(s) by id (J = Booking ID). Best-effort. eachFeedRowById_
// scans bottom-up, so deleting rows as we go keeps the indexes valid.
function removeFeedRowById_(bookingId) {
  return eachFeedRowById_(bookingId, (sh, r) => sh.deleteRow(r));
}

// Call a whitelisted admin function in the BOOKING project's web app (the same bridge
// Mobile Controls uses: BOOKING_WEBAPP_URL + ADMIN_KEY script properties), passing extra
// query params. Returns the parsed JSON, or { ok:false } on any failure.
function callBookingAdmin_(fn, extra) {
  try {
    const props = PropertiesService.getScriptProperties();
    const url = props.getProperty('BOOKING_WEBAPP_URL');
    const key = props.getProperty('ADMIN_KEY');
    if (!url || !key) return { ok: false, error: 'bridge not configured' };
    let q = url + '?admin=1&key=' + encodeURIComponent(key) + '&fn=' + encodeURIComponent(fn);
    Object.keys(extra || {}).forEach(k => { q += '&' + encodeURIComponent(k) + '=' + encodeURIComponent(extra[k]); });
    const res = UrlFetchApp.fetch(q, { muteHttpExceptions: true, followRedirects: true });
    if (res.getResponseCode() >= 300) return { ok: false, error: 'HTTP ' + res.getResponseCode() };
    let parsed = null;
    try { parsed = JSON.parse(res.getContentText() || ''); } catch (e) { /* non-JSON */ }
    return parsed || { ok: false, error: 'bad response' };
  } catch (e) {
    return { ok: false, error: String(e && e.message ? e.message : e) };
  }
}

// Write a manager assignment into Schedule_<language>, CREATING the tab, the time column
// and/or the date row if missing — management can always assign a booked tour even when it
// was never in the pre-written offer ("people are signed up, so it must be assignable").
// A blank guide clears the cell.
function writeAssignmentToGrid_(language, dateKey, time, isPriv, privIndex, guide, isSf) {
  const ss = control_();
  const tabName = scheduleTabName_(language, isSf);   // SF -> its own Schedule_SF_<lang> grid
  let sh = ss.getSheetByName(tabName);
  const header = gridHeaderForColumn_(time, isPriv, privIndex, isSf);
  const dayLabel = Utilities.formatDate(new Date(dateKey + 'T12:00:00'), Session.getScriptTimeZone(), 'EEE MMM d');
  const newMinutes = timeToMinutes_(time);

  // Repair/create the tab if it is missing or not a real grid (e.g. the
  // "<lang>: no tours in the scheduling window" placeholder).
  let isGrid = false;
  if (sh) {
    const head = sh.getRange(2, 1).getDisplayValue();
    isGrid = String(head || '').trim().toLowerCase() === 'date';
  }
  if (!sh || !isGrid) {
    if (!sh) sh = ss.insertSheet(tabName);
    sh.clear();
    sh.getRange(1, 1).setValue(language + ' schedule (' + dateKey + ' to ' + dateKey + ')')
      .setFontWeight('bold').setBackground('#2563eb').setFontColor('#ffffff');
    sh.getRange(2, 1, 1, 2).setValues([['Date', header]])
      .setFontWeight('bold').setBackground('#bfdbfe').setHorizontalAlignment('center');
  }

  const anchor = gridAnchor_(String(sh.getRange(1, 1).getDisplayValue() || ''));

  // ---- COLUMN: find by (time, private, index); else insert IN CHRONOLOGICAL
  //      ORDER (so a new 11:00 slots between 10:00 and 17:00, never at the end). ----
  const timeRow = sh.getRange(2, 1, 1, Math.max(2, sh.getLastColumn())).getDisplayValues()[0];
  const rankOf = (sf, priv) => sf ? 2 : (priv ? 1 : 0);   // regular < private < SF within a time
  const myRank = rankOf(isSf, isPriv);
  let colNum = -1, insertColAt = -1;
  for (let c = 1; c < timeRow.length; c++) {
    const h = parseGridTimeHeader_(timeRow[c]);
    if (!h) continue;
    if (h.time === time && !!h.isSf === !!isSf && h.isPrivate === isPriv && (isSf || !isPriv || h.index === privIndex)) { colNum = c + 1; break; }
    if (insertColAt === -1) {
      const hm = timeToMinutes_(h.time);
      const after = hm > newMinutes ||
        (hm === newMinutes && rankOf(h.isSf, h.isPrivate) > myRank) ||
        (hm === newMinutes && rankOf(h.isSf, h.isPrivate) === myRank && (h.index || 1) > (privIndex || 1));
      if (after) insertColAt = c + 1;
    }
  }
  if (colNum === -1) {
    if (insertColAt === -1) {
      colNum = Math.max(2, sh.getLastColumn() + 1);
    } else {
      sh.getRange(1, 1, 1, sh.getMaxColumns()).breakApart();   // title merge would block the insert
      sh.insertColumnBefore(insertColAt);
      colNum = insertColAt;
    }
    sh.getRange(2, colNum).setValue(header)
      .setFontWeight('bold').setHorizontalAlignment('center')
      .setBackground(isPriv ? '#fde68a' : '#bfdbfe');
  }

  // ---- ROW: find by resolved date (window-aware, so it matches even a stale
  //      title); else insert IN CHRONOLOGICAL ORDER. ----
  const lastRow = sh.getLastRow();
  const colA = lastRow >= 3 ? sh.getRange(3, 1, lastRow - 2, 1).getDisplayValues() : [];
  let rowNum = -1, insertRowAt = -1;
  for (let i = 0; i < colA.length; i++) {
    const rk = gridLabelToKey_(String(colA[i][0] || '').trim(), anchor);
    if (rk === dateKey) { rowNum = i + 3; break; }
    if (insertRowAt === -1 && rk && rk > dateKey) insertRowAt = i + 3;
  }
  if (rowNum === -1) {
    if (insertRowAt === -1) {
      rowNum = Math.max(3, sh.getLastRow() + 1);
    } else {
      sh.insertRowBefore(insertRowAt);
      rowNum = insertRowAt;
    }
    sh.getRange(rowNum, 1).setValue(dayLabel).setFontWeight('bold').setBackground('#dbeafe');
  }

  const cell = sh.getRange(rowNum, colNum);
  if (!guide) {
    // MANAGER CLEAR = "Not assigned (cleared)" — a deliberate lock to NOBODY. The
    // "(cleared)" marker makes the weekly-default overlay (applyWeeklyDefaults_)
    // AND the weekly scheduler (makeSchedule) both leave this slot empty, so the
    // usual/recurring guide never re-fills a slot the manager explicitly cleared.
    // (A plain "Not assigned" — written by makeSchedule for unstaffed slots — still
    // takes the default, which is the wanted convenience.)
    cell.setValue('Not assigned (cleared)');
    cell.setFontWeight('normal').setFontStyle('italic').setFontColor('#94a3b8');
  } else {
    // Manager assignment = LOCK -> bold, so makeSchedule never moves it.
    cell.setFontStyle('normal').setFontColor('#1a2b49');
    cell.setRichTextValue(
      SpreadsheetApp.newRichTextValue().setText(guide)
        .setTextStyle(0, guide.length, SpreadsheetApp.newTextStyle().setBold(true).build())
        .build());
  }

  // Self-heal the title to the true min/max of the rows, so the anchor is always
  // accurate for the next read/write (kills the degenerate "(X to X)" title).
  refreshGridTitle_(sh, language, anchor);
  // Re-apply the scheduler's look so a portal-inserted row/column never leaves the
  // grid half-styled.
  styleScheduleGrid_(sh);
  return { ok: true, assigned: guide || '' };
}

// Give a Schedule_<language> grid the same clean look makeSchedule produces, however its
// rows/columns were added — so a row the PORTAL inserts is styled like one the weekly
// scheduler wrote. Idempotent and cheap. Only touches background/alignment/borders, never
// the guide-name font, so a bold "lock" stays bold.
function styleScheduleGrid_(sh) {
  try {
    const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return;
    // Title (row 1): re-merge across the used width and paint it.
    sh.getRange(1, 1, 1, sh.getMaxColumns()).breakApart();
    sh.getRange(1, 1, 1, lastCol).merge()
      .setFontWeight('bold').setFontSize(14).setHorizontalAlignment('center')
      .setBackground('#2563eb').setFontColor('#ffffff');
    // Header (row 2): time columns; private ones tinted amber.
    sh.getRange(2, 1, 1, lastCol).setFontWeight('bold').setHorizontalAlignment('center').setBackground('#bfdbfe');
    const times = sh.getRange(2, 1, 1, lastCol).getDisplayValues()[0];
    for (let c = 2; c <= lastCol; c++) {
      const h = parseGridTimeHeader_(times[c - 1]);
      if (h && h.isPrivate) sh.getRange(2, c).setBackground('#fde68a');
    }
    // Body (rows 3+): bordered, date column bold on light blue, cells centred.
    if (lastRow >= 3) {
      sh.getRange(3, 1, lastRow - 2, lastCol)
        .setBorder(true, true, true, true, true, true).setVerticalAlignment('middle').setWrap(true);
      sh.getRange(3, 1, lastRow - 2, 1).setFontWeight('bold').setBackground('#dbeafe');
      sh.getRange(3, 2, lastRow - 2, lastCol - 1).setHorizontalAlignment('center').setBackground('#f8fbff');
    }
    sh.setFrozenRows(2);
  } catch (e) { /* styling is cosmetic — never fail an assignment over it */ }
}

// Rewrite the grid title to span the actual first..last dated row.
function refreshGridTitle_(sh, language, anchor) {
  const last = sh.getLastRow();
  if (last < 3) return;
  const labels = sh.getRange(3, 1, last - 2, 1).getDisplayValues();
  let min = '', max = '';
  labels.forEach(r => {
    const k = gridLabelToKey_(String(r[0] || '').trim(), anchor);
    if (!k) return;
    if (!min || k < min) min = k;
    if (!max || k > max) max = k;
  });
  if (min && max) {
    sh.getRange(1, 1).setValue(language + ' schedule (' + min + ' to ' + max + ')');
  }
}


// action=save -> { ok } : record a tour's check-ins. `data` is JSON with the tour
// (dateKey/time/language) and its bookings; each booking carries checkedIn and which
// guide (guideIndex 1 or 2) checked that party in.
function apiSave_(p) {
  __RRX = {};
  const name = requireToken_(p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };

  let d;
  try { d = JSON.parse(p.data || '{}'); }
  catch (err) { return { ok: false, error: 'Bad data' }; }

  if (!d.dateKey || !d.language) return { ok: false, error: 'Missing tour info' };

  // A manager may save on another guide's behalf (writes to that guide's tab).
  const me = findGuideByName_(name);
  const isManager = !!(me && me.manager);
  const targetGuide = (isManager && d.guide) ? d.guide : name;

  const rates = readRates_();
  const day = d.day || dayNameFromKey_(d.dateKey);
  const timeLabel = d.timeLabel || d.time || '';

  // N-GUIDE SPLIT: on a full tour each guest is checked in under guide 1..4 (the 1/2/3/4
  // buttons -> b.guideIndex). Each guide is paid for the guests THEY checked in, so a
  // guest's ledger row goes to THAT guide's tab. guide 1 = the PRIMARY (d.guide); guides
  // 2..4 = d.extraGuides (each only if it's a real guide). Single-guide tours send no
  // extras and no guideIndex, so everything stays on targetGuide, exactly as before.
  // Legacy clients that still send only d.secondGuide are read as a one-item extras list.
  const rawExtras = Array.isArray(d.extraGuides) ? d.extraGuides
                  : (d.secondGuide ? [d.secondGuide] : []);
  const extraGuides = rawExtras.map(x => String(x || '').trim())
                              .map(g => (g && findGuideByName_(g)) ? g : '');   // slot kept, blanked if not a real guide
  const anyExtra = extraGuides.some(Boolean);
  const secondGuide = extraGuides[0] || '';          // back-compat alias (first extra = guide 2)
  const g2valid = !!secondGuide;                     //   "
  // On a multi-guide tour, slot 1 pays the PRIMARY guide (d.guide) — not whoever saved —
  // so a co-guide checking in a slot-1 guest still credits the right tab. On a single-
  // guide tour this is targetGuide, so behaviour is unchanged.
  const dGuide = String(d.guide || '').trim();
  const primaryGuide = (anyExtra && dGuide && findGuideByName_(dGuide)) ? dGuide : targetGuide;
  // Ordered pay tabs by guide index: [1]=primary, [2]=g2, [3]=g3, [4]=g4.
  const guideByIdx = [primaryGuide].concat(extraGuides);
  const byGuide = {};
  let savedCount = 0;
  (d.bookings || []).forEach(b => {
    if (!b.checked) return; // only checked-in reservations get a ledger row; absence = not checked in
    const checkedIn = Math.max(0, Number(b.checkedIn || 0));
    const m = computeMoney_(b.source, checkedIn, b.isPrivate, b.income, rates);
    const row = makeLedgerRow_({
      dateKey: d.dateKey, day, timeLabel, language: d.language,
      bookingName: b.name || '', phone: b.phone || '', source: b.source || '',
      guests: Number(b.guests || 0), children: Number(b.children || 0), checkedIn,
      weOwe: m.weOwe, theyOwe: m.theyOwe, rrMakes: m.rrMakes, type: m.type,
      bookingId: b.bookingId || '', note: b.manualNote || ''
    });
    const idx = Number(b.guideIndex) || 1;
    // Pay the guide at that slot; fall back to the primary if the slot has no real guide.
    const bg = (idx >= 2 && guideByIdx[idx - 1]) ? guideByIdx[idx - 1] : primaryGuide;
    (byGuide[bg] = byGuide[bg] || []).push(row);
    savedCount++;
  });

  // No walk-ins: OTA tours are prepaid, and a free-tour walk-in would only mean the
  // guide owes us commission we never generated (which no guide reports), so the
  // portal doesn't send any and we record none here.

  // A per-phase write stopwatch (lock wait / ledger / feed / flush), returned as
  // `timings` so the Portal Log shows where a save spent its milliseconds.
  const ST = {};
  const _s = (k, fn) => { const t = Date.now(); const r = fn(); ST[k] = Date.now() - t; return r; };

  // Take a lock so two guides saving at once (or a double-tap) can't interleave ledger
  // writes. writeGuideLedger_ upserts per booking id, so a repeated/stale save is a
  // clean merge — never a duplicate or a wipe.
  const lock = LockService.getScriptLock();
  const lt = Date.now();
  if (!lock.tryLock(15000)) return { ok: false, error: 'Server busy, try again in a moment' };
  ST.lock = Date.now() - lt;
  try {
    _s('ledger', function () {
      // One upsert per guide tab (guide 1 and, on a split tour, guide 2). Each tab
      // keeps only its OWN guests, so pay is exactly "who each guide checked in".
      Object.keys(byGuide).forEach(function (g) {
        writeGuideLedger_(g, d.dateKey, d.time || timeLabel, d.language, byGuide[g]);
      });
      return 0;
    });
    // Mirror the check-ins onto the Portal Feed (its M/N columns) so the portal
    // reads them from the one tab. Written together with the ledger, both under
    // this lock: if a guest shows as checked-in in EITHER, they are checked in.
    const at = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm');
    _s('feed', function () {
      // One read + one write for the whole tour's check-ins (cheaper than a feed read
      // plus two cell writes per guest on a multi-guest save).
      writeFeedCheckins_((d.bookings || [])
        .filter(b => b.checked && b.bookingId)
        .map(b => ({ bookingId: b.bookingId, checkedIn: Math.max(0, Number(b.checkedIn || 0)) })), at);
      return 0;
    });
    // Remember which guide index (2..4) each guest went to, so a reload shows the right
    // 1/2/3/4 button (display only — the per-guide ledger tab above is the pay record).
    // Only a slot backed by a real guide is stored; anything else clears to guide 1.
    (d.bookings || []).filter(b => b.checked && b.bookingId).forEach(b => {
      const idx = Number(b.guideIndex) || 1;
      const keep = (idx >= 2 && idx <= 4 && extraGuides[idx - 2]) ? idx : 1;
      setCheckinGuideIdx_(b.bookingId, d.dateKey, keep);
    });
    // (The Ledger History tab is a booking-driven roster of every tour — all booked
    // guests, unassigned tours included — so it is built by the hourly
    // syncLedgerHistory_ sweep, not here from the check-ins.)
    _s('flush', function () { SpreadsheetApp.flush(); return 0; });   // commit before returning, so a reload can't read stale
    // The GuruWalk no-show queue is NOT rebuilt here: that would read the whole ledger
    // + Completed Log and make a check-in take many seconds. It is idempotent and
    // rebuilt by the hourly updateManagementQueues trigger, so the tap returns at once
    // and the queue catches up within the hour (inside GuruWalk's 48h reporting window).
  } finally {
    lock.releaseLock();
  }
  // A check-in changed only the feed, so refresh just the feed cache: the next load
  // reads the new check-in immediately, while the schedule/guides/weekly caches stay
  // warm so the load right after a check-in isn't needlessly slow.
  bumpFeedCacheVersion_();
  return { ok: true, saved: savedCount, guide: targetGuide, timings: ST };
}


// action=health -> a quick deployment sanity check from a phone browser: is the server
// up, are Control / BookingSheet / Ledger reachable, is the timezone right, what's the
// contention level. Returns no secrets, no personal data, and no sheet contents.
// ONE-SHOT staging setup (?action=refreshstaging&confirm=REFRESH): refresh the staging COPY
// sheets to PRESENT-DAY by making fresh Drive copies of the LIVE sheets and repointing the
// staging Script Properties at them. HARD GUARD: refuses unless ENV=staging, so it can NEVER
// repoint a live/production project (ENV is unset on live). Staging only; returns id tails.
function refreshStagingToLive_(p) {
  const props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('ENV') || '') !== 'staging') return { ok: false, error: 'refused: ENV is not "staging" — refusing to repoint a non-staging project' };
  if (String((p && p.confirm) || '') !== 'REFRESH') return { ok: false, error: 'add &confirm=REFRESH to actually run' };
  const LIVE = {
    CONTROL_ID:       '1A8RrqIoWw-HpxCLDRGVJLcflja8tSGEOgaXd-2sSkLs',
    BOOKING_SHEET_ID: '1rGCfe138BeRXrcyvx6H-9y7IGg-BTCi_-N1-AEM0BCw',
    LEDGER_ID:        '1D-iDzVDv1uvLZ8AI6WT8kc22ZzSpXmgqk_kQ-u8Mf40',
    GUIDE_FILE_ID:    '1ZkF0yDVE5Q7V2XUO5051ojJdTXtsvb8FA2sh15rqf-0',
    SF_GUIDE_FILE_ID: '1XJXz3tR1aDupSbtsmWKqUd-W6Zepv-VJiAZfGw-649o'
  };
  const stamp = Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm');
  const out = { ok: true, copies: {} };
  try {
    Object.keys(LIVE).forEach(function (k) {
      const copy = DriveApp.getFileById(LIVE[k]).makeCopy('STAGING ' + k + ' ' + stamp);
      props.setProperty(k, copy.getId());
      out.copies[k] = '…' + copy.getId().slice(-6);
    });
    props.setProperty('ENV', 'staging');
    try { bumpCacheVersion_(); } catch (e) {}
    try { bumpFeedCacheVersion_(); } catch (e) {}
    __RRX = {};
  } catch (e) { out.ok = false; out.error = String(e).slice(0, 200); }
  return out;
}

function apiHealth_() {
  const out = {
    ok: true,
    time: Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm:ss'),
    tz: 'Europe/Madrid',
    deployment: 'portal-v4-planA'
  };
  try {
    const control = control_();
    out.controlOk = true;
    out.tabs = {
      guides: !!control.getSheetByName(PORTAL.GUIDES_TAB),
      scheduleGrids: control.getSheets().filter(s => s.getName().indexOf('Schedule_') === 0).length
    };
  } catch (e) { out.ok = false; out.controlOk = false; out.error = 'Control sheet unreachable'; }
  try {
    const b = bookingSS_();
    out.bookingSheetOk = true;
    out.bookingTabs = b.getSheets().filter(s =>
      s.getName().indexOf(PORTAL.BOOKING_TAB_SUFFIX) !== -1 && !/^done\b/i.test(s.getName())).length;
  } catch (e) { out.ok = false; out.bookingSheetOk = false; out.error = 'BookingSheet unreachable'; }
  try {
    out.ledgerOk = !!ledgerSS_();
  } catch (e) { out.ledgerOk = false; }
  // The EXACT spreadsheets this deployment reads/writes, resolved the same way the real
  // read/write paths do (control_/bookingSheetId_/ledgerSS_/…). This is the isolation
  // check: on STAGING every one of these must be a COPY id, never the live sheet.
  // Public endpoint: show only the LAST 6 chars of each id — enough to tell a COPY from the
  // live sheet when verifying a deployment, without publishing the full (semi-sensitive) id.
  var tail6 = function (id) { id = String(id || ''); return id.length > 6 ? '…' + id.slice(-6) : id; };
  try {
    out.sheets = {
      control: tail6(control_().getId()),
      booking: tail6(bookingSheetId_()),
      guide3h: tail6(guideFileId_()),
      guideSf: tail6(sfGuideFileId_())
    };
    try { out.sheets.ledger = tail6(ledgerSS_().getId()); } catch (e) { out.sheets.ledger = '(none)'; }
  } catch (e) { /* diagnostic only */ }
  try { out.env = PropertiesService.getScriptProperties().getProperty('ENV') || 'production'; } catch (e) {}
  try {
    const scriptTz = Session.getScriptTimeZone();
    out.timezoneOk = scriptTz === 'Europe/Madrid';
    if (!out.timezoneOk) { out.ok = false; out.error = 'Script timezone is ' + scriptTz + ', must be Europe/Madrid'; }
  } catch (e) { /* ignore */ }
  // Live contention: level + smoothed load time + the poll interval clients are
  // being told to use. 'busy'/'overloaded' means a queue is forming and the portal
  // is auto-throttling polls to drain it.
  out.contention = readContention_();
  return out;
}


/******************************************************
 * 4. CONTROL_V1 READERS  (guides, rates, schedule)
 ******************************************************/

// The Control spreadsheet. Container-bound by default: getActiveSpreadsheet() is the
// already-open Control (no round-trip), which is how live Portal A and a bound staging copy
// run. A STANDALONE copy of the portal — so info can run it in its OWN account against the
// live (or a copy) Control — instead sets the CONTROL_ID Script Property and we open that by
// id. Memoised per request so the property read happens at most once. A staging copy may not
// point CONTROL_ID at the live Control (fail-closed), and a standalone script with neither a
// CONTROL_ID nor a bound sheet refuses rather than guess.
function control_() {
  // Resolve the CONTROL_ID override once per request (cheap, memoised).
  if (__RRX.controlId === undefined) {
    var cid = null;
    try { cid = PropertiesService.getScriptProperties().getProperty('CONTROL_ID') || null; } catch (e) {}
    __RRX.controlId = cid;
  }
  if (__RRX.controlId) {
    if (__RRX.controlSS) return __RRX.controlSS;                 // memoise only the by-id open (the costly path)
    if (isCopyEnv_() && __RRX.controlId === LIVE_CONTROL_ID) {
      throw new Error('Non-production copy (ENV=staging): CONTROL_ID points at the LIVE Control — refusing.');
    }
    return (__RRX.controlSS = SpreadsheetApp.openById(__RRX.controlId));
  }
  // Container-bound default: the already-open Control, fetched fresh so it always reflects
  // the active spreadsheet (the test harness swaps it between cases).
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error('Standalone portal needs the CONTROL_ID Script Property set (no bound spreadsheet).');
}

// Read the Guides tab, once per load (the __RRX memo, since findGuideByName_ hits it
// repeatedly) and cached across loads. The tab changes rarely — only a direct sheet
// edit, which shows within CONFIG_TTL — so the cross-load cache is safe.
function readGuidesRaw_() {
  if (__RRX.guidesRaw) return __RRX.guidesRaw;
  const raw = cachedReadConfig_('guides', PORTAL.CONFIG_TTL, function () {
    const sh = control_().getSheetByName(PORTAL.GUIDES_TAB);
    if (!sh) throw new Error('Guides tab not found');
    const values = sh.getDataRange().getValues();
    if (values.length < 2) return { header: [], rows: [] };
    return { header: values[0].map(h => String(h).trim()), rows: values.slice(1) };
  });
  return (__RRX.guidesRaw = raw);
}

// Language-agnostic: language columns are those between "Seniority" and "Email".
function guideColumns_(header) {
  const idx = name => header.findIndex(h => h.toLowerCase() === name.toLowerCase());
  const seniority = idx('Seniority');
  const email = idx('Email');
  const password = idx('Password');
  const manager = idx('Manager');
  const vacation = header.findIndex(h => /vacation/i.test(h));
  // "Tour" column: which tour type(s) a guide runs — "3h", "SF", or both. It sits
  // among the language columns positionally, so it is excluded from the language
  // range exactly like the vacation column is.
  const tour = header.findIndex(h => /^tour$/i.test(h));
  const langStart = seniority + 1;
  // Languages are the columns after Seniority, up to the first of Manager/Email.
  const stops = [email, manager].filter(c => c > seniority);
  const langEnd = stops.length ? Math.min.apply(null, stops) : header.length;
  const languages = [];
  for (let c = langStart; c < langEnd; c++) {
    if (c === vacation) continue;                 // the vacation column is never a language
    if (c === tour) continue;                     // the "Tour" (type) column is never a language
    if (header[c]) languages.push({ col: c, name: header[c] });
  }
  return { nameCol: idx('Guide'), activeCol: idx('Active?'), emailCol: email, passwordCol: password,
           managerCol: idx('Manager'), seniorityCol: seniority, vacationCol: vacation,
           tourTypeCol: tour, languages };
}

// Tour type(s) a guide runs, from the Guides-tab "Tour" column:
//   "3h" -> the 3-hour tour (default); "SF" -> the Sagrada-exterior tour only;
//   "3h/SF" / "Both" / "3h, SF" -> both.
// Blank defaults to 3h (existing guides keep working with no edit — only SF guides need
// marking), and an unrecognised value also falls back to 3h so a typo never hides a guide.
function parseTourTypes_(cell) {
  const s = String(cell == null ? '' : cell).trim().toLowerCase();
  if (!s) return { threeH: true, sf: false };
  const both = s.indexOf('both') > -1 || s.indexOf('all') > -1;
  const sf = both || s.indexOf('sf') > -1 || s.indexOf('sagrada') > -1;
  const threeH = both || s.indexOf('3') > -1 || s.indexOf('three') > -1;
  if (!sf && !threeH) return { threeH: true, sf: false };   // unknown -> 3h, never hide
  return { threeH: threeH, sf: sf };
}

function parseGuideRow_(row, cols) {
  const languages = {};
  cols.languages.forEach(l => { languages[l.name] = row[l.col] === true; });
  return {
    name: String(row[cols.nameCol] || '').trim(),
    active: row[cols.activeCol] === true,
    email: String(row[cols.emailCol] || '').trim().toLowerCase(),
    password: row[cols.passwordCol],
    // Add a "Manager" column (TRUE/FALSE) in the Guides tab to grant the manager view.
    manager: cols.managerCol > -1 ? row[cols.managerCol] === true : false,
    // Seniority: lower number = more senior (1 first). Missing -> sorts last.
    seniority: (cols.seniorityCol > -1 && row[cols.seniorityCol] !== '' && !isNaN(row[cols.seniorityCol]))
      ? Number(row[cols.seniorityCol]) : 999,
    // Blocked/vacation date ranges (Guides tab "Vacation dates" column).
    vacations: parseVacationRanges_(cols.vacationCol > -1 ? row[cols.vacationCol] : ''),
    // Which tour type(s) this guide runs (Guides tab "Tour" column). Drives what
    // tours they see and which assign dropdowns they appear in.
    tourTypes: parseTourTypes_(cols.tourTypeCol > -1 ? row[cols.tourTypeCol] : ''),
    languages
  };
}

// Parse every guide row ONCE per load and memoise it, so later lookups are cheap map
// hits. findGuideByName_ is called per unassigned shift (by applyWeeklyDefaults_), so
// re-parsing on every call would be O(shifts x guideRows) of object-building on a cold
// load. Cleared with __RRX each request (see doGet).
function guidesParsed_() {
  if (__RRX.guidesParsed) return __RRX.guidesParsed;
  const { header, rows } = readGuidesRaw_();
  // FAIL-SAFE: an empty / unreadable Guides sheet (no header row) must NOT throw — a crash here
  // propagates up through enforceLanguageCapability_ / assembleSchedule_ and takes down the WHOLE
  // portal load. Degrade to an empty roster instead (NOT cached, so a later good read recovers):
  // callers then treat every guide as "unknown" and KEEP it (fail safe — never hide a real
  // assignment), rather than the portal going dark. Logged so a genuinely missing roster is seen.
  if (!Array.isArray(header) || !header.length) {
    try { Logger.log('guidesParsed_: empty/unreadable Guides header — using empty roster (fail-safe)'); } catch (e) {}
    return { list: [], byName: {}, byEmail: {} };
  }
  const cols = guideColumns_(header);
  const list = rows.map(row => parseGuideRow_(row, cols));
  const byName = {}, byEmail = {};
  list.forEach(g => {
    if (g.name) { const k = normName_(g.name); if (!(k in byName)) byName[k] = g; }
    if (g.email && !(g.email in byEmail)) byEmail[g.email] = g;
  });
  return (__RRX.guidesParsed = { list, byName, byEmail });
}

function findGuideByEmail_(email) {
  const e = String(email == null ? '' : email).trim().toLowerCase();
  return guidesParsed_().byEmail[e] || null;
}

// Vacation / blocked dates for a guide, from the Guides tab's "Vacation dates" column.
// Accepts single days AND ranges, European day/month, comma or newline separated, e.g.
// "3/9, 4/9, 3/10 - 10/10, 21/12 - 26/12 pending" — trailing words are ignored. The year is
// inferred (this year, or next year if the day/month passed more than ~40 days ago).
// Returns inclusive { from, to } yyyy-MM-dd ranges. Shared by the portal and the scheduler.
function parseVacationRanges_(cell) {
  const s = String(cell || '').trim();
  if (!s) return [];
  const out = [];
  s.split(/[,;\n]+/).forEach(function (part) {
    const toks = []; let m; const re = /(\d{1,2})\s*\/\s*(\d{1,2})/g;
    while ((m = re.exec(part)) !== null) toks.push([Number(m[1]), Number(m[2])]);
    if (!toks.length) return;
    // Anchor the WHOLE range to ONE reference year, taken off the FIRST date. Inferring each
    // endpoint's year independently was a bug: when a range straddles the ">40 days past ->
    // next year" cutoff (e.g. on 8 Dec, "19/10" is 50 days past -> next year but "29/10" is
    // exactly 40 -> this year), the two ends split into different years and the range inverted
    // into an ~11-month phantom block that wrongly withheld a guide from EVERY tour. Same year
    // for both ends fixes it; a range that genuinely wraps New Year (28/12 - 3/1) bumps the END
    // to the following year, below.
    const from = vacDateKey_(toks[0][0], toks[0][1]);
    if (!from) return;
    let to = from;
    if (toks.length > 1) {
      const baseYear = Number(from.slice(0, 4));
      to = vacDateKeyInYear_(toks[1][0], toks[1][1], baseYear);
      if (to && to < from) to = vacDateKeyInYear_(toks[1][0], toks[1][1], baseYear + 1);  // wraps New Year
    }
    if (from && to) out.push({ from: from, to: to });
  });
  return out;
}
// Pick the year for a bare day/month: this year, unless it's already well past (>40 days),
// then next year. Used for the FIRST date of a range; the other end is anchored to the SAME
// year (parseVacationRanges_) so the two can never diverge.
function vacDateKey_(day, month) {
  if (!(month >= 1 && month <= 12) || !(day >= 1 && day <= 31)) return '';
  const today = new Date(); today.setHours(12, 0, 0, 0);
  let year = today.getFullYear();
  const cand = new Date(year, month - 1, day, 12, 0, 0, 0);
  if ((today - cand) / 86400000 > 40) year += 1;          // already well past -> next year
  return vacDateKeyInYear_(day, month, year);
}
// Build a yyyy-MM-dd for an EXPLICIT year, guarding impossible dates (e.g. 31/2 -> '').
function vacDateKeyInYear_(day, month, year) {
  if (!(month >= 1 && month <= 12) || !(day >= 1 && day <= 31)) return '';
  const d = new Date(year, month - 1, day, 12, 0, 0, 0);
  if (isNaN(d) || d.getMonth() !== month - 1) return '';  // guards e.g. 31/2
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
function isGuideOnVacation_(guide, dateKey) {
  if (!guide || !dateKey || !guide.vacations || !guide.vacations.length) return false;
  for (let i = 0; i < guide.vacations.length; i++) {
    if (dateKey >= guide.vacations[i].from && dateKey <= guide.vacations[i].to) return true;
  }
  return false;
}

function findGuideByName_(guideName) {
  if (!guideName) return null;
  return guidesParsed_().byName[normName_(guideName)] || null;
}

// The assigning-grid tab name for a language + tour type. The 3-hour tour lives in
// Schedule_<Language>; the Sagrada-exterior (SF) tour has its OWN per-language grid
// Schedule_SF_<Language>, so SF assignments never mix into the 3h grid. Shared across the
// project (portal writers + batch scheduler).
function scheduleTabName_(language, isSf) {
  return (isSf ? 'Schedule_SF_' : 'Schedule_') + language;
}

// Parse a Schedule_* tab name into { language, isSf }, or null if it is not a grid tab.
// Checks the SF prefix FIRST so Schedule_SF_English reads as {English, SF}, not a phantom
// language "SF_English". Every reader that derives a language from a grid tab name uses this.
function parseScheduleTabName_(name) {
  const n = String(name || '');
  if (n.indexOf('Schedule_SF_') === 0) return { language: n.substring('Schedule_SF_'.length).trim(), isSf: true };
  if (n.indexOf('Schedule_') === 0)    return { language: n.substring('Schedule_'.length).trim(),    isSf: false };
  return null;
}

// Read the per-language grids (Schedule_English, Schedule_German, …) into upcoming shift
// objects. These grids are the SOURCE OF TRUTH: makeSchedule generates them, but a manager
// can hand-edit a cell and the portal follows.
// Grid layout (makeOneLanguageScheduleTab_):
//   row 1  merged title "<Lang> schedule (2026-07-16 to 2026-07-24)"  (carries the year)
//   row 2  ["Date", "10:00", "11:00", "17:00", …]
//   row 3+ ["Thu Jul 16", <cell>, <cell>, …]
// A cell may stack a regular block and private blocks, newline-separated:
//   "Carlos, Albert"           regular, assigned
//   "Carlos\nNot assigned"     regular, partly unassigned
//   "🔒 Bob (private)"         private group
//   "Carlos\n🔒 Bob (private)" regular + private in one cell
function readSchedule_(opts) {
  const includePast = !!(opts && opts.includePast);
  // Memoise per-run (__RRX): the hourly queue build reads the schedule grids a few
  // times (no-show, unassigned, GuruWalk), and reading every Schedule_ grid is one of
  // the slowest calls, so one read per (includePast) variant serves them all. Safe
  // because nothing writes the grids between those reads within a run.
  const memoKey = includePast ? 'schedPast' : 'sched';
  if (__RRX.qRun && __RRX[memoKey]) return __RRX[memoKey];
  const ss = control_();
  const today = todayKey_();
  const maxKey = addDaysKey_(today, PORTAL.UPCOMING_DAYS);
  const out = [];

  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    const parsed = parseScheduleTabName_(name);       // {language, isSf} for Schedule_* and Schedule_SF_*
    if (!parsed) return;                              // only the per-language grids
    const language = parsed.language;
    const tabIsSf = parsed.isSf;                      // an SF grid tab -> every column is an SF tour
    if (!language || sh.getLastRow() < 3) return;

    const vals = sh.getDataRange().getDisplayValues();
    const anchor = gridAnchor_(String((vals[0] && vals[0][0]) || ''));
    const timeRow = vals[1] || [];
    const times = [];
    for (let c = 1; c < timeRow.length; c++) {
      // New grids: "11:00" or "10:00 · Private [2]" headers. parseGridTimeHeader_
      // is shared with assignShifts.gs (same project).
      const h = parseGridTimeHeader_(timeRow[c]);
      if (h) times.push({ col: c, time: h.time, headerPrivate: h.isPrivate, headerSf: h.isSf, privIndex: h.index });
    }

    for (let r = 2; r < vals.length; r++) {
      const label = String(vals[r][0] || '').trim();
      if (!label) continue;
      const dateKey = gridLabelToKey_(label, anchor);
      if (!dateKey) continue;
      if (!includePast && (dateKey < today || dateKey > maxKey)) continue;

      times.forEach(t => {
        const raw = String(vals[r][t.col] || '').trim();
        if (!raw) return;
        const minutes = timeToMinutes_(t.time);
        // A tour disappears from the portal 2h after its start. The
        // includePast reader (used to audit tours that already ran) keeps them.
        if (!includePast && shiftIsOver_(dateKey, minutes)) return;

        const lines = raw.split('\n').map(s => s.trim()).filter(Boolean);

        const base = {
          dateKey, dateText: prettyDate_(dateKey), day: dayNameFromKey_(dateKey),
          time: t.time, timeLabel: to12h_(t.time), minutes,
          language
        };

        const namesFrom = ls => ls.filter(l => !/^\+|not assigned|need \d|lock conflict/i.test(l))   // "^\+" = a painted co-guide line, never a primary guide
          .join(',').split(',').map(s => s.trim()).filter(Boolean);

        // A manager's explicit clear (writeAssignmentToGrid_) writes
        // "Not assigned (cleared)"; carry that so the weekly default is suppressed.
        const clearedCell = /cleared/i.test(raw);

        if (tabIsSf || t.headerSf) {
          // Sagrada exterior tour — its own grid tab (Schedule_SF_<lang>), or a
          // legacy SF-marked column in a shared grid. Either way, its own card.
          out.push(Object.assign({}, base, {
            sfExt: true, private: false, privIndex: 1, tourName: 'SF',
            assigned: namesFrom(lines),
            status: /not assigned/i.test(raw) ? 'Not assigned' : 'OK',
            cleared: clearedCell
          }));
          return;
        }

        if (t.headerPrivate) {
          // Whole column is one private group.
          out.push(Object.assign({}, base, {
            private: true, privIndex: t.privIndex,
            assigned: namesFrom(lines.map(l => l.replace(/🔒/g, '').replace(/\(private\)/ig, ''))),
            status: /not assigned/i.test(raw) ? 'Not assigned' : 'OK',
            cleared: clearedCell
          }));
          return;
        }

        // Legacy grids could stack 🔒 private lines inside a regular cell.
        const privLines = lines.filter(l => /🔒|\(private\)/i.test(l));
        const regLines = lines.filter(l => !/🔒|\(private\)/i.test(l));

        if (regLines.length) {
          const names = namesFrom(regLines);
          out.push(Object.assign({}, base, {
            private: false, assigned: names,
            status: names.length ? 'OK' : 'Not assigned',
            cleared: clearedCell && !names.length
          }));
        }

        if (privLines.length) {
          const names = namesFrom(privLines.map(l =>
            l.replace(/🔒/g, '').replace(/\(private\)/ig, '')));
          out.push(Object.assign({}, base, {
            private: true, privIndex: 1, assigned: names,
            status: names.length ? 'OK' : 'Not assigned'
          }));
        }
      });
    }
  });

  // Dedupe: one shift per (date, time, language, private-flag). Merges
  // accidental duplicates so the portal never shows the same card twice.
  const seen = {};
  const deduped = [];
  out.forEach(s => {
    const k = shiftKey_(s.dateKey, s.minutes, s.language) + '|' + variantKey_(s.sfExt, s.private, s.privIndex);
    if (seen[k]) {
      s.assigned.forEach(n => { if (seen[k].assigned.indexOf(n) === -1) seen[k].assigned.push(n); });
      if (seen[k].status !== 'OK' && s.status === 'OK') seen[k].status = 'OK';
      return;
    }
    seen[k] = s;
    deduped.push(s);
  });

  deduped.sort((a, b) => (a.dateKey + a.time).localeCompare(b.dateKey + b.time));
  if (__RRX.qRun) __RRX[memoKey] = deduped;
  return deduped;
}

// Read the grid window { startKey, endKey } from a title's yyyy-MM-dd dates, plus the
// { year, month } of the first one. gridLabelToKey_ uses this window to pick the right
// YEAR for a year-less row label like "Jul 31": without it, a "Jul 31" row in an
// August-spanning grid could resolve to the wrong year, and a portal assignment would
// then never match its own shift.
function gridAnchor_(title) {
  const all = String(title).match(/20\d{2}-\d{2}-\d{2}/g) || [];
  if (all.length) {
    const start = all[0], end = all[all.length - 1];
    const m = start.match(/(20\d{2})-(\d{2})-(\d{2})/);
    return { year: Number(m[1]), month: Number(m[2]) - 1, startKey: start, endKey: end };
  }
  const now = new Date();
  const todayK = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return { year: now.getFullYear(), month: now.getMonth(), startKey: todayK, endKey: todayK };
}

// Turn a grid row label like "Thu Jul 16" into "2026-07-16", year-boundary safe. Of the
// candidate years around the anchor, pick the one whose date falls INSIDE the grid
// window (else the closest), so "Jul 31" resolves to the same date the portal shift
// uses, no matter what month the title happens to name.
function gridLabelToKey_(label, anchor) {
  const m = String(label).match(/([A-Za-z]{3,})\s+(\d{1,2})\s*$/);
  if (!m) return '';
  const months = { jan:0,feb:1,mar:2,apr:3,may:4,jun:5,jul:6,aug:7,sep:8,oct:9,nov:10,dec:11 };
  const mon = months[m[1].slice(0, 3).toLowerCase()];
  if (mon == null) return '';
  const day = Number(m[2]);
  const baseYear = (anchor && anchor.year) || new Date().getFullYear();
  const tz = Session.getScriptTimeZone();
  const startT = (anchor && anchor.startKey) ? new Date(anchor.startKey + 'T12:00:00').getTime() : null;
  const endT   = (anchor && anchor.endKey)   ? new Date(anchor.endKey   + 'T12:00:00').getTime() : null;

  let best = '', bestScore = Infinity;
  for (let dy = -1; dy <= 1; dy++) {
    const d = new Date(baseYear + dy, mon, day, 12, 0, 0);
    if (isNaN(d.getTime())) continue;
    const t = d.getTime();
    let score;
    if (startT != null && endT != null && t >= startT && t <= endT) score = 0;         // inside the window
    else if (startT != null && endT != null) score = Math.min(Math.abs(t - startT), Math.abs(t - endT));
    else score = Math.abs(t - Date.now());
    if (score < bestScore) { bestScore = score; best = Utilities.formatDate(d, tz, 'yyyy-MM-dd'); }
  }
  return best;
}


/******************************************************
 * 5. BOOKINGSHEET READER  (guests + contacts per shift)
 ******************************************************/

function bookingSS_() { return __RRX.bookingSS || (__RRX.bookingSS = SpreadsheetApp.openById(bookingSheetId_())); }

// Read the BookingSheet "Portal Feed" tab in ONE read, into the same
// "dateKey|minutes|Language" -> [bookings] index that readBookingsIndex_ builds by
// scanning six language tabs. The booking script rebuilds this feed every run. Returns
// null when the feed is missing/empty, so apiTours_ falls back to the per-tab read
// while it is still warming up.
function readPortalFeed_() {
  let sh;
  try { sh = bookingSS_().getSheetByName('Portal Feed'); } catch (e) { return null; }
  return parseFeedSheet_(sh);
}

// PLAN A Stage 2 — pre-warm the feed cache right after a feed-writing mutation. A check-in /
// move / note bumps feedCacheVersion_, so the NEXT load would otherwise re-read the whole
// Portal Feed cold (~1-3s, the `book` phase). Here we store a FRESH read under the new key,
// so that first load hits a warm feed instead. It is a fresh read (NOT a structural patch),
// so it can never serve wrong data; best-effort and size-guarded — if it can't cache, the
// next load simply re-reads as before. Runs OUTSIDE the write lock, so it never lengthens
// the lock hold (which would worsen "Server busy").
function prewarmFeedCache_() {
  try {
    const f = readPortalFeed_();
    if (!f) return;
    const s = JSON.stringify({ byKey: f, hasFeed: true });
    if (s.length < 95000) CacheService.getScriptCache().put('bk:' + feedCacheVersion_(), s, PORTAL.CACHE_TTL);
  } catch (e) { /* best-effort; the next load just re-reads the feed */ }
}

// Read the Past2Days snapshot (BookingSheet 'Past2Days' tab): the Portal Feed rows for
// tours that already ran, kept 2 days WITH their check-in (M/N) and guide (O). Same row
// shape as the live feed, so it parses identically; this powers the manager History
// view. Null if the tab is absent/empty.
function readPast2DaysFeed_() {
  let sh;
  try { sh = bookingSS_().getSheetByName('Past2Days'); } catch (e) { return null; }
  return parseFeedSheet_(sh);
}

// Parse a feed-shaped sheet (Portal Feed or Past2Days) into { shiftKey -> rows[] }.
function parseFeedSheet_(sh) {
  if (!sh || sh.getLastRow() < 2) return null;
  // Read up to 16 cols (adds O=Guide, P=Type). Older 14-col rows read short and
  // resolve those two to '' — safe during the schema transition.
  const width = Math.min(Math.max(sh.getLastColumn(), 14), 16);
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
  const index = {};
  v.forEach(row => {
    const dateKey = toDateKey_(row[0]);
    const minutes = timeToMinutes_(normTime24_(row[1]));
    const language = String(row[2] || '').trim();
    if (!dateKey || !language) return;
    const note = String(row[10] || '').trim();
    const key = shiftKey_(dateKey, minutes, language);
    (index[key] = index[key] || []).push({
      name: String(row[3] || '').trim(),
      phone: String(row[4] || '').trim(),
      guests: Number(row[5] || 0),
      children: Number(row[6] || 0),
      infants: infantCountFromNote_(note),
      source: String(row[7] || '').trim(),
      income: Number(row[8] || 0),
      bookingId: String(row[9] || '').trim(),
      manualNote: String(row[11] || '').trim(),         // col L = Manager note
      note: note,
      feedCheckedIn: (row[12] === '' || row[12] == null) ? null : Number(row[12]),
      feedCheckedAt: String(row[13] || ''),
      feedGuide: String(row[14] || '').trim(),          // O = Guide (assignment, denormalised)
      rowType: (String(row[15] || '').trim().toLowerCase() || 'booking')   // P = Type: 'booking' | 'shift'
    });
  });
  return index;
}

// Write a check-in onto the Portal Feed row for a booking — columns M (Checked-in) and
// N (Check-in time), which belong to the portal alone. The 5-minute rebuild writes only
// the reservation columns (A-L) and preserves M/N by Booking ID, so the two writers
// touch DISJOINT columns and can't clobber each other. Updates an existing row only; a
// booking not yet in the feed is covered by the ledger + union read until the next
// rebuild gives it a row. Best-effort.
// NOTE: the LIVE check-in path uses the batched, AUTHORITATIVE writeFeedCheckins_ below
// (counts can be corrected DOWN). This singular keeps the distinct NEVER-DOWNGRADE
// semantics (count only ever rises, first time kept) and is exercised by the feed-check-in
// tests — keep it; it is not dead code.
function writeFeedCheckin_(bookingId, checkedIn, checkedAt) {
  try {
    const id = String(bookingId || '').trim();
    if (!id) return false;
    const sh = bookingSS_().getSheetByName('Portal Feed');
    if (!sh || sh.getLastRow() < 2) return false;
    const rng = sh.getRange(2, 10, sh.getLastRow() - 1, 5).getValues();   // cols J..N
    for (let i = 0; i < rng.length; i++) {
      if (String(rng[i][0] || '').trim() === id) {
        const curCount = Number(rng[i][3] || 0);           // M (col 13)
        const curTime  = String(rng[i][4] || '').trim();   // N (col 14)
        // Never downgrade a check-in, and keep the FIRST time it was recorded —
        // so a later save (another guest, a reload, the manager on another
        // device) can't reset an earlier check-in's count or time. Mirrors the
        // ledger merge so the two stores agree.
        const finalCount = Math.max(curCount, Number(checkedIn || 0));
        const finalTime  = curTime || String(checkedAt || '');
        sh.getRange(i + 2, 14, 1, 1).setNumberFormat('@');                 // time as text
        sh.getRange(i + 2, 13, 1, 2).setValues([[finalCount, finalTime]]); // M=count, N=time
        return true;
      }
    }
    return false;
  } catch (e) { return false; }
}

// Mirror MANY check-ins onto the Portal Feed in ONE read + ONE write: one read of J..N
// and one write of M:N for the whole tour. The count is AUTHORITATIVE — it matches the
// save exactly (the ledger upsert already does), so a manager or guide can CORRECT how
// many actually came, down as well as up (a group that wasn't full). Only bookings this
// save lists are touched; the first recorded check-in TIME is kept. `updates` =
// [{ bookingId, checkedIn }]; `at` = HH:mm for a first check-in.
function writeFeedCheckins_(updates, at) {
  const want = {};
  (updates || []).forEach(u => { if (u && u.bookingId) want[String(u.bookingId).trim()] = Math.max(0, Number(u.checkedIn || 0)); });
  const wantIds = Object.keys(want);
  if (!wantIds.length) return false;
  // The feed is authoritative on read (the manager poll no longer unions the live ledger),
  // so a dropped feed write would hide a check-in until the hourly reconcile. Write with ONE
  // retry, and if it still fails, LOG it — a logged failure makes a would-be-silent gap
  // visible; the hourly reconcilePortalFeed_ (ledger -> feed) remains the net.
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const sh = bookingSS_().getSheetByName('Portal Feed');
      if (!sh || sh.getLastRow() < 2) return false;
      const n = sh.getLastRow() - 1;
      const rng = sh.getRange(2, 10, n, 5).getValues();   // J..N (0=id … 3=M count, 4=N time)
      let changed = false;
      const seen = {};
      for (let i = 0; i < n; i++) {
        const id = String(rng[i][0] || '').trim();
        if (!(id in want)) continue;
        seen[id] = true;
        const finalCount = want[id];                       // exact: the save is the source of truth (lets a count be corrected down)
        const finalTime = String(rng[i][4] || '').trim() || String(at || '');
        if (finalCount !== Number(rng[i][3] || 0) || finalTime !== String(rng[i][4] || '').trim()) {
          rng[i][3] = finalCount; rng[i][4] = finalTime; changed = true;
        }
      }
      if (changed) {
        sh.getRange(2, 14, n, 1).setNumberFormat('@');                 // N (time) as text
        sh.getRange(2, 13, n, 2).setValues(rng.map(r => [r[3], r[4]])); // M:N in one write
      }
      // A check-in whose booking has NO feed row lives only in the ledger until the next
      // reconcile. With a feed-sourced guest list (apiShiftGuests_) this should never happen;
      // if it ever does, log it so the gap is visible instead of silent.
      const missing = wantIds.filter(id => !seen[id]);
      if (missing.length) {
        try { portalLog_('writeFeedCheckins_', 0, false, 'no feed row for ' + missing.slice(0, 12).join(',')); } catch (e) {}
      }
      return true;
    } catch (e) {
      if (attempt === 1) {
        try { portalLog_('writeFeedCheckins_', 0, false, 'write failed: ' + String(e).slice(0, 160)); } catch (e2) {}
        return false;
      }
      Utilities.sleep(150);   // brief backoff, then one retry
    }
  }
  return false;
}

// Clear a booking's check-in (M/N -> blank) on the live Portal Feed AND the Past2Days
// snapshot. Used by undo — clearing BOTH is what makes a manager's undo of a PAST tour's
// check-in show as un-checked in the History view right away (the snapshot is that view's
// source), not just on the live feed. Best-effort each.
function writeFeedUncheckin_(bookingId) {
  const id = String(bookingId || '').trim();
  if (!id) return false;
  let done = false;
  ['Portal Feed', 'Past2Days'].forEach(tab => {
    try {
      const sh = bookingSS_().getSheetByName(tab);
      if (!sh || sh.getLastRow() < 2) return;
      const ids = sh.getRange(2, 10, sh.getLastRow() - 1, 1).getValues();   // J = Booking ID
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0] || '').trim() === id) { sh.getRange(i + 2, 13, 1, 2).setValues([['', '']]); done = true; }
      }
    } catch (e) { /* best-effort per tab */ }
  });
  return done;
}

// The ONE place that finds a booking's Portal Feed row(s) by id. Runs cb(sh, rowNum) for
// every live feed row whose Booking ID (col J) matches, scanning bottom-up so a callback
// that deletes rows keeps valid indices. Returns whether any row matched. Best-effort —
// never throws. The per-column writers below are thin wrappers over this.
function eachFeedRowById_(bookingId, cb) {
  try {
    const id = String(bookingId || '').trim();
    if (!id) return false;
    const sh = bookingSS_().getSheetByName('Portal Feed');
    if (!sh || sh.getLastRow() < 2) return false;
    const ids = sh.getRange(2, 10, sh.getLastRow() - 1, 1).getValues();   // J = Booking ID
    let done = false;
    for (let i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0] || '').trim() === id) { cb(sh, i + 2); done = true; }
    }
    return done;
  } catch (e) { return false; }
}

// Reflect a booking's NEW TIME on its Portal Feed row (col B) right away, so a manager's
// move shows on the next poll instead of waiting for the 5-minute feed rebuild. The rebuild
// rewrites A-L from the Tours tab — which the move also updated — so it re-lands on the same
// value; no drift. Best-effort, every feed row with this id.
function writeFeedTime_(bookingId, time12h) {
  return eachFeedRowById_(bookingId, (sh, r) => sh.getRange(r, 2, 1, 1).setNumberFormat('@').setValue(String(time12h || '')));   // B = Time
}

// Reflect a booking's NEW DAY on its Portal Feed row (col A) right away — same reasoning as
// writeFeedTime_. The feed's Date column is the ISO dateKey, stored as text. Best-effort.
function writeFeedDate_(bookingId, dateKey) {
  return eachFeedRowById_(bookingId, (sh, r) => sh.getRange(r, 1, 1, 1).setNumberFormat('@').setValue(String(dateKey || '')));   // A = Date
}

// Reflect a booking's NEW LANGUAGE on its Portal Feed row (col C) right away — same
// reasoning as writeFeedTime_. Best-effort.
function writeFeedLanguage_(bookingId, language) {
  return eachFeedRowById_(bookingId, (sh, r) => sh.getRange(r, 3, 1, 1).setNumberFormat('@').setValue(String(language || '')));   // C = Language
}

// Clear the Guide (col O) on a booking's Portal Feed row(s). Called on a MOVE so the booking
// doesn't drag its old tour's guide into the new slot: a tour's guide is read from its
// bookings' Guide column (buildScheduleFromFeed_), so a moved booking that kept its old guide
// would wrongly show that guide on the new tour. Cleared, the moved booking lands in an
// UNASSIGNED tour unless the target tour already has a guide from its other bookings.
function clearFeedGuide_(bookingId) {
  return eachFeedRowById_(bookingId, (sh, r) => sh.getRange(r, 15, 1, 1).setValue(''));   // O = Guide
}

// Delete a booking's check-in row(s) from EVERY guide ledger tab (so the money record
// for that check-in is gone). Returns how many rows were removed.
function removeLedgerCheckin_(bookingId) {
  const id = String(bookingId || '').trim();
  if (!id) return 0;
  const ss = ledgerSS_();
  let removed = 0;
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (name === 'Rates' || name === 'Unassigned') return;
    if (Object.values(QUEUE_TABS).indexOf(name) !== -1) return;
    if (sh.getLastRow() < 2) return;
    const header = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    if (header[7] !== 'Guests') return;                       // not a guide ledger tab
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, LEDGER_HEADERS.length).getValues();
    for (let i = v.length - 1; i >= 0; i--) {
      if (String(v[i][LEDGER_BOOKINGID_COL] || '').trim() === id) { sh.deleteRow(i + 2); removed++; }
    }
  });
  return removed;
}

// action=uncheckin — MANAGER ONLY. Undo a check-in cleanly: remove its ledger row(s)
// (the money record) AND clear the feed's M/N, under one lock, then bump the feed cache
// so the portal reflects it on the next load. This is the reliable way to delete a
// check-in — a by-hand clear would be re-added by the hourly ledger->feed reconciler.
//   params: token, bookingId
function apiUncheckin_(p) {
  __RRX = {};
  const name = requireToken_(p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };
  const me = findGuideByName_(name);
  if (!me || !me.manager) return { ok: false, error: 'Managers only' };
  const bookingId = String(p.bookingId || '').trim();
  if (!bookingId) return { ok: false, error: 'Missing booking id' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: 'Server busy, try again in a moment' };
  let removed = 0;
  try {
    removed = removeLedgerCheckin_(bookingId);   // money record gone (all guide tabs)
    writeFeedUncheckin_(bookingId);              // feed M/N cleared
    setCheckinGuide2_(bookingId, '', false);     // drop the guide-2 display marker
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  bumpFeedCacheVersion_();                        // next load reads the cleared feed
  return { ok: true, bookingId: bookingId, removed: removed };
}

// action=noshow — mark (or clear) a FULL NO-SHOW: nobody in the group turned up, so the
// guide who ran it is owed a flat sum (PORTAL.NO_SHOW_PAY). A manager, or the guide the
// tour is assigned to, can flag it. It writes a 'No-show' ledger line (the pay record,
// idempotent by a synthetic booking id) and records it in the PORTAL_NOSHOW overlay so
// the card shows the state. clear=1 removes both.
//   params: token, dateKey, time, language, isPrivate, privIndex, sfExt, guide, clear
function apiNoShow_(p) {
  __RRX = {};
  const name = requireToken_(p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };
  const me = findGuideByName_(name);
  const isManager = !!(me && me.manager);

  const dateKey = String(p.dateKey || '').trim();
  const language = String(p.language || '').trim();
  const time = normTime24_(String(p.time || ''));
  const isSf = String(p.sfExt || '') === '1';
  const isPriv = !isSf && String(p.isPrivate || '') === '1';
  const privIndex = Number(p.privIndex) || 1;
  const clear = String(p.clear || '') === '1';
  const guide = String(p.guide || '').trim() || name;   // the guide who ran it (gets the €10)
  if (!dateKey || !language || !time) return { ok: false, error: 'Missing tour info' };
  // A manager, or the guide the tour pays (their own card), may flag it.
  if (!isManager && !sameName_(guide, name)) return { ok: false, error: 'Only the tour guide or a manager' };

  const key = shiftKey_(dateKey, timeToMinutes_(time), language) + '|' + variantKey_(isSf, isPriv, privIndex);
  const synthId = 'NOSHOW|' + key;   // one no-show line per tour (upsert dedupes)

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: 'Server busy, try again in a moment' };
  try {
    if (clear) {
      removeLedgerCheckin_(synthId);      // remove the €10 line from whichever tab holds it
      setNoShow_(key, '');
    } else {
      if (!findGuideByName_(guide)) return { ok: false, error: 'Assign a guide first' };
      const timeLabel = to12h_(time);
      const day = dayNameFromKey_(dateKey);
      const row = makeLedgerRow_({
        dateKey: dateKey, day: day, timeLabel: timeLabel, language: language,
        bookingName: '(no-one showed)', phone: '', source: 'No-show',
        guests: 0, children: 0, checkedIn: 0,
        weOwe: PORTAL.NO_SHOW_PAY, theyOwe: 0, rrMakes: -PORTAL.NO_SHOW_PAY, type: 'No-show',
        bookingId: synthId, note: 'Nobody in the group showed up'
      });
      removeLedgerCheckin_(synthId);      // drop any stale copy (e.g. a different guide earlier) first
      writeGuideLedger_(guide, dateKey, time, language, [row]);
      setNoShow_(key, guide);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  bumpCacheVersion_();   // the schedule overlay (card.noShow) changed -> next read rebuilds
  return { ok: true, cleared: clear, guide: guide };
}

// action=history -> every tour of a chosen MONTH, so a manager can review any month
// (and mark Guruwalk/Freetour no-shows + undo a check-in for the current month, after a
// tour ran). A guide sees only their own past tours. The roster comes from the ledger:
// the LIVE ledger for the current month, the ARCHIVED monthly copy for a past month
// (the archive clears the live ledger each month). For the current month the Past2Days
// snapshot + Completed Log are unioned in so a just-finished, not-yet-checked-in tour
// still shows. Cards are the SAME shape as the live tours. `p.month` = "yyyy-MM"
// (default: the current month). Returns `month`, `editable` (only the current month can
// be mutated) and `months` (the list for the picker).
function apiHistory_(p) {
  __RRX = {};
  const name = requireToken_(p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };
  const me = findGuideByName_(name);
  if (!me) return { ok: false, error: 'Session expired, please log in again' };
  // A MANAGER sees every past tour; a GUIDE sees only their OWN (so they can follow
  // up with their guests for reviews the next day). Both are read-only except the
  // manager's no-show / undo controls on the CURRENT month (apiNoShow_/apiUncheckin_
  // enforce that too), since those mutate the live ledger.
  const isManager = !!me.manager;

  // Which month to show. Default = the current month; a past month reads its archive.
  const today = todayKey_();
  const curYm = today.slice(0, 7);                            // "yyyy-MM" of today (Madrid)
  let ym = String(p.month || '').trim();
  if (!/^\d{4}-\d{2}$/.test(ym)) ym = curYm;
  const bounds = monthBoundsKeys_(ym) || monthBoundsKeys_(curYm);
  const isCurrent = (ym === curYm);
  const loKey = bounds.lo;
  // The current month stops at today (today's tours are still live, not history); a
  // past month shows the whole month.
  const hiKey = isCurrent ? today : bounds.hi;

  // Month roster from the ledger (who ran each tour + who checked in). Live ledger for
  // the current month, the archived copy for a past one.
  const resolved = ledgerFileForMonth_(ym, curYm);
  const m = readLedgerMonthFeed_(resolved.ss, loKey, hiKey, isManager ? null : name);
  const feed = m.feed || {};
  const priorCheckins = m.checkins || {};
  const guidesByShift = m.guidesByShift || {};   // shift key -> SET of every guide who ran a slice of it

  // CURRENT month only: union the live recent sources so a just-finished tour that
  // nobody checked in yet still appears (the manager needs it to mark a no-show).
  // Dedupe by booking id per shift; a checked-in copy wins. Past months rely on the
  // archive alone (Past2Days / Completed Log only cover the last few days).
  if (isCurrent) {
    const snap = readPast2DaysFeed_() || {};
    Object.keys(snap).forEach(k => {
      const dk = k.split('|')[0];
      if (!dk || dk < loKey || dk >= hiKey) return;
      const arr = feed[k] = feed[k] || [];
      (snap[k] || []).forEach(b => {
        if ((b.rowType || 'booking') === 'shift') { arr.push(b); return; }
        const idx = arr.findIndex(x => x.bookingId === b.bookingId);
        if (idx === -1) arr.push(b);
        else if (b.feedCheckedIn != null && arr[idx].feedCheckedIn == null) arr[idx] = b;
      });
    });
    const done = readCompletedLogReservations_() || {};
    Object.keys(done).forEach(k => {
      const dk = k.split('|')[0];
      if (!dk || dk < loKey || dk >= hiKey) return;
      const arr = feed[k] = feed[k] || [];
      (done[k] || []).forEach(b => {
        if (arr.some(x => x.bookingId === b.bookingId)) return;
        arr.push({
          name: b.name, phone: b.phone, guests: Number(b.guests || 0),
          children: Number(b.children || 0), infants: 0, source: b.source,
          income: Number(b.income || 0), bookingId: b.bookingId,
          manualNote: '', note: b.note || '',
          feedCheckedIn: null, feedCheckedAt: '', feedGuide: '', rowType: 'booking'
        });
      });
    });
  }

  let schedule = buildHistoryFromFeed_(feed, loKey, hiKey);

  // Who ran each past tour. The LEDGER is authoritative (a guest sits in the tab of the guide
  // who checked them in), so when it has rows for a shift we take its FULL guide set — this is
  // what makes a split tour show BOTH (all) guides instead of just one. Only when the ledger
  // has nothing (bookings but no check-ins / no-show rows) do we keep the guide(s) the snapshot
  // feed carried.
  schedule.forEach(s => {
    const set = guidesByShift[shiftKey_(s.dateKey, s.minutes, s.language)];
    if (set && set.length) { s.assigned = set.slice(); s.status = 'OK'; }
  });
  if (isCurrent) applyNoShowOverlay_(schedule);                  // a no-show flagged this month shows
  sortSchedule_(schedule);
  // GUIDES: keep only their own tours — filtering BEFORE the card build means another
  // guide's guests are never assembled into or returned in the response (privacy).
  if (!isManager) schedule = schedule.filter(s => (s.assigned || []).some(a => sameName_(a, name)));
  const g2ck = checkinGuide2Set_();

  const tours = schedule.map(shift => {
    const key = shiftKey_(shift.dateKey, shift.minutes, shift.language);
    const bookings = bookingsForShift_(feed, shift).map(b => {
      const kk = key + '|' + b.bookingId;
      const ck = priorCheckins[kk];
      const feedCk = (b.feedCheckedIn != null);
      const isCk = feedCk || !!ck;
      return {
        bookingId: b.bookingId, name: b.name, phone: b.phone, source: b.source,
        guests: b.guests, children: Number(b.children || 0), infants: Number(b.infants || 0),
        paid: isPaidSource_(b.source), income: Number(b.income || 0),
        isPrivate: /privat/i.test(b.note || ''), note: String(b.note || ''),
        manualNote: String(b.manualNote || ''),
        checked: isCk,
        checkedIn: feedCk ? Number(b.feedCheckedIn) : (ck ? Number(ck.n) : Number(b.guests || 0)),
        checkedAt: feedCk ? String(b.feedCheckedAt || '') : (ck ? (ck.at || '') : ''),
        guideIndex: g2ck[b.bookingId] || 1
      };
    });
    const bGuests = bookings.reduce((s, b) => s + Number(b.guests || 0), 0);
    const bChildren = bookings.reduce((s, b) => s + Number(b.children || 0), 0);
    const fullCount = shift.private ? 0 : fullTourCount_(bGuests, bChildren);   // children free up to 5, then half each
    const full = fullCount >= PORTAL.TOUR_FULL_THRESHOLD;
    const guidesWanted = full ? guidesWantedFor_(fullCount) : 1;   // 20->2, 40->3, 60->4
    const id = key + '|' + variantKey_(shift.sfExt, shift.private, shift.privIndex);
    return {
      id, dateKey: shift.dateKey, dateText: shift.dateText, day: shift.day,
      time: shift.time, timeLabel: shift.timeLabel, language: shift.language,
      privIndex: shift.privIndex || 1,
      assigned: shift.assigned, guide: shift.assigned[0] || '', coGuides: shift.assigned,
      status: shift.status, isPrivate: !!shift.private,
      sfExt: !!shift.sfExt, tourName: shift.tourName || (shift.sfExt ? 'SF' : '3h'),
      bookedGuests: bGuests, bookedChildren: bChildren,
      checkedGuests: bookings.reduce((s, b) => s + (b.checked ? Number(b.checkedIn || 0) : 0), 0),
      full, needsSecondGuide: false,          // History is retrospective — no "assign a guide" prompt
      needsMoreGuides: false,
      understaffed: full && shift.assigned.length < guidesNeededFor_(fullCount),   // past tours: red only if it actually ran short-staffed
      guidesWanted: guidesWanted,             // still sent so the N-way check-in split renders here
      secondGuide: shift.secondGuide || '',
      extraGuides: shift.extraGuides || [],
      noShow: !!shift.noShow, noShowGuide: shift.noShowGuide || '',
      bookings
    };
  }).filter(t => t.bookings.length);                              // only tours that actually had bookings

  return { ok: true, guide: name, manager: isManager, history: true,
           month: ym, editable: isCurrent, months: listLedgerMonths_(curYm),
           tours: tours,
           now: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm:ss') };
}

/* ======================= MANAGERS-ONLY TOURS CALENDAR =======================
   A GuruWalk-style WEEK GRID for a manager to glance at / screenshot (and send that image
   to guides if they want — no links, nothing shared). Columns = the operative group-tour
   times from Weekly_Schedule (the manager controls them there); rows = days. Each cell holds
   the tours running then as small tiles: just the language FLAG + the guest count (no name).
   Private tours and the Sagrada-exterior (SF) tour are NOT shown. A tile at/over the full-tour
   cap shows red — the SAME fullTourCount_ rule as the portal's "Full" badge. NO guest PII.

   Reads bookings straight from the BOOKING SHEET (readBookingsIndex_ — ALL future bookings,
   no 45-day cap), so the calendar can show the whole future of the company. It is PAGED: the
   client asks for a window (`from` days ahead, `days` long) and loads more as the manager
   swipes. `hasMore` says a booking exists beyond this window; `lastBookingKey` is the furthest
   upcoming booking. Manager-only + occasional, so it is OFF the guide hot path. */
function apiCalendar_(p) {
  const gate = requireManagerToken_(p);
  if (gate) return gate;                                        // managers only (or expired session)

  const today = todayKey_();
  const fromOffset = Math.max(0, Math.floor(Number(p.from) || 0));
  const days = Math.min(60, Math.max(1, Math.floor(Number(p.days) || 41)));   // one fetch window; the client pages further
  const startKey = addDaysKey_(today, fromOffset);
  const cap = Number(PORTAL.TOUR_FULL_THRESHOLD) || 20;
  // Always let the manager swipe out to ~6 months even with no bookings that far (so they
  // see the future SCHEDULE), and further still while bookings run beyond that.
  const MIN_HORIZON = 182;
  const FLAG = { english: '🇬🇧', spanish: '🇪🇸', french: '🇫🇷', german: '🇩🇪', italian: '🇮🇹' };
  const LANG_ORDER = ['English', 'Spanish', 'French', 'German', 'Italian'];
  const langIdx = function (l) { const i = LANG_ORDER.indexOf(l); return i < 0 ? 99 : i; };

  // COLUMNS come from Weekly_Schedule — the manager controls them there. Operative GROUP-tour
  // times only (SF 9:00 and private get no column). Add an 11:00 or drop the 3:30 and the
  // columns follow. (Off-schedule booking times fold into the nearest column below.)
  const rules = weeklyRules_() || [];
  const slotTime = {};
  rules.forEach(function (r) {
    if (r.isPrivate || r.sfExt) return;
    const t = normTime24_(r.time); const mm = timeToMinutes_(t);
    if (isFinite(mm)) slotTime[mm] = t;
  });
  let slotMins = Object.keys(slotTime).map(Number).sort(function (a, b) { return a - b; });
  if (!slotMins.length) { slotTime[630] = '10:30'; slotTime[930] = '15:30'; slotMins = [630, 930]; }
  const nearestSlot = function (min) {
    let best = slotMins[0], bd = Math.abs(min - best);
    for (let i = 1; i < slotMins.length; i++) { const d = Math.abs(min - slotMins[i]); if (d < bd) { bd = d; best = slotMins[i]; } }
    return best;
  };

  // The days of THIS window.
  const dayKeys = [];
  for (let i = 0; i <= days; i++) dayKeys.push(addDaysKey_(startKey, i));
  const inWindow = {}; dayKeys.forEach(function (k) { inWindow[k] = true; });
  const dayCols = dayKeys.map(function (k) {
    const pp = k.split('-'); const d = new Date(Number(pp[0]), Number(pp[1]) - 1, Number(pp[2]));
    return { key: k, dayName: Utilities.formatDate(d, Session.getScriptTimeZone(), 'EEE'),
             label: Utilities.formatDate(d, Session.getScriptTimeZone(), 'EEE d'),   // no "/month" — the month is the header
             isToday: k === today, weekend: (d.getDay() === 0 || d.getDay() === 6) };
  });

  // Accumulate adults/children per (column, day, language).
  const acc = {};
  const add = function (slotMin, dateKey, language, adults, children) {
    const bd = acc[slotMin] || (acc[slotMin] = {});
    const bl = bd[dateKey] || (bd[dateKey] = {});
    const lk = String(language || '').toLowerCase();
    const t = bl[lk] || (bl[lk] = { lang: language, flag: FLAG[lk] || '', adults: 0, children: 0 });
    t.adults += Number(adults || 0); t.children += Number(children || 0);
  };

  // Seed the scheduled (possibly empty) group slots for each day in the window, so a tour that
  // runs by the weekly pattern shows with 0 guests even before anyone books it.
  dayCols.forEach(function (d) {
    const wd = dayNameFromKey_(d.key);
    rules.forEach(function (r) {
      if (r.isPrivate || r.sfExt || r.day !== wd) return;
      if (r.activeFrom && d.key < toDateKey_(r.activeFrom)) return;
      if (r.activeUntil && d.key > toDateKey_(r.activeUntil)) return;
      const mm = timeToMinutes_(normTime24_(r.time));
      if (isFinite(mm)) add(slotTime.hasOwnProperty(mm) ? mm : nearestSlot(mm), d.key, r.language, 0, 0);
    });
  });

  // Add bookings straight from the BookingSheet (ALL future — no horizon cap). Also track the
  // furthest upcoming booking so the client knows how far to let the manager swipe.
  const idx = readBookingsIndex_();
  let lastBookingKey = '';
  Object.keys(idx).forEach(function (sk) {
    const parts = sk.split('|'); const dateKey = parts[0]; const minutes = Number(parts[1]); const langLower = parts[2] || '';
    if (!dateKey || !Number.isFinite(minutes)) return;
    (idx[sk] || []).forEach(function (r) {
      if (isSfExtSource_(r.source)) return;                      // no SF
      if (/privat/i.test(r.note || '')) return;                  // no private
      if (dateKey >= today && dateKey > lastBookingKey) lastBookingKey = dateKey;
      if (!inWindow[dateKey]) return;                            // only this window's days go in the grid
      const language = LANGUAGES.find(function (l) { return l.toLowerCase() === langLower; }) ||
                       (langLower.charAt(0).toUpperCase() + langLower.slice(1));
      add(slotTime.hasOwnProperty(minutes) ? minutes : nearestSlot(minutes), dateKey, language, r.guests, r.children);
    });
  });

  // For the FULL-tour guide badge we count the guides ACTUALLY on the shift. The real
  // assignment (manual or persisted) lives in the Portal Feed column O — read it for windows
  // that overlap the feed's near-future horizon (full tours are always near-term). A shift with
  // nobody in column O is relying on the weekly-pattern default, so fall back to that; extra
  // (2nd..4th) guides always come from the overlay. This is why a hand-assigned lead the weekly
  // pattern wouldn't name (e.g. Chiara on an Italian tour) now counts.
  const secondMap = secondGuidesMap_();
  let feedGuideByKey = null;
  if (fromOffset < (Number(PORTAL.UPCOMING_DAYS) || 45)) {
    const feed = readPortalFeed_() || {};
    feedGuideByKey = {};
    Object.keys(feed).forEach(function (k) {
      const set = {};
      (feed[k] || []).forEach(function (r) { const g = String(r.feedGuide || '').trim(); if (g) set[g] = 1; });
      const names = Object.keys(set);
      if (names.length) feedGuideByKey[k] = names;
    });
  }
  const grid = {};
  Object.keys(acc).forEach(function (m) {
    grid[m] = {};
    Object.keys(acc[m]).forEach(function (dk) {
      grid[m][dk] = Object.keys(acc[m][dk]).map(function (lk) {
        const t = acc[m][dk][lk];
        const full = fullTourCount_(t.adults, t.children) >= cap;
        const tile = { lang: t.lang, flag: t.flag, people: t.adults + t.children, full: full };
        if (full) {
          const key = shiftKey_(dk, Number(m), t.lang);
          const set = {};
          const fg = feedGuideByKey && feedGuideByKey[key];          // who is actually assigned (feed col O)
          if (fg && fg.length) { fg.forEach(function (g) { set[g] = 1; }); }
          else { const wd = weeklyDefaultGuide_(dk, slotTime[m], t.lang); if (wd) set[wd] = 1; }   // else the weekly lead
          extraGuidesFromVal_(secondMap[key]).forEach(function (g) { if (g) set[g] = 1; });          // + extra guides
          tile.guides = Object.keys(set).length;
        }
        return tile;
      }).sort(function (a, b) { return langIdx(a.lang) - langIdx(b.lang); });
    });
  });

  const slots = slotMins.map(function (m) { return { minutes: m, time: slotTime[m], label: to12h_(slotTime[m]) }; });
  const endKey = dayKeys[dayKeys.length - 1];
  return { ok: true, manager: true, calendar: true, today: today, from: fromOffset, horizonDays: days, cap: cap,
           days: dayCols, slots: slots, grid: grid,
           lastBookingKey: lastBookingKey,
           hasMore: !!(((fromOffset + days) < MIN_HORIZON) || (lastBookingKey && lastBookingKey > endKey)),
           now: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm:ss') };
}

// Write the assigned GUIDE onto a shift's Portal Feed rows (column O). The portal reads
// assignments from the feed, so every assign/unassign mirrors here. It matches every row
// of the shift — its bookings AND its placeholder — of the same private/regular/SF kind
// (a private and a regular tour can share a slot but have different guides). An empty
// `guide` clears it. One read + one write; returns whether the shift has any feed rows.
function writeFeedGuide_(dateKey, time, language, isPrivate, guide, isSf) {
  try {
    const sh = bookingSS_().getSheetByName('Portal Feed');
    if (!sh || sh.getLastRow() < 2) return false;
    const n = sh.getLastRow() - 1;
    const minutes = timeToMinutes_(normTime24_(time));
    const langL = String(language || '').trim().toLowerCase();
    const meta = sh.getRange(2, 1, n, 11).getValues();       // A..K (H=Source, K=Notes)
    const col = sh.getRange(2, 15, n, 1).getValues();        // O = Guide
    let changed = 0, matched = 0;
    for (let i = 0; i < n; i++) {
      const rowSf = isSfExtSource_(String(meta[i][7] || ''));
      const rowPriv = !rowSf && /privat/i.test(String(meta[i][10] || ''));
      const variantMatch = isSf ? rowSf : (!rowSf && rowPriv === !!isPrivate);
      if (toDateKey_(meta[i][0]) === dateKey &&
          timeToMinutes_(normTime24_(meta[i][1])) === minutes &&
          String(meta[i][2] || '').trim().toLowerCase() === langL &&
          variantMatch) {
        matched++;
        if (String(col[i][0] || '') !== String(guide || '')) { col[i][0] = guide || ''; changed++; }
      }
    }
    if (changed) sh.getRange(2, 15, n, 1).setValues(col);
    return matched > 0;   // whether the shift HAS feed rows (so a bare assign knows to add a placeholder)
  } catch (e) { return false; }
}

// Ensure the feed has a row for a shift that has NO booking — a 0-person placeholder
// (Type='shift') carrying the assigned guide — so a bare assignment still appears in the
// feed-only portal. No-op if the shift already has any row of that private/regular kind.
// Best-effort.
function ensureFeedShiftRow_(dateKey, time, language, isPrivate, guide, isSf) {
  try {
    const sh = bookingSS_().getSheetByName('Portal Feed');
    if (!sh) return false;
    const minutes = timeToMinutes_(normTime24_(time));
    const langL = String(language || '').trim().toLowerCase();
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      const meta = sh.getRange(2, 1, n, 11).getValues();
      for (let i = 0; i < n; i++) {
        const rowSf = isSfExtSource_(String(meta[i][7] || ''));
        const rowPriv = !rowSf && /privat/i.test(String(meta[i][10] || ''));
        const variantMatch = isSf ? rowSf : (!rowSf && rowPriv === !!isPrivate);
        if (toDateKey_(meta[i][0]) === dateKey &&
            timeToMinutes_(normTime24_(meta[i][1])) === minutes &&
            String(meta[i][2] || '').trim().toLowerCase() === langL &&
            variantMatch) return false;   // already represented
      }
    }
    // An SF placeholder carries a GYG-SF source so buildScheduleFromFeed_ files it as SF.
    const row = [dateKey, to12h_(normTime24_(time)), language, '', '', 0, 0, isSf ? 'GYG-SF' : '', 0, '',
                 (!isSf && isPrivate) ? 'Private' : '', '', '', '', guide || '', 'shift'];
    const at = sh.getLastRow() + 1;
    sh.getRange(at, 2, 1, 1).setNumberFormat('@');   // Time as text
    sh.getRange(at, 1, 1, 16).setValues([row]);
    return true;
  } catch (e) { return false; }
}

// Delete a shift's 0-person placeholder row(s) from the feed (on delete/reopen).
function removeFeedShiftRow_(dateKey, time, language, isPrivate, isSf) {
  try {
    const sh = bookingSS_().getSheetByName('Portal Feed');
    if (!sh || sh.getLastRow() < 2) return false;
    const minutes = timeToMinutes_(normTime24_(time));
    const langL = String(language || '').trim().toLowerCase();
    const n = sh.getLastRow() - 1;
    const meta = sh.getRange(2, 1, n, 16).getValues();
    for (let i = n - 1; i >= 0; i--) {
      if (String(meta[i][15] || '').trim().toLowerCase() !== 'shift') continue;
      const rowSf = isSfExtSource_(String(meta[i][7] || ''));
      const rowPriv = !rowSf && /privat/i.test(String(meta[i][10] || ''));
      const variantMatch = isSf ? rowSf : (!rowSf && rowPriv === !!isPrivate);
      if (toDateKey_(meta[i][0]) === dateKey &&
          timeToMinutes_(normTime24_(meta[i][1])) === minutes &&
          String(meta[i][2] || '').trim().toLowerCase() === langL &&
          variantMatch) sh.deleteRow(i + 2);
    }
    return true;
  } catch (e) { return false; }
}

// Reconcile the Portal Feed's Guide column (O) from the schedule, which is the authority.
// For every feed row, resolve its shift's guide (a grid assignment, else the weekly
// default) and write it. This catches assignments made directly in the grid, by
// makeSchedule, or a new booking that arrived before its guide was mirrored. Idempotent,
// one read + one write; runs with the hourly queues.
function syncFeedGuides_() {
  const sh = bookingSS_().getSheetByName('Portal Feed');
  if (!sh || sh.getLastRow() < 2) return;
  let schedule;
  try {
    // Only REAL grid assignments are mirrored to the feed. Weekly DEFAULTS are
    // NOT written here — they stay a read-time overlay (applyWeeklyDefaults_), so
    // the feed's Guide column reflects genuine commitments and a default never
    // looks "busy" enough to block reassigning that guide.
    schedule = readSchedule_();
    appendWeeklyScheduleShifts_(schedule);   // so empty offer slots resolve to '' (cleared), not stale
  } catch (e) { return; }
  const byKey = {};
  schedule.forEach(s => {
    byKey[shiftKey_(s.dateKey, s.minutes, s.language) + (s.sfExt ? '|SF' : (s.private ? '|P' : '|R'))] =
      (s.assigned && s.assigned[0]) || '';
  });
  const n = sh.getLastRow() - 1;
  const meta = sh.getRange(2, 1, n, 11).getValues();     // A..K (H idx7=Source, K idx10=Notes)
  const col = sh.getRange(2, 15, n, 1).getValues();      // O = Guide
  let changed = 0;
  for (let i = 0; i < n; i++) {
    const dateKey = toDateKey_(meta[i][0]);
    const minutes = timeToMinutes_(normTime24_(meta[i][1]));
    const language = String(meta[i][2] || '').trim();
    if (!dateKey || !language) continue;
    const isSf = isSfExtSource_(String(meta[i][7] || ''));
    const priv = !isSf && /privat/i.test(String(meta[i][10] || ''));
    const k = shiftKey_(dateKey, minutes, language) + (isSf ? '|SF' : (priv ? '|P' : '|R'));
    let want = byKey[k];
    if (want == null) want = weeklyDefaultGuide_(dateKey, normTime24_(meta[i][1]), language, isSf, priv);
    if (String(col[i][0] || '') !== String(want || '')) { col[i][0] = want || ''; changed++; }
  }
  if (changed) sh.getRange(2, 15, n, 1).setValues(col);
}

// Reconcile the Portal Feed check-ins against the ledger (the money record). Both are
// written at save time, so this is a backstop for the rare case where one write missed:
//   - in the LEDGER but not the feed -> push it onto the feed (safe, disjoint columns)
//   - in the FEED but not the ledger -> FLAG it (the guide may be unpaid)
//   - counts that disagree           -> FLAG
// The portal already treats "checked in on EITHER" as checked in (the union read); this
// keeps the two stores honest. Runs hourly with the queues.
function reconcilePortalFeed_() {
  try {
    const sh = bookingSS_().getSheetByName('Portal Feed');
    if (!sh || sh.getLastRow() < 2) return;
    const feed = sh.getRange(2, 1, sh.getLastRow() - 1, 14).getValues();
    const checkins = readAllCheckins_();                 // bookingId|dateKey -> ledger check-in
    const flags = [];
    feed.forEach((row, i) => {
      const dateKey = toDateKey_(row[0]);
      const id = String(row[9] || '').trim();
      if (!id || !dateKey) return;
      const feedCk = (row[12] === '' || row[12] == null) ? null : Number(row[12]);
      const led = checkins[id + '|' + dateKey];
      const ledCk = led ? Number(led.checkedIn) : null;
      if (ledCk != null && feedCk == null) {
        sh.getRange(i + 2, 14, 1, 1).setNumberFormat('@');
        sh.getRange(i + 2, 13, 1, 2).setValues([[ledCk, hhmmFromStamp_(led.updated) || '']]);   // ledger -> feed
      } else if (feedCk != null && ledCk == null) {
        flags.push('feed-only ' + id + ' (' + feedCk + ')');           // ledger write missed
      } else if (feedCk != null && ledCk != null && feedCk !== ledCk) {
        flags.push('differs ' + id + ' feed=' + feedCk + ' ledger=' + ledCk);
      }
    });
    if (flags.length) portalLog_('feed<->ledger', 0, false, 'CHECK: ' + flags.slice(0, 12).join(' | '));
  } catch (e) { portalLog_('reconcilePortalFeed_', 0, false, String(e).slice(0, 200)); }
}

// Index all active bookings by "dateKey|minutes|Language".
function readBookingsIndex_() {
  const ss = bookingSS_();
  const index = {};

  ss.getSheets().forEach(sh => {
    const tab = sh.getName();
    // Only the ACTIVE language tabs. "Done Tours" also ends in " Tours" but is
    // an aggregate (no booking ids) and must never be parsed as bookings.
    if (tab.indexOf(PORTAL.BOOKING_TAB_SUFFIX) === -1) return;
    if (/^done\b/i.test(tab)) return;
    const language = tab.replace(PORTAL.BOOKING_TAB_SUFFIX, '').trim();
    if (sh.getLastRow() < 2) return;

    // Read 10 cols so column J (the per-booking management note) comes through.
    // The booking sync only ever writes A:I, so column J is the portal's alone.
    const values = sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues();
    values.forEach(row => {
      const dateKey = toDateKey_(row[3]);           // D Tour date
      const minutes = timeToMinutes_(normTime24_(row[4])); // E Time
      if (!dateKey) return;

      const note = String(row[8] || '').trim();
      const key = shiftKey_(dateKey, minutes, language);
      (index[key] = index[key] || []).push({
        name: String(row[0] || '').trim(),
        phone: String(row[1] || '').trim(),
        guests: Number(row[2] || 0),        // ADULTS (paying headcount)
        children: childCountFromNote_(note),// operational info only, never paid
        infants: infantCountFromNote_(note),
        source: String(row[5] || '').trim(),
        income: Number(row[6] || 0),        // OTA income (col G), for the R&R margin
        bookingId: String(row[7] || '').trim(),
        manualNote: String(row[9] || '').trim(),  // J: editable per-booking note
        note                                // "Private" flag comes through here
      });
    });
  });

  return index;
}


// What a guide may see in the shared tour list: every ASSIGNED tour (so they know who's
// working), plus the UNASSIGNED ones they could actually take — their own language, and
// no clash with their own shifts (the same separation rule the assigner uses). A manager
// sees everything unfiltered.
function visibleShiftsForGuide_(shifts, myShifts, guide, isManager) {
  if (isManager) return shifts;
  const sepMs = ASSIGN_CFG.MIN_SEPARATION_HOURS * 3600000;
  const myShiftMs = (myShifts || []).map(s => shiftStartMs_(s.dateKey, s.minutes));
  const speaks = (guide && guide.languages) || {};
  const types = (guide && guide.tourTypes) || { threeH: true, sf: false };
  return (shifts || []).filter(s => {
    // Tour-type gate FIRST (Guides tab "Tour" column): a guide only ever sees the
    // tour type(s) they run — an SF-only guide never sees 3h tours (even assigned
    // ones), and a 3h guide never sees SF tours. 3h/SF guides see both.
    if (s.sfExt ? !types.sf : !types.threeH) return false;
    if (s.assigned && s.assigned.length) return true;          // someone is on it
    if (speaks[s.language] !== true) return false;             // not a language I run
    if (s.sfExt) return true;                                  // SF is short + stackable -> no separation clash
    const st = shiftStartMs_(s.dateKey, s.minutes);
    return !myShiftMs.some(ms => Math.abs(ms - st) < sepMs);   // no clash with my own (3h)
  });
}


// --- Weekly recurring assignment --------------------------------------------
// A Weekly_Schedule rule can name a default guide (col G) who runs that
// day+time+language every week. The overlay (applyWeeklyDefaults_) puts that guide onto
// any matching shift with NO assignment yet, so a manager sets the pattern once and it
// carries over. A manual assignment for a specific date is a real grid lock, so it's
// skipped here and that override wins for the one day.

// Read the Weekly_Schedule rules ONCE per load (shared by both appenders + the defaults)
// and cache them across loads — the tab changes only via a direct sheet edit, so <=TTL
// staleness is fine, and this read is most of the `assemble` phase's cost.
function weeklyRules_() {
  if (__RRX.weekly) return __RRX.weekly;
  const rules = cachedRead_('weekly', PORTAL.CONFIG_TTL, function () {
    try { return readWeeklySchedule_(control_()) || []; } catch (e) { return []; }
  });
  return (__RRX.weekly = rules);
}

// The DEFAULT guide the weekly pattern puts on a given date/time/language, or '' if none
// applies. Single source of truth, shared by the portal overlay (applyWeeklyDefaults_)
// and the attribution path (the GuruWalk / no-show / unassigned queues), so the two never
// disagree: a shift's guide is its grid cell, else this weekly default. Respects the
// rule's active window and requires the guide to be active and to speak the language.
function weeklyDefaultGuide_(dateKey, time, language, isSf, isPrivate) {
  const rules = weeklyRules_();
  if (!rules.length || !dateKey) return '';
  const day = dayNameFromKey_(dateKey).toLowerCase();
  const minutes = timeToMinutes_(normTime24_(time));
  const langL = String(language || '').toLowerCase();
  for (const r of rules) {
    if (!r.guide) continue;
    if (!!r.isPrivate !== !!isPrivate) continue;  // a Private rule staffs only private shifts, and vice versa
    if (!!r.sfExt !== !!isSf) continue;        // an SF rule staffs only SF shifts, and vice versa
    if (String(r.day).toLowerCase() !== day) continue;
    if (String(r.language).toLowerCase() !== langL) continue;
    if (timeToMinutes_(normTime24_(r.time)) !== minutes) continue;
    if (r.activeFrom && dateKey < toDateKey_(r.activeFrom)) continue;
    if (r.activeUntil && dateKey > toDateKey_(r.activeUntil)) continue;
    const g = findGuideByName_(r.guide);
    // A guide on vacation is NOT auto-filled onto their usual slot for that date —
    // the slot shows "Needs a guide" so a manager staffs it (they can still assign
    // anyone manually, including this guide). Soft block by design.
    if (g && isGuideOnVacation_(g, dateKey)) return '';
    // Type gate: never default a guide onto a tour type they don't run (an SF rule
    // that names a 3h-only guide must NOT put e.g. Albert on an SF card). Blank
    // "Tour" defaults to 3h, so 3h defaults are unaffected.
    return (g && g.active && g.languages[language] === true &&
            guideDoesTourType_(r.guide, isSf)) ? r.guide : '';
  }
  return '';
}

/* Manager "Not assigned" clears that must survive the FEED path. The grid marks a
 * clear as "Not assigned (cleared)" (readSchedule_ reads it), but the portal now
 * builds from the FEED, which carries no such marker — so once a Weekly_Schedule
 * default guide exists for a slot, applyWeeklyDefaults_ would re-fill a slot the
 * manager explicitly cleared. We therefore ALSO record each clear in a Script
 * Property keyed by shiftKeyFull_, and overlay it before defaults run. apiAssign_
 * adds the key on a clear and drops it on a real assignment. */
// ============================================================================
// SHARED PORTAL STATE (cross-lane) — flag-gated by Script Property PORTAL_SHARED_STATE=ON.
// The two LIVE lanes (info = standalone, main = bound) are SEPARATE Apps Script
// projects, so their ScriptProperties do NOT share. The portal overlays (extra
// guides, cleared slots, check-in guide index, no-show) and the mutation version
// stamps must be visible to BOTH lanes — otherwise a 2nd guide a manager adds on
// one lane is invisible to a guide reading the other. When ON we keep them in a
// hidden 'Portal_State' tab of the SHARED Control spreadsheet (col A = key, col B =
// JSON/text value); one tab read per request serves everything (memoised in __RRX).
// When OFF the code behaves EXACTLY as before (per-script ScriptProperties), so this
// whole change deploys dark and flips on per-lane with a single property.
//
// WRITE FUNNEL (why two lanes don't corrupt each other): the front-end sends every
// READ to the user's own lane, but every WRITE to the primary (info). So all overlay
// writes land on ONE lane and serialize on its single LockService lock — two lanes can
// never interleave a read-modify-write of the same shared JSON blob. Each write also
// bumps a shared version stamp (PORTAL_CACHE_VER / PORTAL_FEED_VER, above), so the OTHER
// lane's next read misses its cache and re-reads the change. Reads are the heavy, frequent
// traffic (full-schedule rebuilds, every ~30s per phone); writes are rare and cheap — so
// splitting reads across two accounts' runtimes is the win, and funneling writes costs ~nothing.
//
// LANE ROUTING: laneForGuide_(name) returns "A" (info) or "B" (main) from the SHARED map
// PORTAL_LANE_MAP, and is HARD-GATED on the flag — OFF => everyone "A", so the split cannot
// run without the shared store that makes it safe. setlanemap tunes the partition from
// measured load without redeploying. ROLLBACK, cleanest first:
//   - forcelane on=ON  -> everyone "A" but flag STAYS ON, so the shared tab is still the
//                         source of truth and NO overlay made during the split is lost.
//   - setflag  on=OFF  -> last resort: reverts to per-script props (overlays set since the
//                         flip are lost); use only if the shared store itself is the problem.
// ============================================================================
var PORTAL_STATE_TAB = 'Portal_State';
function sharedStateOn_() {
  try { return String(PropertiesService.getScriptProperties().getProperty('PORTAL_SHARED_STATE') || '').toUpperCase() === 'ON'; }
  catch (e) { return false; }
}
// The whole shared tab as {key: value}, read once per request (memoised).
function portalStateAll_() {
  if (typeof __RRX !== 'undefined' && __RRX && __RRX.pstate) return __RRX.pstate;
  var out = {};
  try {
    var sh = control_().getSheetByName(PORTAL_STATE_TAB);
    if (sh) {
      var n = sh.getLastRow();
      if (n >= 1) {
        var vals = sh.getRange(1, 1, n, 2).getValues();
        for (var i = 0; i < vals.length; i++) {
          var k = String(vals[i][0] || '').trim();
          if (k) out[k] = String(vals[i][1] == null ? '' : vals[i][1]);
        }
      }
    }
  } catch (e) { out = {}; }
  if (typeof __RRX !== 'undefined' && __RRX) __RRX.pstate = out;
  return out;
}
// Ensure the hidden tab exists; return the sheet.
function portalStateSheet_() {
  var ss = control_();
  var sh = ss.getSheetByName(PORTAL_STATE_TAB);
  if (!sh) {
    sh = ss.insertSheet(PORTAL_STATE_TAB);
    try { sh.hideSheet(); } catch (e) {}
  }
  return sh;
}
// Read ONE shared key. OFF -> the per-script property (today's behaviour). ON but the
// tab has no row yet -> seed it once from the old property so nothing is lost on cutover.
function portalStateGet_(key) {
  if (!sharedStateOn_()) {
    try { return PropertiesService.getScriptProperties().getProperty(key) || ''; } catch (e) { return ''; }
  }
  var a = portalStateAll_();
  if (Object.prototype.hasOwnProperty.call(a, key)) return a[key];
  try {
    var legacy = PropertiesService.getScriptProperties().getProperty(key);
    if (legacy != null && legacy !== '') { portalStateSet_(key, legacy); return legacy; }
  } catch (e) {}
  return '';
}
// Write ONE shared key. OFF -> the per-script property. ON -> the shared tab (one row
// per key, updated in place), keeping the __RRX memo in step.
function portalStateSet_(key, val) {
  val = String(val == null ? '' : val);
  if (!sharedStateOn_()) {
    try { PropertiesService.getScriptProperties().setProperty(key, val); } catch (e) {}
    return;
  }
  try { portalStateWriteRow_(key, val); }
  catch (e) { /* best-effort; a missed write is recoverable (overlay re-picked, version re-bumped) */ }
}
// Raw tab write for ONE key (flag-independent). Used by portalStateSet_ (when ON) and by the
// one-time seed. Finds the key's row and overwrites it, else appends; keeps the __RRX memo.
function portalStateWriteRow_(key, val) {
  val = String(val == null ? '' : val);
  var sh = portalStateSheet_();
  var n = sh.getLastRow();
  var row = 0;
  if (n >= 1) {
    var keys = sh.getRange(1, 1, n, 1).getValues();
    for (var i = 0; i < keys.length; i++) { if (String(keys[i][0]) === key) { row = i + 1; break; } }
  }
  if (!row) row = (n || 0) + 1;
  sh.getRange(row, 1, 1, 2).setValues([[key, val]]);
  if (typeof __RRX !== 'undefined' && __RRX && __RRX.pstate) __RRX.pstate[key] = val;
}
// ONE-TIME cutover seed: copy THIS script's current overlays + version stamps into the shared
// tab, BEFORE the flag is flipped on either lane. Run it on the AUTHORITATIVE lane (info, which
// has been serving everyone) so the shared truth starts from info's values — never the other
// lane's stale copy, and never a lazy seed that races the 5-minute trigger. Flag-independent
// (writes the tab directly), idempotent (overwrites the same rows), safe to re-run.
// Cutover: flip PORTAL_SHARED_STATE on THIS lane (manager-gated, works on live — unlike the
// staging-only sharedstate diag). Call it on info AND on main so BOTH lanes read the shared tab.
// Returns the new flag + what this lane now reads, so the one-click can confirm each lane.
function setSharedFlag_(p) {
  var props = PropertiesService.getScriptProperties();
  var on = String((p && p.on) || '').toUpperCase();
  var yes = (on === 'ON' || on === '1' || on === 'TRUE');
  var no = (on === 'OFF' || on === '0' || on === 'FALSE');
  if (!yes && !no) return { ok: false, error: 'pass on=ON or on=OFF' };
  props.setProperty('PORTAL_SHARED_STATE', yes ? 'ON' : 'OFF');
  __RRX = {};
  return { ok: true, flag: yes ? 'ON' : 'OFF', sharedOn: sharedStateOn_(), cacheVer: cacheVersion_(), feedVer: feedCacheVersion_() };
}
// Overlay-preserving rollback switch. ON => laneForGuide_ returns 'A' for everyone (single-lane
// on info) while PORTAL_SHARED_STATE stays ON, so the shared tab stays authoritative and no overlay
// made during the split is lost (unlike flipping the flag OFF, which reverts to the frozen pre-split
// properties). Per-script — call it on BOTH lanes. on=OFF restores the normal split.
function setForceSingleLane_(p) {
  var props = PropertiesService.getScriptProperties();
  var isStaging = String(props.getProperty('ENV') || '') === 'staging';
  if (!isStaging) { var gate = requireManagerToken_(p); if (gate) return gate; }   // live: managers only
  var on = String((p && p.on) || '').toUpperCase();
  var yes = (on === 'ON' || on === '1' || on === 'TRUE');
  var no = (on === 'OFF' || on === '0' || on === 'FALSE');
  if (!yes && !no) return { ok: false, error: 'pass on=ON or on=OFF' };
  props.setProperty('PORTAL_FORCE_SINGLE_LANE', yes ? 'ON' : '');
  __RRX = {};
  return { ok: true, forceSingleLane: yes, note: yes ? 'Everyone on lane A (info); shared state still ON; overlays preserved.' : 'Normal split restored.' };
}
function seedPortalStateFromProps_() {
  // ONE-TIME ONLY. Once the flag is ON the SHARED TAB is the source of truth and this script's
  // own properties are a FROZEN pre-cutover snapshot — re-seeding would overwrite live overlays
  // with that stale copy. So refuse once shared state is ON; the seed is a pre-flip tool only.
  if (sharedStateOn_()) {
    return { ok: false, error: 'Shared state is already ON — the shared tab is authoritative now. Seed is a one-time PRE-cutover tool; refusing to overwrite live overlays with frozen properties.' };
  }
  var props = PropertiesService.getScriptProperties();
  var keys = ['PORTAL_SECOND_GUIDES', 'PORTAL_CLEARED_SLOTS', 'PORTAL_CHECKIN_GUIDE2', 'PORTAL_NOSHOW', 'PORTAL_CACHE_VER', 'PORTAL_FEED_VER', 'PORTAL_LANE_MAP'];
  var seeded = [];
  keys.forEach(function (k) {
    var v = props.getProperty(k);
    if (v != null && v !== '') { portalStateWriteRow_(k, v); seeded.push(k); }
  });
  __RRX = {};
  return { ok: true, seeded: seeded, tabKeys: Object.keys(portalStateAll_()) };
}

function clearedSlotsSet_() {
  if (typeof __RRX !== 'undefined' && __RRX && __RRX.clearedSet) return __RRX.clearedSet;
  let o = {};
  try { o = JSON.parse(portalStateGet_('PORTAL_CLEARED_SLOTS') || '{}') || {}; }
  catch (e) { o = {}; }
  if (!o || typeof o !== 'object') o = {};
  if (typeof __RRX !== 'undefined' && __RRX) __RRX.clearedSet = o;
  return o;
}
function setClearedSlot_(key, cleared) {
  try {
    let o = {}; try { o = JSON.parse(portalStateGet_('PORTAL_CLEARED_SLOTS') || '{}') || {}; } catch (e) { o = {}; }
    if (!o || typeof o !== 'object') o = {};
    const today = todayKey_();
    Object.keys(o).forEach(k => { if (String(k).split('|')[0] < today) delete o[k]; });   // prune past
    if (cleared) o[key] = 1; else delete o[key];
    portalStateSet_('PORTAL_CLEARED_SLOTS', JSON.stringify(o));
    if (typeof __RRX !== 'undefined' && __RRX) __RRX.clearedSet = o;
  } catch (e) { /* best-effort; a missed write only means the clear may re-fill until re-cleared */ }
}
// Mark every shift the manager explicitly cleared so applyWeeklyDefaults_ leaves it
// "Not assigned" instead of re-filling it with the Weekly_Schedule default.
function applyClearedOverlay_(schedule) {
  const set = clearedSlotsSet_();
  if (!set || !Object.keys(set).length) return;
  schedule.forEach(s => {
    if (set[shiftKeyFull_(s)] && !(s.assigned && s.assigned.length)) { s.cleared = true; s.status = 'Not assigned'; }
  });
}

/* SECOND GUIDE overlay. A full (20+) GROUP tour can run with two guides. Guide 1
 * is the normal assignment (grid cell + feed Guide column + makeSchedule lock,
 * ALL unchanged). Guide 2 is a PORTAL-ONLY concept — exactly like the cleared-slot
 * overlay above — stored in a Script Property keyed by shiftKeyFull_ and layered on
 * after the weekly defaults, so it never touches the grid, the feed, or the weekly
 * scheduler. apiAssign_ with slot=2 writes it; applySecondGuideOverlay_ reads it and
 * appends the second name to the shift's `assigned` array (so that guide also SEES
 * the tour) and exposes it as `secondGuide`. Private tours never get a second guide. */
function secondGuidesMap_() {
  if (typeof __RRX !== 'undefined' && __RRX && __RRX.secondGuides) return __RRX.secondGuides;
  let o = {};
  try { o = JSON.parse(portalStateGet_('PORTAL_SECOND_GUIDES') || '{}') || {}; }
  catch (e) { o = {}; }
  if (!o || typeof o !== 'object') o = {};
  if (typeof __RRX !== 'undefined' && __RRX) __RRX.secondGuides = o;
  return o;
}
// Normalise one overlay value to an EXTRA-guides array [g2, g3, g4] (slots 2..4).
// Legacy value is a single name string (= one 2nd guide); a newer value is already an
// array. Trailing empties are trimmed; the result never includes guide 1 (slot 1 lives
// in the grid, not here).
function extraGuidesFromVal_(val) {
  let arr;
  if (Array.isArray(val)) arr = val.slice();
  else if (val) arr = [val];                               // legacy single 2nd guide
  else arr = [];
  arr = arr.map(x => String(x || '').trim());
  while (arr.length && !arr[arr.length - 1]) arr.pop();    // drop trailing empties
  return arr;
}
// Set the guide in ONE extra slot (slot 2, 3 or 4) for a shift. Stored as an array in
// the same PORTAL_SECOND_GUIDES overlay; slot N -> index N-2. Clearing a slot blanks it
// (keeping earlier slots), then trailing empties are trimmed and an empty entry removed.
function setExtraGuide_(key, slot, guide) {
  const idx = (Number(slot) || 2) - 2;
  if (idx < 0 || idx > 2) return;                          // only slots 2..4
  try {
    let o = {}; try { o = JSON.parse(portalStateGet_('PORTAL_SECOND_GUIDES') || '{}') || {}; } catch (e) { o = {}; }
    if (!o || typeof o !== 'object') o = {};
    const today = todayKey_();
    Object.keys(o).forEach(k => { if (String(k).split('|')[0] < today) delete o[k]; });   // prune past
    const arr = extraGuidesFromVal_(o[key]);
    while (arr.length <= idx) arr.push('');                 // pad so idx exists
    arr[idx] = String(guide || '').trim();
    while (arr.length && !arr[arr.length - 1]) arr.pop();   // re-trim trailing empties
    if (arr.length) o[key] = arr; else delete o[key];
    portalStateSet_('PORTAL_SECOND_GUIDES', JSON.stringify(o));
    if (typeof __RRX !== 'undefined' && __RRX) __RRX.secondGuides = o;
  } catch (e) { /* best-effort; a missed write only means the extra guide must be re-picked */ }
}
// Back-compat shim: the full-tour SECOND guide is just slot 2.
function setSecondGuide_(key, guide) { setExtraGuide_(key, 2, guide); }
// Append the manager-chosen EXTRA guides (slots 2..4) to each matching GROUP shift.
// Runs AFTER applyWeeklyDefaults_ so guide 1 is already in place; the extras become
// `extraGuides` (and `secondGuide` = the first, for back-compat) and are appended to
// `assigned` so each co-guide also SEES the tour. Private tours never get extra guides.
function applySecondGuideOverlay_(schedule) {
  const map = secondGuidesMap_();
  if (!map || !Object.keys(map).length) return;
  schedule.forEach(s => {
    if (s.private) return;                                 // private tours never get extra guides
    const extras = extraGuidesFromVal_(map[shiftKeyFull_(s)]).filter(Boolean);
    if (!extras.length) return;
    s.extraGuides = extras;
    s.secondGuide = extras[0] || '';                       // back-compat single field
    if (!s.assigned) s.assigned = [];
    extras.forEach(g => addGuideToSet_(s.assigned, g));
  });
}

// Add a guide name to a set-array unless an equal name (case/space-insensitive) is already
// there. The ONE place the "union of guides on a shift" rule lives, so the live overlay and
// the History reconstruction build the guide set the same way.
function addGuideToSet_(arr, name) {
  const n = String(name || '').trim();
  if (n && !arr.some(a => sameName_(a, n))) arr.push(n);
  return arr;
}

/* ───────── Co-guides ON THE SCHEDULE GRID (visibility only) ─────────
 * The full-tour 2nd/3rd/4th guides live in the PORTAL_SECOND_GUIDES overlay (the source of
 * truth — apiAssign slot>=2 writes it). They used to be portal-only. To let a manager SEE
 * them in the Control sheet, we PAINT them onto each Schedule_<lang> grid as plain "+ Name"
 * lines beneath the primary guide. This is NOT a second store: the paint reads the overlay
 * and is idempotent (it strips any old "+" lines and rewrites the current set). The "+"
 * marker is skipped by EVERY grid name-reader (readSchedule_, readLockedAssignments_, and
 * the two schedule validators in assignShifts.gs), so a co-guide can never be read back as a
 * primary guide or a manager lock. Private tours never get co-guides. */

// "+ Name" lines for one shift, taken from the overlay (empty when there are none).
function coGuideGridLines_(dateKey, time, language, isSf) {
  const key = shiftKey_(dateKey, timeToMinutes_(time), language) + '|' + variantKey_(!!isSf, false, 1);
  return extraGuidesFromVal_(secondGuidesMap_()[key]).filter(Boolean).map(g => '+ ' + g);
}

// Rewrite ONLY the "+ co-guide" lines of a cell, preserving the primary line(s) and their
// exact styling (a bold lock stays bold; grey italic "cleared" stays grey). Co-guides are
// always appended LAST and never bold. Idempotent — existing "+" lines are stripped first.
function setCellCoGuideLines_(cell, coLines) {
  const rtv = cell.getRichTextValue();
  const full = rtv ? rtv.getText() : String(cell.getValue() || '');
  const oldLines = full.split('\n');
  const baseLines = oldLines.filter(l => !/^\s*\+/.test(l));
  const hadExtra = baseLines.length !== oldLines.length;
  const extras = (coLines || []).filter(Boolean);
  if (!extras.length && !hadExtra) return;                 // nothing to add, nothing to clear
  const baseText = baseLines.join('\n');
  const newText = extras.length ? (baseText ? baseText + '\n' + extras.join('\n') : extras.join('\n')) : baseText;
  if (!newText) { cell.setValue(''); return; }             // no primary and no co-guides left
  let b = SpreadsheetApp.newRichTextValue().setText(newText);
  // Copy the primary region's styling run-by-run. Extras are always appended AFTER the base,
  // so base char indices are unchanged; runs inside the OLD "+" lines are dropped.
  if (rtv && rtv.getRuns) {
    rtv.getRuns().forEach(run => {
      const s = run.getStartIndex();
      if (s >= baseText.length) return;
      const e = Math.min(run.getEndIndex(), baseText.length);
      if (e > s) b = b.setTextStyle(s, e, run.getTextStyle());
    });
  }
  cell.setRichTextValue(b.build());
}

// Paint the co-guides for ONE shift onto its existing grid cell (never creates a row/column —
// if the tour has no cell yet, the next makeSchedule paints it). Best-effort.
function paintCoGuideCell_(language, dateKey, time, isSf) {
  try {
    const sh = control_().getSheetByName(scheduleTabName_(language, isSf));
    if (!sh || sh.getLastRow() < 3) return;
    const anchor = gridAnchor_(String(sh.getRange(1, 1).getDisplayValue() || ''));
    const timeRow = sh.getRange(2, 1, 1, Math.max(2, sh.getLastColumn())).getDisplayValues()[0];
    let colNum = -1;
    for (let c = 1; c < timeRow.length; c++) {
      const h = parseGridTimeHeader_(timeRow[c]);
      if (h && !h.isPrivate && h.time === time && (!!h.isSf === !!isSf)) { colNum = c + 1; break; }
    }
    if (colNum === -1) return;
    const colA = sh.getRange(3, 1, sh.getLastRow() - 2, 1).getDisplayValues();
    let rowNum = -1;
    for (let i = 0; i < colA.length; i++) {
      if (gridLabelToKey_(String(colA[i][0] || '').trim(), anchor) === dateKey) { rowNum = i + 3; break; }
    }
    if (rowNum === -1) return;
    setCellCoGuideLines_(sh.getRange(rowNum, colNum), coGuideGridLines_(dateKey, time, language, isSf));
  } catch (e) { /* visibility paint is best-effort; makeSchedule repaints */ }
}

// Paint EVERY shift's co-guides onto all Schedule_<lang> grids — used at the END of
// makeSchedule, after the grids are rebuilt. Only touches cells that have, or had, a "+"
// line, so it writes just the handful of full-tour cells.
function paintCoGuidesOntoGrids_() {
  try {
    const ss = control_();
    ss.getSheets().forEach(sheet => {
      const parsed = parseScheduleTabName_(sheet.getName());
      if (!parsed || !parsed.language || sheet.getLastRow() < 3) return;
      const language = parsed.language, tabIsSf = parsed.isSf;
      const dv = sheet.getDataRange().getDisplayValues();
      const anchor = gridAnchor_(String((dv[0] && dv[0][0]) || ''));
      const timeRow = dv[1] || [];
      for (let r = 2; r < dv.length; r++) {
        const dateKey = gridLabelToKey_(String(dv[r][0] || '').trim(), anchor);
        if (!dateKey) continue;
        for (let c = 1; c < timeRow.length; c++) {
          const h = parseGridTimeHeader_(timeRow[c]);
          if (!h) continue;
          const colSf = tabIsSf || h.isSf;
          if (h.isPrivate && !colSf) continue;             // private never has co-guides
          const extras = coGuideGridLines_(dateKey, h.time, language, colSf);
          const hasOld = /(^|\n)\s*\+/.test(String(dv[r][c] || ''));
          if (!extras.length && !hasOld) continue;          // skip the vast majority of cells
          setCellCoGuideLines_(sheet.getRange(r + 1, c + 1), extras);
        }
      }
    });
  } catch (e) { /* best-effort visibility */ }
}

/* On a two-guide tour, each guest is checked in under guide 1 or guide 2 (the 1/2
 * buttons) and paid to THAT guide's ledger tab. The ledger IS the money record; this
 * small overlay just remembers which guests went to guide 2 so a RELOAD shows the
 * right button active (the feed M/N is guide-agnostic). Same Script-Property pattern
 * as the second guide / cleared slots. Value = the booking's dateKey (for pruning).
 * Guide 1 is the default, so only guide-2 guests are stored. */
// Raw overlay of which GUIDE INDEX (2..4) checked a party in, so a reload restores the
// right 1/2/3/4 button. Value is "idx|dateKey" (newer) or a bare dateKey (legacy = idx 2).
function checkinGuideIdxRaw_() {
  if (typeof __RRX !== 'undefined' && __RRX && __RRX.ckG2) return __RRX.ckG2;
  let o = {};
  try { o = JSON.parse(portalStateGet_('PORTAL_CHECKIN_GUIDE2') || '{}') || {}; }
  catch (e) { o = {}; }
  if (!o || typeof o !== 'object') o = {};
  if (typeof __RRX !== 'undefined' && __RRX) __RRX.ckG2 = o;
  return o;
}
// bookingId -> guide index (2..4) for parties checked in under an EXTRA guide. A bare
// date-string value is the legacy "checked in under guide 2" marker, so it reads as 2.
function checkinGuideIdxSet_() {
  const raw = checkinGuideIdxRaw_();
  const out = {};
  Object.keys(raw).forEach(id => {
    const v = String(raw[id] || '');
    const m = v.indexOf('|');
    const idx = m > 0 ? (Number(v.slice(0, m)) || 2) : 2;   // "idx|date" -> idx; bare date -> 2
    if (idx >= 2 && idx <= 4) out[id] = idx;
  });
  return out;
}
// Back-compat: the old call site asked "is this booking checked in under guide 2?".
function checkinGuide2Set_() { return checkinGuideIdxSet_(); }
// Record (or clear) which guide index checked a party in. idx <= 1 clears the overlay
// (guest is on guide 1 — the default), idx 2..4 stores "idx|dateKey".
function setCheckinGuideIdx_(bookingId, dateKey, idx) {
  const id = String(bookingId || '').trim();
  if (!id) return;
  const n = Number(idx) || 1;
  try {
    const p = PropertiesService.getScriptProperties();
    let o = {}; try { o = JSON.parse(portalStateGet_('PORTAL_CHECKIN_GUIDE2') || '{}') || {}; } catch (e) { o = {}; }
    if (!o || typeof o !== 'object') o = {};
    const today = todayKey_();
    // Prune past: value may be "idx|date" or a bare date — compare the date part.
    Object.keys(o).forEach(k => {
      const v = String(o[k] || ''); const m = v.indexOf('|');
      const d = m > 0 ? v.slice(m + 1) : v;
      if (d < today) delete o[k];
    });
    if (n >= 2 && n <= 4) o[id] = n + '|' + String(dateKey || today); else delete o[id];
    portalStateSet_('PORTAL_CHECKIN_GUIDE2', JSON.stringify(o));
    if (typeof __RRX !== 'undefined' && __RRX) __RRX.ckG2 = o;
  } catch (e) { /* best-effort; a miss only means a reload may show the wrong 1/2/3/4 button until re-tapped (pay is correct in the ledger) */ }
}
// Back-compat shim for the old boolean API (true = guide 2, false = guide 1).
function setCheckinGuide2_(bookingId, dateKey, isG2) { setCheckinGuideIdx_(bookingId, dateKey, isG2 ? 2 : 1); }

/* FULL NO-SHOW overlay. When nobody in a tour's group turns up, the guide who ran
 * it is still owed a flat €10 (PORTAL.NO_SHOW_PAY). apiNoShow_ logs that as a
 * 'No-show' ledger line (the pay record) AND records the tour here so the card
 * shows the no-show state. Same Script-Property pattern as the others; keyed by
 * shiftKeyFull_, value = the paid guide's name, pruned by date. */
function noShowMap_() {
  if (typeof __RRX !== 'undefined' && __RRX && __RRX.noShow) return __RRX.noShow;
  let o = {};
  try { o = JSON.parse(portalStateGet_('PORTAL_NOSHOW') || '{}') || {}; }
  catch (e) { o = {}; }
  if (!o || typeof o !== 'object') o = {};
  if (typeof __RRX !== 'undefined' && __RRX) __RRX.noShow = o;
  return o;
}
function setNoShow_(key, guide) {
  try {
    let o = {}; try { o = JSON.parse(portalStateGet_('PORTAL_NOSHOW') || '{}') || {}; } catch (e) { o = {}; }
    if (!o || typeof o !== 'object') o = {};
    // Keep the last HISTORY_DAYS days, not just today-forward: a no-show flagged from
    // the History view sits on a PAST date, so pruning everything before today would
    // drop it the moment the next no-show is recorded.
    const floor = addDaysKey_(todayKey_(), -(Number(PORTAL.HISTORY_DAYS) || 2));
    Object.keys(o).forEach(k => { if (String(k).split('|')[0] < floor) delete o[k]; });   // prune beyond the window
    if (guide) o[key] = String(guide); else delete o[key];
    portalStateSet_('PORTAL_NOSHOW', JSON.stringify(o));
    if (typeof __RRX !== 'undefined' && __RRX) __RRX.noShow = o;
  } catch (e) { /* best-effort; the ledger line is the pay record either way */ }
}
// Mark each tour a manager/guide flagged as a full no-show, so the card shows it.
function applyNoShowOverlay_(schedule) {
  const map = noShowMap_();
  if (!map || !Object.keys(map).length) return;
  schedule.forEach(s => {
    const g = map[shiftKeyFull_(s)];
    if (g) { s.noShow = true; s.noShowGuide = g; }
  });
}

// Overlay each shift's weekly-default guide onto any slot that has no real assignment yet.
function applyWeeklyDefaults_(schedule) {
  // A default must YIELD to a real assignment: if the default guide is already
  // really assigned within the separation window (e.g. a manager moved them to
  // the adjacent 11:00), don't also default them onto the 10:00 — that would
  // double-book them and, worse, make them look "busy" so they couldn't be
  // assigned at all. Real assignments already on `schedule` are the truth; the
  // defaults we add here get folded in as we go so two defaults can't clash.
  const busy = buildBusyMap_(schedule);
  const sepMs = ASSIGN_CFG.MIN_SEPARATION_HOURS * 3600000;
  const addBusy = (g, dateKey, minutes, s) => {
    const nk = String(g).trim().toLowerCase();
    (busy[nk] = busy[nk] || []).push({ ms: shiftStartMs_(dateKey, minutes), k: shiftKeyFull_(s) });
  };
  schedule.forEach(s => {
    // Private tours ALSO take a weekly default now (a Private row in Weekly_Schedule
    // names the guide who runs the private at that slot — e.g. English 10:30 private
    // = Carlos, 15:30 private = Albert). It only fills a private card that already
    // exists (i.e. has a booking); it never creates one.
    if (s.cleared) return;                              // manager explicitly cleared -> stays empty ("my clear wins")
    if (s.assigned && s.assigned.length) return;        // a real assignment always wins
    const guide = weeklyDefaultGuide_(s.dateKey, s.time, s.language, s.sfExt, s.private);
    if (!guide) return;
    const st = shiftStartMs_(s.dateKey, s.minutes);
    const gb = busy[guide.trim().toLowerCase()] || [];
    // The SF exterior tour is a SHORT add-on: the same SF guide is meant to run
    // consecutive SF slots (9:00, 11:00, 13:00, 15:00), so the 5h separation that
    // protects the 3h tour must NOT block the SF weekly default. 3h keeps it.
    const sep = s.sfExt ? 0 : sepMs;
    if (sep && gb.some(x => Math.abs(x.ms - st) < sep)) return;   // 3h guide really busy nearby -> skip the default
    s.assigned = [guide];
    s.status = 'OK';
    s.weeklyDefault = true;                             // marker: filled by the weekly pattern
    addBusy(guide, s.dateKey, s.minutes, s);
  });
}


// Surface bookings that have no matching schedule shift yet as live "extra" shifts, so a
// reservation shows in the portal immediately — before the weekly makeSchedule turns it
// into a Schedule_<Language> grid. Language-agnostic, so a tour in any language (even one
// with no grid yet) appears the moment its booking lands; never duplicates a shift the
// grid already has. (Used only on the no-feed fallback path.)
function appendOrphanBookingShifts_(schedule, bookingsByKey) {
  const today = todayKey_();
  const maxKey = addDaysKey_(today, PORTAL.UPCOMING_DAYS);
  const haveReg = new Set(schedule.filter(s => !s.private && !s.sfExt).map(s => shiftKey_(s.dateKey, s.minutes, s.language)));
  const havePriv = new Set(schedule.filter(s => s.private).map(s => shiftKey_(s.dateKey, s.minutes, s.language)));
  const haveSf = new Set(schedule.filter(s => s.sfExt).map(s => shiftKey_(s.dateKey, s.minutes, s.language)));

  Object.keys(bookingsByKey).forEach(key => {
    const parts = key.split('|');
    const dateKey = parts[0];
    const minutes = Number(parts[1]);
    const langLower = parts[2] || '';
    if (!dateKey || !Number.isFinite(minutes)) return;
    if (dateKey < today || dateKey > maxKey) return;   // only the upcoming window
    if (shiftIsOver_(dateKey, minutes)) return;        // not tours that already ran

    const language = LANGUAGES.find(l => l.toLowerCase() === langLower) ||
                     (langLower.charAt(0).toUpperCase() + langLower.slice(1));
    const time = Math.floor(minutes / 60) + ':' + String(minutes % 60).padStart(2, '0');
    const base = {
      dateKey, dateText: prettyDate_(dateKey), day: dayNameFromKey_(dateKey),
      time, timeLabel: to12h_(time), minutes, language
    };
    const bs = bookingsByKey[key] || [];
    const isSfB = b => isSfExtSource_(b.source);
    if (bs.some(b => !isSfB(b) && !/privat/i.test(b.note || '')) && !haveReg.has(key)) {
      haveReg.add(key);
      schedule.push(Object.assign({}, base, { private: false, assigned: [], status: 'Not assigned', extra: true }));
    }
    if (bs.some(b => !isSfB(b) && /privat/i.test(b.note || '')) && !havePriv.has(key)) {
      havePriv.add(key);
      schedule.push(Object.assign({}, base, { private: true, privIndex: 1, assigned: [], status: 'Not assigned', extra: true }));
    }
    if (bs.some(isSfB) && !haveSf.has(key)) {
      haveSf.add(key);
      schedule.push(Object.assign({}, base, { private: false, sfExt: true, privIndex: 1, tourName: 'SF', assigned: [], status: 'Not assigned', extra: true }));
    }
  });
}

// Sort shifts in date-then-time-then-language order, used everywhere the list is built.
function sortSchedule_(s) {
  s.sort((a, b) =>
    (a.dateKey < b.dateKey ? -1 : a.dateKey > b.dateKey ? 1 : 0) ||
    (a.minutes - b.minutes) ||
    String(a.language).localeCompare(String(b.language)));
}

// LANGUAGE SAFETY NET (born from the 2026-12-07 incident). Never DISPLAY a guide on a tour in a
// language they don't speak. Assignments normally come from the feed's Guide column; if that cell
// is briefly wrong (a stale/overloaded assemble, a mis-tap in the dropdown), the portal must NOT
// show e.g. an English-only guide on a German tour — because then the real German guide never
// sees that card and the tour is silently missed (the worst failure). So, as the LAST step of
// EVERY assemble, drop any assigned / second / no-show guide who is KNOWN not to speak the shift's
// language. The card then shows "Not assigned" — still visible and staffable to the right-language
// guides and to managers — never a false guide. FAIL-SAFE: an UNKNOWN name (not in the Guides tab)
// is KEPT; we only remove a guide we can PROVE can't run it, so a name-lookup quirk never hides a
// real assignment. The Guides-tab capability columns are the single source of truth.
function enforceLanguageCapability_(schedule) {
  if (!Array.isArray(schedule)) return;
  schedule.forEach(function (s) {
    var lang = s && s.language;
    if (!lang) return;                          // language-agnostic slot (e.g. a blank-language private) — nothing to check
    var canRun = function (name) {
      if (!name) return false;
      var g = findGuideByName_(name);
      if (!g || !g.languages) return true;      // unknown guide -> don't second-guess, keep (fail safe)
      return g.languages[lang] === true;
    };
    if (Array.isArray(s.assigned) && s.assigned.length) {
      var kept = s.assigned.filter(canRun);
      if (kept.length !== s.assigned.length) {
        s.assigned = kept;
        if (!kept.length && s.status === 'OK') s.status = 'Not assigned';
      }
    }
    if (s.secondGuide && !canRun(s.secondGuide)) delete s.secondGuide;
    if (s.noShowGuide && !canRun(s.noShowGuide)) { delete s.noShowGuide; delete s.noShow; }
  });
}

// Build the portal's shift list FROM THE FEED, with no schedule-grid read. Each feed row
// carries its shift's assigned guide (feedGuide) and whether it's a real booking or a
// 0-person 'shift' placeholder. Produces one shift per date|time|language + variant
// (regular/private/SF), its guide taken from the feedGuide its rows carry, windowed to
// the range the portal shows. Grid assignments (makeSchedule / manual) reach the feed
// through syncFeedGuides_.
function buildScheduleFromFeed_(feedIndex, maxDaysAhead) {
  const today = todayKey_();
  // Window the build to the load's window (default 3 days) so a guide's tours and
  // the manager's All-tours are only assembled + serialized for the days shown.
  const days = Math.min(PORTAL.UPCOMING_DAYS, Math.max(1, Number(maxDaysAhead) || PORTAL.UPCOMING_DAYS));
  const maxKey = addDaysKey_(today, days);
  const byKey = {};
  Object.keys(feedIndex).forEach(sk => {
    const parts = sk.split('|');
    const dateKey = parts[0];
    const minutes = Number(parts[1]);
    const langLower = parts[2] || '';
    if (!dateKey || !Number.isFinite(minutes)) return;
    if (dateKey < today || dateKey > maxKey) return;
    if (shiftIsOver_(dateKey, minutes)) return;
    const language = LANGUAGES.find(l => l.toLowerCase() === langLower) ||
                     (langLower.charAt(0).toUpperCase() + langLower.slice(1));
    const time = Math.floor(minutes / 60) + ':' + String(minutes % 60).padStart(2, '0');
    (feedIndex[sk] || []).forEach(r => {
      const isSf = isSfExtSource_(r.source);                 // Sagrada exterior = its own tour
      const isPriv = !isSf && /privat/i.test(r.note || '');
      const kk = sk + '|' + variantKey_(isSf, isPriv, 1);
      let sh = byKey[kk];
      if (!sh) {
        sh = byKey[kk] = {
          dateKey, minutes, time, timeLabel: to12h_(time),
          language, day: dayNameFromKey_(dateKey), dateText: prettyDate_(dateKey),
          private: isPriv, privIndex: 1, sfExt: isSf, tourName: isSf ? 'SF' : '3h',
          assigned: [], status: 'Not assigned'
        };
      }
      if (r.feedGuide && !sh.assigned.length) { sh.assigned = [r.feedGuide]; sh.status = 'OK'; }
    });
  });
  return Object.keys(byKey).map(k => byKey[k]);
}

// The full assembly pipeline, in ONE place so the live portal fallback and the pre-built
// "near-future Portal feed" tab can't drift. Pure over already-read data (feed +
// Weekly_Schedule + overlays); reads no Gmail.
function assembleSchedule_(feed, horizonDays) {
  const s = buildScheduleFromFeed_(feed, horizonDays);
  appendWeeklyScheduleShifts_(s, horizonDays);
  applyClearedOverlay_(s);
  applyWeeklyDefaults_(s);
  applySecondGuideOverlay_(s);
  applyNoShowOverlay_(s);
  enforceLanguageCapability_(s);   // SAFETY NET: never surface a guide on a language they can't run
  sortSchedule_(s);
  return s;
}

// Make a pre-built snapshot (the "near-future Portal feed", up to ~5 min old) reflect any
// mutation made SINCE it was built, using the SAME authoritative sources a cold build uses
// (the FRESH feed Guide column + the overlay Script Properties). This is what lets a
// manager's just-made assign / move / clear / 2nd-guide / no-show show on the very NEXT
// load — instead of waiting for the next rebuild — WITHOUT paying for a full cold assemble
// (which re-derives the whole shift structure). It keeps only the snapshot's STRUCTURE
// (which tours exist) and recomputes assignments + overlays, so the slow part is reused and
// the fast-changing part is always current.
//
// Returns FALSE when the fresh feed holds an in-window tour (a real booking) the snapshot's
// structure does NOT contain — i.e. a brand-new slot appeared since the rebuild — so the
// caller falls back to a cold build and the new booking can never be hidden. Maxim: cannot
// miss a booking.
function reapplySnapshotMutations_(schedule, bookingsByKey, today, maxKey) {
  // ⚠ WHAT MIGHT FAIL (this is the assignment-DISPLAY path — a bug here shows the WRONG guide,
  // which is exactly the Nov-19 incident's symptom). The invariant: the output MUST equal a
  // cold assembleSchedule_. It holds because (a) the guide re-derivation below is byte-for-byte
  // the same rule as buildScheduleFromFeed_ (first feed row of the matching variant with a
  // guide wins — placeholder rows included), and (b) the overlays are re-applied in the SAME
  // order. The one KNOWN gap: a brand-new EMPTY offer slot added by a Weekly_Schedule edit in
  // the last ~5 min is NOT force-rebuilt (only new BOOKING slots are, by the safety net below)
  // — it appears on the next snapshot rebuild. That is acceptable (no booking = no one missed;
  // a cannot-miss BOOKING slot IS guarded). If you ever add a new overlay or change the
  // guide-pick rule in buildScheduleFromFeed_, mirror it HERE too or the fast path will drift.
  // 1. Re-derive each shift's REAL (slot-1) assignment from the fresh feed Guide column,
  //    exactly as buildScheduleFromFeed_ does (first feed row carrying a guide wins),
  //    discarding whatever the snapshot baked in. The overlays below re-add the weekly
  //    default / 2nd guide / no-show / cleared state fresh, in the same order as a cold build.
  schedule.forEach(s => {
    delete s.cleared; delete s.weeklyDefault; delete s.secondGuide; delete s.noShow; delete s.noShowGuide;
    // Match ALL feed rows for this slot+variant, INCLUDING a 0-person 'shift' placeholder
    // (a bare assigned slot carries its guide there) — exactly as buildScheduleFromFeed_
    // does: first row carrying a guide wins. Using bookingsForShift_ here would wrongly
    // drop a bare assignment, because it filters placeholder rows out.
    const rows = bookingsByKey[shiftKey_(s.dateKey, s.minutes, s.language)] || [];
    let g = '';
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const bSf = isSfExtSource_(r.source);
      const bPriv = !bSf && /privat/i.test(r.note || '');
      if (!!bSf === !!s.sfExt && !!bPriv === !!s.private && r.feedGuide) { g = r.feedGuide; break; }
    }
    s.assigned = g ? [g] : [];
    s.status = g ? 'OK' : 'Not assigned';
  });
  // PLAN A Stage 2b — BUILD IN any new BOOKING slot the snapshot lacks, instead of bailing
  // to a full cold rebuild. This MIRRORS buildScheduleFromFeed_ byte-for-byte (same shift
  // shape, same "first feed row carrying a guide wins" pick), and the new shifts are pushed
  // BEFORE the overlays below, so after the SAME overlays the result equals a cold assemble
  // for that slot. Only slots carrying a REAL booking are added (a cannot-miss booking); a
  // brand-new EMPTY offer slot (e.g. a Weekly_Schedule edit in the last few min) still waits
  // for the next snapshot rebuild — no booking, so no one is missed (unchanged behaviour).
  // ⚠ If you change the shift shape or guide-pick in buildScheduleFromFeed_, mirror it here.
  // KILL-SWITCH: Script Property PLANA_BUILDIN=OFF reverts to the proven pre-Stage-2b
  // behaviour — do NOT build a new slot in; instead bail to a full cold rebuild (return
  // false) the moment a booking slot the snapshot lacks is seen. Instant rollback with no
  // deploy: set the property, the very next load uses the safe path. Default ON.
  var buildIn = true;
  try { buildIn = String(PropertiesService.getScriptProperties().getProperty('PLANA_BUILDIN') || 'ON').toUpperCase() !== 'OFF'; } catch (e) {}
  var bailNew = false;
  const have = {};
  schedule.forEach(s => { have[shiftKey_(s.dateKey, s.minutes, s.language) + '|' + variantKey_(s.sfExt, s.private, s.privIndex)] = true; });
  const added = {};
  Object.keys(bookingsByKey).forEach(sk => {
    const parts = sk.split('|');
    const dateKey = parts[0], minutes = Number(parts[1]), langLower = parts[2] || '';
    if (!dateKey || !Number.isFinite(minutes) || dateKey < today || dateKey > maxKey || shiftIsOver_(dateKey, minutes)) return;
    const rows = bookingsByKey[sk] || [];
    if (!rows.some(r => (r.rowType || 'booking') !== 'shift')) return;   // only build-in a slot with a REAL booking
    const language = LANGUAGES.find(l => l.toLowerCase() === langLower) || (langLower.charAt(0).toUpperCase() + langLower.slice(1));
    const time = Math.floor(minutes / 60) + ':' + String(minutes % 60).padStart(2, '0');
    rows.forEach(r => {
      const isSf = isSfExtSource_(r.source);
      const isPriv = !isSf && /privat/i.test(r.note || '');
      const kk = sk + '|' + variantKey_(isSf, isPriv, 1);
      if (have[kk]) return;                                              // snapshot already has this variant
      if (!buildIn) { bailNew = true; return; }                          // kill-switch OFF: cold-rebuild instead of building in
      let sh = added[kk];
      if (!sh) {
        sh = added[kk] = { dateKey, minutes, time, timeLabel: to12h_(time), language,
          day: dayNameFromKey_(dateKey), dateText: prettyDate_(dateKey),
          private: isPriv, privIndex: 1, sfExt: isSf, tourName: isSf ? 'SF' : '3h', assigned: [], status: 'Not assigned' };
        schedule.push(sh);
      }
      if (r.feedGuide && !sh.assigned.length) { sh.assigned = [r.feedGuide]; sh.status = 'OK'; }
    });
  });
  // Kill-switch OFF and a new booking slot was seen -> let the caller cold-rebuild (cannot miss it).
  if (bailNew) return false;
  applyClearedOverlay_(schedule);
  applyWeeklyDefaults_(schedule);
  applySecondGuideOverlay_(schedule);
  applyNoShowOverlay_(schedule);
  enforceLanguageCapability_(schedule);   // SAFETY NET: never surface a guide on a language they can't run
  sortSchedule_(schedule);
  // New booking slots are BUILT IN above, so the fast path wins for a fresh booking — UNLESS the
  // PLANA_BUILDIN kill-switch is OFF, in which case we bailed to a cold rebuild above (safe path).
  // (An empty offer slot the snapshot still lacks is simply not shown until the next rebuild.)
  return true;
}

// KILL-SWITCH for the Plan A fast-path build-in (reapplySnapshotMutations_). Run EITHER of these
// from the Apps Script editor's Run menu — no deploy needed, effective on the very next load:
//   rollbackPlanAFastPath()  -> PLANA_BUILDIN=OFF: on a brand-new booking slot the portal reverts
//                               to the proven cold rebuild (slower by ~1 load, but byte-identical
//                               to the pre-Plan-A behaviour). Use if the fast path ever misbehaves.
//   restorePlanAFastPath()   -> PLANA_BUILDIN=ON (default): fast path active again.
function rollbackPlanAFastPath() {
  PropertiesService.getScriptProperties().setProperty('PLANA_BUILDIN', 'OFF');
  try { bumpCacheVersion_(); } catch (e) {}   // force the next load to re-assemble under the new flag
  return 'Plan A build-in OFF — portal cold-rebuilds on a new booking slot (safe path). Run restorePlanAFastPath() to re-enable.';
}
function restorePlanAFastPath() {
  PropertiesService.getScriptProperties().setProperty('PLANA_BUILDIN', 'ON');
  try { bumpCacheVersion_(); } catch (e) {}
  return 'Plan A build-in ON — fast path active.';
}

// --- Near-future Portal feed (pre-built shift structure) --------------------
// The portal's heavy per-load cost is ASSEMBLING the shift list (build from feed + expand
// recurring offers + overlays + sort), which CPU throttling can stretch to many seconds.
// So we pre-build the full-horizon shift STRUCTURE into a tab in the BookingSheet and the
// portal just READS it, slicing to the load's window. Built only from sheet data (Portal
// Feed + Weekly_Schedule + overlays) — it never reads Gmail, so it adds no poll cost. A
// ~5-min trigger keeps it current; a load right after a manager change falls back to a
// live windowed build until the next rebuild catches up.
var NFPF_TAB = 'near-future Portal feed';

function rebuildNearFuturePortalFeed_() {
  __RRX = {};                                  // fresh per-run memo (trigger context)
  // One-time: create the Ledger History tab so the manager can see it even before
  // the first check-in (it self-fills on check-ins). Flag-guarded so it opens the
  // ledger only until the tab exists, then it is just a cheap property read.
  try {
    const _p = PropertiesService.getScriptProperties();
    if (_p.getProperty('HISTORY_TAB_READY') !== '1') { historyTab_(ledgerSS_()); _p.setProperty('HISTORY_TAB_READY', '1'); }
  } catch (e) { /* best-effort */ }
  const feed = readPortalFeed_();              // SHEET read only — never Gmail
  if (!feed) return { ok: false, error: 'no Portal Feed to build from' };
  const ver = String(cacheVersion_());
  const schedule = assembleSchedule_(feed, PORTAL.UPCOMING_DAYS);   // full horizon

  // SAFETY NET (same-day coverage): an imminent tour (TODAY or TOMORROW) that has guests but no
  // valid guide — nobody manual, no weekly default, a default on vacation, or the only guide
  // dropped by the language guard — gets ONE management alarm, caught within ~5 min here instead
  // of only at the 19:00 nightly sweep. Fire-once per tour + re-arm; staging logs, never emails.
  // Wrapped so it can never break the feed rebuild (the nightly sweep is the backstop).
  try { const _t = todayKey_(); alertUnstaffedFromSchedule_(schedule, feed, [_t, addDaysKey_(_t, 1)]); } catch (e) { /* best-effort */ }

  const ss = bookingSS_();
  let sh = ss.getSheetByName(NFPF_TAB);
  if (!sh) sh = ss.insertSheet(NFPF_TAB);
  const rows = [['Date', 'Time', 'Language', 'Guide', 'Shift (JSON — do not edit)']];
  schedule.forEach(shift => {
    rows.push([shift.dateKey, shift.timeLabel || shift.time, shift.language,
      (shift.assigned || []).join(', '), JSON.stringify(shift)]);
  });
  const oldRows = sh.getLastRow();
  if (oldRows > 0) sh.getRange(1, 1, oldRows, Math.max(5, sh.getLastColumn())).clearContent();
  sh.getRange(1, 1, rows.length, 5).setValues(rows);
  try {
    PropertiesService.getScriptProperties().setProperty('NFPF_BUILT',
      JSON.stringify({ ver: ver, at: Date.now(), n: schedule.length }));
  } catch (e) { /* stamp best-effort */ }
  // Stage 1 (static read path): also publish the PII-FREE public read-model to GitHub so the
  // client can later read the schedule directly (reads off Apps Script). No-op and never throws
  // until the owner arms STATIC_FEED_PUBLISH=ON + a GH_TOKEN property.
  try { publishReadModelToGitHub_(portalPublicReadModel_(schedule, feed, todayKey_(), PORTAL.UPCOMING_DAYS)); } catch (e) {}
  // Stage 1 (private-file read-model): also write the FULL read-model to a private Drive JSON file
  // — the fast store the portal will read instead of the Sheets. Flag-gated READMODEL_FILE=ON; one
  // writer (this rebuild); never throws. Reuses the schedule/feed we just built (no extra reads).
  try { if (String(PropertiesService.getScriptProperties().getProperty('READMODEL_FILE') || '').toUpperCase() === 'ON') { buildReadModelFile_(schedule, feed); buildReadModelSmall_(); } } catch (e) {}
  return { ok: true, n: schedule.length, ver: ver };
}

// --- Private-file read-model (Stage 1) ------------------------------------------------------
// Build the WHOLE read-model (assembled schedule + the full feed with bookings/guests + ledger
// check-ins + the roster/avail inputs) and write it to ONE private Drive JSON file. A file read
// then replaces the portal's sheet reads + assemble + ledger read (benchmarked ~0.4s vs ~2.3s).
// The file is PRIVATE (only this account reads it), so it can hold guest names. ONE writer (the
// rebuild), so there is nothing to clobber — the Sheets stay the source of truth.
var READMODEL_FNAME = 'portal-readmodel.json';
var READMODEL_SMALL_FNAME = 'portal-readmodel-small.json';
var SMALL_WINDOW_DAYS = 5;   // the SMALL file covers the near-future load window (default 3 + buffer)

// Stage 2/3 — read the whole model back from a private file. Prefers the SMALL (near-future) file
// for a normal-width load — it is tiny (faster read) and rebuilt more often (fresher); falls back
// to the BIG (full-horizon) file for a wider "Load more". Returns null (→ Sheet path) when: the
// flag is off, no file, OR the file's version is older than the current global cacheVersion (a
// mutation happened since the build → never serve a stale assignment). Fail-open on any problem.
function readModelFromFile_(windowDays) {
  try {
    const props = PropertiesService.getScriptProperties();
    if (String(props.getProperty('READMODEL_READ') || '').toUpperCase() !== 'ON') return null;
    const mode = String(props.getProperty('READMODEL_MODE') || 'auto').toLowerCase();   // auto|big|small (benchmark control)
    if (mode !== 'big' && windowDays != null && windowDays <= SMALL_WINDOW_DAYS) {
      const sm = readOneReadModel_(props.getProperty('READMODEL_SMALL_ID'));
      if (sm) return sm;
    }
    if (mode === 'small') return null;   // small-only (clean benchmark) → no big fallback
    return readOneReadModel_(props.getProperty('READMODEL_FILE_ID'));
  } catch (e) { return null; }
}
function readOneReadModel_(id) {
  if (!id) return null;
  try {
    const m = JSON.parse(DriveApp.getFileById(id).getBlob().getDataAsString());
    if (!m || !Array.isArray(m.schedule) || !m.feed) return null;
    if (String(m.ver) !== String(cacheVersion_())) return null;                 // an assign/move since build → fresh path
    if (String(m.feedVer || '') !== String(feedCacheVersion_())) return null;   // a CHECK-IN since build → fresh path (never hide it)
    // Cross-project NEW-BOOKING guard: the booking system writes the feed's current signature to a
    // tiny stamp; if it differs from the one baked into this file, a booking landed/left since the
    // build → reject (never hide a booking). Missing stamp: reject only when REQUIRE_STAMP is ON
    // (production), so staging/benchmarks still work before the booking project writes the stamp.
    const stamp = readPortalFeedStamp_();
    if (stamp) { if (String(stamp.sig) !== String(m.feedSig || '')) return null; }
    else if (String(PropertiesService.getScriptProperties().getProperty('READMODEL_REQUIRE_STAMP') || '').toUpperCase() === 'ON') return null;
    return m;
  } catch (e) { return null; }
}

// action=rmset&file=on&read=on&build=1 — STAGING-ONLY (ENV-guarded): flip the READMODEL flags and
// optionally rebuild the file, so I can turn the file read path on/off for A/B testing.
// action=sharedstate — STAGING-ONLY (ENV-guarded). Toggle PORTAL_SHARED_STATE and, with
// &test=1, round-trip a probe key AND a real 2nd-guide overlay through the shared store,
// clearing the __RRX memo between write and read so we prove it persisted to the tab (not
// just the in-request cache). No token: it only touches a dummy future date + a probe key.
function sharedStateDiag_(p) {
  const props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('ENV') || '') !== 'staging') return { ok: false, error: 'staging only' };
  if (p && p.on) { const v = String(p.on).toUpperCase(); props.setProperty('PORTAL_SHARED_STATE', (v === 'ON' || v === '1' || v === 'TRUE') ? 'ON' : 'OFF'); }
  if (p && String(p.seed || '') === '1') { try { return seedPortalStateFromProps_(); } catch (e) { return { ok: false, error: String(e) }; } }
  const out = { ok: true, flag: props.getProperty('PORTAL_SHARED_STATE') || 'OFF', cacheVer: cacheVersion_(), feedVer: feedCacheVersion_() };
  if (p && String(p.test || '') === '1') {
    const probe = 'hello-' + Date.now();
    __RRX = {}; portalStateSet_('PORTAL_PROBE', probe);
    __RRX = {}; out.probeReadBack = portalStateGet_('PORTAL_PROBE'); out.probeOk = (out.probeReadBack === probe);
    const tkey = '2099-01-01|600|English|G';
    __RRX = {}; setExtraGuide_(tkey, 2, 'TestCoGuide');
    __RRX = {}; const sg = JSON.parse(portalStateGet_('PORTAL_SECOND_GUIDES') || '{}'); out.secondGuideReadBack = sg[tkey] || null; out.secondGuideOk = String(sg[tkey] || '') === 'TestCoGuide' || JSON.stringify(sg[tkey] || '') === JSON.stringify(['TestCoGuide']);
    __RRX = {}; setExtraGuide_(tkey, 2, '');   // cleanup the test overlay
    __RRX = {}; out.tabKeys = Object.keys(portalStateAll_());
    __RRX = {};
  }
  // &apply=1 — prove the overlays, once in the shared tab, actually APPLY to an assembled
  // schedule (the real read path): set each on a far-future synthetic shift (matches no real
  // tour), run the appliers, assert they took, then clean up. Zero auth, zero live impact.
  if (p && String(p.apply || '') === '1') {
    const mk = function (d) { return { dateKey: d, minutes: 600, language: 'English', sfExt: false, private: false, privIndex: 1, assigned: [] }; };
    const s1 = mk('2099-01-01'), k1 = shiftKeyFull_(s1);
    __RRX = {}; setExtraGuide_(k1, 2, 'ApplyCo');
    __RRX = {}; applySecondGuideOverlay_([s1]); out.secondGuideApplied = s1.secondGuide || null;
    const s2 = mk('2099-01-02'), k2 = shiftKeyFull_(s2);
    __RRX = {}; setClearedSlot_(k2, true);
    __RRX = {}; applyClearedOverlay_([s2]); out.clearedApplied = !!s2.cleared;
    const s3 = mk('2099-01-03'), k3 = shiftKeyFull_(s3);
    __RRX = {}; setNoShow_(k3, 'NoShowGuide');
    __RRX = {}; applyNoShowOverlay_([s3]); out.noShowApplied = !!s3.noShow; out.noShowGuide = s3.noShowGuide || null;
    __RRX = {}; setExtraGuide_(k1, 2, ''); setClearedSlot_(k2, false); setNoShow_(k3, '');   // cleanup
    __RRX = {};
    out.applyOk = (out.secondGuideApplied === 'ApplyCo' && out.clearedApplied === true && out.noShowApplied === true && out.noShowGuide === 'NoShowGuide');
  }
  if (p && String(p.dump || '') === '1') { __RRX = {}; out.tab = portalStateAll_(); }   // show the raw shared tab (staging)
  return out;
}

function rmSet_(p) {
  const props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('ENV') || '') !== 'staging') return { ok: false, error: 'staging only' };
  if (p && p.file) props.setProperty('READMODEL_FILE', String(p.file).toUpperCase() === 'ON' ? 'ON' : 'OFF');
  if (p && p.read) props.setProperty('READMODEL_READ', String(p.read).toUpperCase() === 'ON' ? 'ON' : 'OFF');
  let built = null, builtSmall = null;
  if (p && String(p.build || '') === '1') {
    try { built = buildReadModelFile_(); } catch (e) { built = { ok: false, error: String(e) }; }
    try { builtSmall = buildReadModelSmall_(); } catch (e) { builtSmall = { ok: false, error: String(e) }; }
  }
  return { ok: true, READMODEL_FILE: props.getProperty('READMODEL_FILE'), READMODEL_READ: props.getProperty('READMODEL_READ'), big: built, small: builtSmall };
}

// action=toursbench — STAGING-ONLY (ENV-guarded): run the REAL apiTours_ once reading the FILE and
// once reading the SHEETS, and return the timing phases + a parity check. Mints a manager token so
// no login is needed. Returns NO guest PII (only counts + phase ms).
function toursBench_(p) {
  const props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('ENV') || '') !== 'staging') return { ok: false, error: 'staging only' };
  const name = (p && p.guide) || 'Albert';
  const g = findGuideByName_(name);
  if (!g) return { ok: false, error: 'no such guide: ' + name };
  const token = makeToken_(name);
  const days = Number((p && p.days) || 3);
  const out = { ok: true, guide: name, manager: !!g.manager, days: days };
  const wasRead = props.getProperty('READMODEL_READ');
  // 1) WITH the file
  try {
    props.setProperty('READMODEL_READ', 'ON'); try { buildReadModelFile_(); } catch (e) {}
    const t = Date.now(); const r = apiTours_({ token: token, days: days });
    const T = r.timings || {};
    out.withFile = { ms: Date.now() - t, tours: (r.allTours && r.allTours.length) || (r.tours && r.tours.length) || 0,
      rmfile: T.rmfile, rmslice: T['rm.slice'], book: T.book, asmBuild: T['asm.build'],
      usedFile: (T.rmfile != null && T['rm.slice'] != null && T.book == null && T['asm.build'] == null) };
  } catch (e) { out.withFile = { error: String(e).slice(0, 150) }; }
  // 2) WITHOUT the file (force a cold assemble for a fair read-source comparison)
  try {
    props.setProperty('READMODEL_READ', 'OFF'); bumpCacheVersion_();
    const t = Date.now(); const r = apiTours_({ token: token, days: days });
    const T = r.timings || {};
    out.withoutFile = { ms: Date.now() - t, tours: (r.allTours && r.allTours.length) || (r.tours && r.tours.length) || 0,
      book: T.book, asmBuild: T['asm.build'] };
  } catch (e) { out.withoutFile = { error: String(e).slice(0, 150) }; }
  props.setProperty('READMODEL_READ', wasRead || 'ON'); try { buildReadModelFile_(); } catch (e) {}
  out.parity = !!(out.withFile && out.withoutFile && out.withFile.tours === out.withoutFile.tours);
  return out;
}

// action=loadtimes — STAGING-ONLY: time a real manager load in the four states Albert asked for.
// One execution (so the ~2s cold-context WAKE is excluded — these measure the READ WORK, the part
// the file changes). Returns ms + tour counts + a parity check.
function loadTimes_(p) {
  const props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('ENV') || '') !== 'staging') return { ok: false, error: 'staging only' };
  const token = makeToken_((p && p.guide) || 'Albert');
  const days = Number((p && p.days) || 3);
  const wasRead = props.getProperty('READMODEL_READ'), wasMode = props.getProperty('READMODEL_MODE');
  const timeIt = function () {
    const t = Date.now(); const r = apiTours_({ token: token, days: days }); const T = r.timings || {};
    return { ms: Date.now() - t, tours: (r.allTours && r.allTours.length) || (r.tours && r.tours.length) || 0,
      rmfile: T.rmfile, book: T.book, ledger: T.ledger, asmBuild: T['asm.build'] };
  };
  const out = { ok: true, days: days };
  const cold = function () { bumpCacheVersion_(); try { bumpFeedCacheVersion_(); } catch (e) {} };   // invalidate ALL caches incl. the whole-response cache, so the next load is real
  // 1) COLD cache, from SHEETS.
  props.setProperty('READMODEL_READ', 'OFF'); cold();
  out.coldSheets = timeIt();
  // 4) WARM cache, from SHEETS: load again immediately — caches (incl. whole-response) now warm.
  out.warmSheets = timeIt();
  // 2) COLD cache, BIG file: invalidate, rebuild the big file at the NEW version, read big only.
  props.setProperty('READMODEL_READ', 'ON'); props.setProperty('READMODEL_MODE', 'big');
  cold(); buildReadModelFile_();
  out.coldBig = timeIt();
  // 3) COLD cache, BIG + SMALL: invalidate, rebuild both at the new version, auto (prefers small).
  props.setProperty('READMODEL_MODE', 'auto');
  cold(); buildReadModelFile_(); buildReadModelSmall_();
  out.coldBigSmall = timeIt();
  // restore
  if (wasRead) props.setProperty('READMODEL_READ', wasRead); else props.deleteProperty('READMODEL_READ');
  if (wasMode) props.setProperty('READMODEL_MODE', wasMode); else props.deleteProperty('READMODEL_MODE');
  out.parity = (out.coldSheets.tours === out.coldBig.tours) && (out.coldBig.tours === out.coldBigSmall.tours) && (out.coldSheets.tours === out.warmSheets.tours);
  return out;
}

// --- Cross-project new-booking signal (the feed "stamp") ------------------------------------
// A tiny signature of WHICH bookings are in the feed (count + hash of sorted Booking IDs). The
// BOOKING project writes this to a small Drive file whenever it rebuilds the feed; the portal bakes
// the same signature into each read-model file. On read, if the booking system's latest signature
// differs from the file's, a booking landed/left since the build → reject the file (never hide a
// booking). Check-ins/assigns don't change the ID set, so they don't trip this (they have their own
// version guards). MUST match the booking project's portalFeedSig_ exactly.
var PORTAL_FEED_STAMP_FNAME = 'portal-feed-stamp.json';
function portalFeedSig_(feed) {
  const ids = [];
  Object.keys(feed || {}).forEach(function (k) {
    (feed[k] || []).forEach(function (r) { if (r && r.bookingId) ids.push(String(r.bookingId)); });
  });
  ids.sort();
  const h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, ids.join('|')));
  return ids.length + ':' + h;
}
// The booking system (a DIFFERENT Google account) writes the feed stamp; this portal (the B
// account on a split) must read the SAME file. A bare DriveApp.getFilesByName is scoped to the
// RUNNING account's Drive, so across accounts each side sees its own copy — the portal would
// never see a booking the other account stamped. Fix: resolve the stamp inside a SHARED-DRIVE
// folder named by the STAMP_FOLDER_ID Script Property (set the same id on both projects), so one
// file is shared by both accounts. Unset (single-account / legacy) → the old by-name behaviour,
// unchanged. Folder-scoped lookup also removes the stale-duplicate ambiguity (an old copy left in
// a My Drive root is ignored).
function portalStampFolder_() {
  try {
    const id = PropertiesService.getScriptProperties().getProperty('STAMP_FOLDER_ID');
    return id ? DriveApp.getFolderById(id) : null;
  } catch (e) { return null; }
}
function readPortalFeedStamp_() {
  try {
    const folder = portalStampFolder_();
    const it = folder ? folder.getFilesByName(PORTAL_FEED_STAMP_FNAME) : DriveApp.getFilesByName(PORTAL_FEED_STAMP_FNAME);
    if (!it.hasNext()) return null;
    return JSON.parse(it.next().getBlob().getDataAsString());
  } catch (e) { return null; }
}
function writePortalFeedStamp_(sig) {
  const body = JSON.stringify({ sig: sig, at: Date.now() });
  const folder = portalStampFolder_();
  const it = folder ? folder.getFilesByName(PORTAL_FEED_STAMP_FNAME) : DriveApp.getFilesByName(PORTAL_FEED_STAMP_FNAME);
  if (it.hasNext()) { it.next().setContent(body); }
  else if (folder) { folder.createFile(PORTAL_FEED_STAMP_FNAME, body, 'application/json'); }
  else { DriveApp.createFile(PORTAL_FEED_STAMP_FNAME, body, 'application/json'); }
}

// Parameterised writer: builds the model for `horizonDays` from `schedule`+`feed` and writes it to
// the named Drive file. The feed is already windowed by the caller for the small file.
function writeReadModel_(schedule, feed, horizonDays, fname, propKey, metaKey, sigFeed) {
  const mg = managerGuidesByLanguage_();
  // Ledger check-ins (the same backstop apiTours_ uses), keyed "shiftKey|bookingId".
  let checkins = {};
  try {
    const names = {};
    Object.keys(mg.byLang || {}).forEach(function (l) { (mg.byLang[l] || []).forEach(function (n) { names[n] = 1; }); });
    const list = Object.keys(names);
    if (list.length) checkins = (readLedgerForGuides_(list) || {}).checkins || {};
  } catch (e) { /* degrade to feed-only check-ins */ }
  const model = {
    ver: String(cacheVersion_()), feedVer: String(feedCacheVersion_()), feedSig: portalFeedSig_(sigFeed || feed), builtAt: Date.now(),
    builtAtText: Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm:ss'),
    horizonDays: horizonDays, schedule: schedule, feed: feed, checkins: checkins,
    guidesByLanguage: mg.byLang || {}, guideTourTypes: mg.tourTypes || {},
    availSlots: availBySlot_(), guideVacations: mg.vacations || {}
  };
  const json = JSON.stringify(model);
  const it = DriveApp.getFilesByName(fname);
  let f = it.hasNext() ? it.next() : null;
  if (f) f.setContent(json); else f = DriveApp.createFile(fname, json, 'application/json');
  const props = PropertiesService.getScriptProperties();
  props.setProperty(propKey, f.getId());
  if (metaKey) props.setProperty(metaKey, JSON.stringify({ ver: model.ver, builtAt: model.builtAt, bytes: json.length, shifts: schedule.length }));
  return { ok: true, fileId: f.getId(), bytes: json.length, shifts: schedule.length, checkins: Object.keys(checkins).length };
}

// action=setstampfolder&id=<folderId> — STAGING-ONLY: set (or clear, if id omitted) the shared-drive
// folder the feed stamp lives in, so I can configure the cross-account stamp without editor access.
function setStampFolder_(p) {
  const props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('ENV') || '') !== 'staging') return { ok: false, error: 'staging only' };
  const id = p && p.id ? String(p.id) : '';
  if (id) props.setProperty('STAMP_FOLDER_ID', id); else props.deleteProperty('STAMP_FOLDER_ID');
  return { ok: true, STAMP_FOLDER_ID: props.getProperty('STAMP_FOLDER_ID') || '(unset)' };
}

// action=stampread — STAGING-ONLY: report the stamp THIS account currently reads (proves a stamp
// written by the OTHER account, in the shared folder, is visible here).
function stampRead_(p) {
  const props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('ENV') || '') !== 'staging') return { ok: false, error: 'staging only' };
  return { ok: true, folder: props.getProperty('STAMP_FOLDER_ID') || '(unset)', stamp: readPortalFeedStamp_() };
}

// ONE-TAP PRODUCTION-SPLIT SETUP. Run ONCE from the Run menu on the standalone PRODUCTION script
// (owned/published by the inforootsandroads "B" account). It points the script at the LIVE sheets,
// arms the read-model, and builds it once so a verify load works. It deliberately does NOT install
// the recurring rebuild trigger or set the shared stamp folder — those are done at cutover (so we
// never double-write the live feed before guides are switched over).
//
// SAFE BY DESIGN: READMODEL_REQUIRE_STAMP=ON means that until the shared STAMP_FOLDER_ID is set,
// the portal can't confirm freshness across accounts, so it serves the FRESH Sheet path (correct,
// a bit slower) — it NEVER serves a stale read-model. The 2 s speed-up switches on only once the
// shared stamp folder is wired at cutover. The read-model build also doubles as a LIVE-ACCESS TEST:
// if this account can't open the live sheets, the build errors here and we know to share them.
function setupProductionSplit() {
  // Guard: never run on the container-bound LIVE Control (this is for the STANDALONE script only).
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active && active.getId() === '1A8RrqIoWw-HpxCLDRGVJLcflja8tSGEOgaXd-2sSkLs') {
      return { ok: false, error: 'Refusing: this is the live bound Control. Run this on the standalone production script instead.' };
    }
  } catch (e) { /* a standalone script has no active spreadsheet — expected */ }
  const props = PropertiesService.getScriptProperties();
  // LIVE data ids (this standalone is NOT container-bound, so CONTROL_ID must be set explicitly).
  props.setProperty('CONTROL_ID', '1A8RrqIoWw-HpxCLDRGVJLcflja8tSGEOgaXd-2sSkLs');
  props.setProperty('BOOKING_SHEET_ID', '1rGCfe138BeRXrcyvx6H-9y7IGg-BTCi_-N1-AEM0BCw');
  props.setProperty('LEDGER_ID', '1D-iDzVDv1uvLZ8AI6WT8kc22ZzSpXmgqk_kQ-u8Mf40');
  props.setProperty('GUIDE_FILE_ID', '1ZkF0yDVE5Q7V2XUO5051ojJdTXtsvb8FA2sh15rqf-0');
  props.setProperty('SF_GUIDE_FILE_ID', '1XJXz3tR1aDupSbtsmWKqUd-W6Zepv-VJiAZfGw-649o');
  props.deleteProperty('ENV');                 // production: NOT a staging copy (no fail-closed guard)
  // Arm the read-model (fail-safe via REQUIRE_STAMP until the shared stamp folder is wired).
  props.setProperty('READMODEL_FILE', 'ON');
  props.setProperty('READMODEL_READ', 'ON');
  props.setProperty('READMODEL_MODE', 'auto');
  props.setProperty('READMODEL_REQUIRE_STAMP', 'ON');
  // Build the read-model once now — also the LIVE-ACCESS test.
  let built = null, small = null;
  try { built = buildReadModelFile_(); } catch (e) { built = { ok: false, error: String(e) }; }
  try { small = buildReadModelSmall_(); } catch (e) { small = { ok: false, error: String(e) }; }
  const liveAccessOk = !!(built && built.ok);
  return {
    ok: true,
    liveAccessOk: liveAccessOk,
    readModel: built,
    small: small,
    next: liveAccessOk
      ? 'Live access OK. Publish the web app (Deploy > New deployment > Web app) and send the /exec URL for health + load check.'
      : 'LIVE ACCESS FAILED — share the 5 live sheets (Control, BookingSheet, Ledger, Guide_3h, Guide_SF) with this account as Editor, then run again.'
  };
}

// --- F5 fast-path arming (production) -------------------------------------------------------
// The per-account read-model WRITER. Rebuilds ONLY this account's private read-model files (big +
// small) from the shared Portal Feed. It deliberately does NOT call rebuildNearFuturePortalFeed_,
// because that writes the shared "near-future Portal feed" tab — which must keep ONE writer (the
// backup lane's existing trigger); a second account writing it would clobber it. So each lane just
// keeps its OWN private file fresh. Never throws: a failed rebuild leaves the old file, and the
// three freshness guards in readOneReadModel_ will reject a stale file → the correct Sheet path.
function rebuildReadModelOnly_() {
  try { buildReadModelFile_(); } catch (e) { /* stale file is rejected, not served */ }
  try { buildReadModelSmall_(); } catch (e) { /* ditto */ }
  return { ok: true };
}

// ONE-TAP: arm the read-model FAST PATH on THIS portal lane. Run from the Run menu on BOTH the
// primary (info@ standalone) and the backup (bound Control). It (1) wires the shared stamp folder
// so this account can see the booking account's new-booking signal across the split, (2) makes sure
// the read-model flags are on, (3) installs the 5-min read-model-only rebuild trigger (one writer
// per lane), and (4) builds the files once so the very next load is fast. Pair it with armFeedStamp()
// on the booking project (same folder + first stamp write).
//
// SAFE BY DESIGN: READMODEL_REQUIRE_STAMP stays ON, so if anything here is incomplete (folder not
// shared, stamp not yet written, a build fails) the portal serves the FRESH Sheet path — it never
// serves stale data. Re-runnable.
function armReadModelFastPath() {
  const props = PropertiesService.getScriptProperties();
  // The private R&R Drive folder shared by BOTH accounts (owner rootsandroadstours@ + writer
  // inforootsandroads@). The booking account writes the feed stamp here; both portal lanes read it.
  const SHARED_STAMP_FOLDER_ID = '1j67tTXm_xvDoxPvfSa4r_7coHgT16Di8';
  props.setProperty('STAMP_FOLDER_ID', SHARED_STAMP_FOLDER_ID);
  // Make sure the read-model is armed (idempotent — setupProductionSplit already set these on primary).
  props.setProperty('READMODEL_FILE', 'ON');
  props.setProperty('READMODEL_READ', 'ON');
  props.setProperty('READMODEL_MODE', 'auto');
  props.setProperty('READMODEL_REQUIRE_STAMP', 'ON');
  // One read-model writer on this lane: a 5-min trigger on the files-only rebuild (de-dup first).
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'rebuildReadModelOnly_') { try { ScriptApp.deleteTrigger(t); } catch (e) {} }
  });
  ScriptApp.newTrigger('rebuildReadModelOnly_').timeBased().everyMinutes(5).create();
  // Build the files once now so the next load is already fast.
  let big = null, small = null;
  try { big = buildReadModelFile_(); } catch (e) { big = { ok: false, error: String(e) }; }
  try { small = buildReadModelSmall_(); } catch (e) { small = { ok: false, error: String(e) }; }
  // Can this account already SEE the booking account's stamp? (the cross-account proof)
  let stamp = null;
  try { stamp = readPortalFeedStamp_(); } catch (e) { stamp = null; }
  return {
    ok: !!(big && big.ok),
    STAMP_FOLDER_ID: SHARED_STAMP_FOLDER_ID,
    readModelBuilt: big,
    smallBuilt: small,
    stampVisible: !!stamp,
    stamp: stamp,
    next: stamp
      ? 'Fast path armed and the booking stamp is visible here → the next load uses the file.'
      : 'Armed. Stamp not visible yet — run armFeedStamp() on the booking project. Until then this lane stays on the correct (slower) Sheet path, never stale.'
  };
}

// ONE-TAP REVERT: turn the read-model fast path OFF on THIS lane and go back to the authoritative
// Sheet path for every load. Run on BOTH portal lanes. Stops reading the file (no wasted read, no
// chance a shared/clobbered file serves a stale view), stops building it, and removes the 5-min
// rebuild trigger (no extra load on the serialized runtime). Safe + re-runnable. Use this until the
// read-model is redesigned to be per-account (own file per lane) with a live-updating feed stamp.
function disableReadModelFastPath() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('READMODEL_READ', 'OFF');   // every load reads the live Sheets (single source of truth)
  props.setProperty('READMODEL_FILE', 'OFF');   // stop building the file
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'rebuildReadModelOnly_') { try { ScriptApp.deleteTrigger(t); removed++; } catch (e) {} }
  });
  return { ok: true, READMODEL_READ: 'OFF', READMODEL_FILE: 'OFF', rebuildTriggersRemoved: removed,
    note: 'Fast path OFF on this lane. Every load now uses the live Sheets.' };
}

// action=stamptest — STAGING-ONLY: prove the new-booking stamp guard works. Builds the file, then
// checks it is USED with a matching stamp and REJECTED with a changed stamp (a simulated new
// booking), then restores the match. No PII.
function stampTest_(p) {
  const props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('ENV') || '') !== 'staging') return { ok: false, error: 'staging only' };
  props.setProperty('READMODEL_READ', 'ON');
  buildReadModelFile_(); buildReadModelSmall_();
  const bigId = props.getProperty('READMODEL_FILE_ID');
  const sig = portalFeedSig_(readPortalFeed_());
  const out = { ok: true, feedSig: sig };
  writePortalFeedStamp_(sig);                 out.matchingStamp_fileUsed = !!readOneReadModel_(bigId);   // expect true
  writePortalFeedStamp_(sig + '-NEWBOOKING'); out.changedStamp_fileUsed = !!readOneReadModel_(bigId);    // expect false
  writePortalFeedStamp_(sig);                 out.restoredStamp_fileUsed = !!readOneReadModel_(bigId);   // expect true
  out.pass = (out.matchingStamp_fileUsed === true && out.changedStamp_fileUsed === false && out.restoredStamp_fileUsed === true);
  return out;
}

// BIG file: the full-horizon model (rebuilt every ~5 min; used for "Load more").
function buildReadModelFile_(schedule, feed) {
  if (!feed) feed = readPortalFeed_();
  if (!feed) return { ok: false, error: 'no Portal Feed' };
  if (!schedule) schedule = assembleSchedule_(feed, PORTAL.UPCOMING_DAYS);
  return writeReadModel_(schedule, feed, PORTAL.UPCOMING_DAYS, READMODEL_FNAME, 'READMODEL_FILE_ID', 'READMODEL_META');
}

// SMALL file: just the near-future window (default load), with the feed windowed to match, so it
// stays tiny (faster read) and can be rebuilt FREQUENTLY (freshness) without much cost.
function buildReadModelSmall_() {
  const feed = readPortalFeed_();
  if (!feed) return { ok: false, error: 'no Portal Feed' };
  const sched = assembleSchedule_(feed, SMALL_WINDOW_DAYS);
  const maxKey = addDaysKey_(todayKey_(), SMALL_WINDOW_DAYS);
  const small = {};
  Object.keys(feed).forEach(function (k) { if (String(k).split('|')[0] <= maxKey) small[k] = feed[k]; });
  // Store the windowed feed (tiny), but sign the FULL feed so the stamp comparison matches the big file.
  return writeReadModel_(sched, small, SMALL_WINDOW_DAYS, READMODEL_SMALL_FNAME, 'READMODEL_SMALL_ID', 'READMODEL_SMALL_META', feed);
}

// action=readmodelcheck — DIAGNOSTIC: read the file back and summarise it WITHOUT guest PII
// (counts + one sample shift's structure + the read time), to confirm Stage 1 wrote a usable file.
function readModelCheck_() {
  try {
    const id = PropertiesService.getScriptProperties().getProperty('READMODEL_FILE_ID');
    if (!id) return { ok: false, error: 'no READMODEL_FILE_ID — build it first (action=buildreadmodel)' };
    const t = Date.now();
    const m = JSON.parse(DriveApp.getFileById(id).getBlob().getDataAsString());
    const readMs = Date.now() - t;
    let sample = null;
    (m.schedule || []).some(function (s) {
      const rows = (m.feed[shiftKey_(s.dateKey, s.minutes, s.language)] || []);
      const real = rows.filter(function (r) { return (r.rowType || 'booking') !== 'shift'; });
      if (real.length) { sample = { date: s.dateKey, time: s.time, lang: s.language, guide: (s.assigned || [])[0] || '', bookings: real.length, ppl: real.reduce(function (a, b) { return a + Number(b.guests || 0); }, 0) }; return true; }
      return false;
    });
    return { ok: true, readMs: readMs, shifts: (m.schedule || []).length, feedKeys: Object.keys(m.feed || {}).length,
             checkins: Object.keys(m.checkins || {}).length, roster: Object.keys(m.guidesByLanguage || {}),
             builtAt: m.builtAtText, bytes: JSON.stringify(m).length, sample: sample };
  } catch (e) { return { ok: false, error: String(e).slice(0, 200) }; }
}

// Read the pre-built tab -> { schedule, ver } (the version it was built at), or null when
// absent/empty/unreadable. Fail-open: any problem returns null, and the caller builds live.
function readNearFuturePortalFeed_() {
  try {
    const sh = bookingSS_().getSheetByName(NFPF_TAB);
    if (!sh || sh.getLastRow() < 2) return null;
    const jsons = sh.getRange(2, 5, sh.getLastRow() - 1, 1).getValues();   // col E = Shift JSON
    const schedule = [];
    jsons.forEach(r => { try { const o = JSON.parse(r[0]); if (o && o.dateKey) schedule.push(o); } catch (e) { /* skip a bad row */ } });
    if (!schedule.length) return null;
    let meta = null;
    try { meta = JSON.parse(PropertiesService.getScriptProperties().getProperty('NFPF_BUILT') || 'null'); } catch (e) {}
    return { schedule: schedule, ver: meta ? String(meta.ver) : null };
  } catch (e) { return null; }
}

// --- STATIC READ PATH (Stage 1: publisher only) --------------------------------------------
// The ~5-min rebuild ALSO publishes a world-readable, guest-PII-FREE read-model of the schedule
// to a GitHub branch, which the client will later fetch DIRECTLY (reads never run Apps Script).
// HARD RULE: this blob is public, so it carries NO guest name / phone / note — only the grid the
// portal draws (times, languages, guides, head-counts, status, flags). Guest detail stays behind
// Apps Script, fetched per card on demand. Everything here is flag-gated and never throws, so it
// ships dark until the owner arms it. See STATIC_READ_PATH_PLAN.md.

// Build the PII-free read-model from the SAME inputs the manager grid uses (so the counts match
// the portal exactly) MINUS the per-guest `bookings` array — the only PII source. Returns counts
// only: bookedGuests / bookedChildren / checkedGuests / booked (how many bookings), never who.
function portalPublicReadModel_(schedule, bookingsByKey, today, horizonDays) {
  const maxKey = addDaysKey_(today, horizonDays);
  const overloaded = overloadedShiftKeys_(schedule, bookingsByKey);
  const tours = schedule
    .filter(s => s.dateKey >= today && s.dateKey <= maxKey && !shiftIsOver_(s.dateKey, s.minutes))
    .map(shift => {
      const key = shiftKey_(shift.dateKey, shift.minutes, shift.language);
      const rows = bookingsForShift_(bookingsByKey, shift);
      const real = rows.filter(r => (r.rowType || 'booking') !== 'shift');   // drop bare placeholder rows
      const bGuests = real.reduce((s, b) => s + Number(b.guests || 0), 0);
      const bChildren = real.reduce((s, b) => s + Number(b.children || 0), 0);
      const checkedGuests = real.reduce((s, b) => s + (b.feedCheckedIn != null ? Number(b.feedCheckedIn) : 0), 0);
      const fullCount = shift.private ? 0 : (Number(overloaded[shiftKeyFull_(shift)]) || 0);
      const full = fullCount >= PORTAL.TOUR_FULL_THRESHOLD;
      const guidesWanted = full ? guidesWantedFor_(fullCount) : 1;   // 20->2, 40->3, 60->4
      return {
        id: key + '|' + variantKey_(shift.sfExt, shift.private, shift.privIndex),
        dateKey: shift.dateKey, dateText: shift.dateText, day: shift.day,
        time: shift.time, timeLabel: shift.timeLabel, language: shift.language,
        privIndex: shift.privIndex || 1,
        assigned: shift.assigned || [], guide: (shift.assigned || [])[0] || '',
        status: shift.status, isPrivate: !!shift.private,
        sfExt: !!shift.sfExt, tourName: shift.tourName || (shift.sfExt ? 'SF' : '3h'),
        bookedGuests: bGuests, bookedChildren: bChildren, checkedGuests: checkedGuests,
        booked: real.length,
        full: full, needsSecondGuide: full && (shift.assigned || []).length < 2,
        needsMoreGuides: full && (shift.assigned || []).length < guidesWanted,
        guidesWanted: guidesWanted,
        secondGuide: shift.secondGuide || '', extraGuides: shift.extraGuides || [],
        noShow: !!shift.noShow, noShowGuide: shift.noShowGuide || ''
      };
    });
  return { v: 1, builtAt: Date.now(),
           builtAtText: Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm:ss'),
           horizonDays: horizonDays, tours: tours };
}

// Publish the model to GitHub via the Contents API, on a dedicated branch (default portal-feed),
// so main's history stays clean. Change-detected (an identical schedule is NOT re-committed, so
// a quiet 5-min cycle costs nothing), flag-gated by STATIC_FEED_PUBLISH + GH_TOKEN, never throws.
// Config via Script Properties: GH_TOKEN (fine-grained PAT, contents:write), GH_REPO, GH_BRANCH,
// GH_PATH. The client (Stage 2) will read raw.githubusercontent.com/<repo>/<branch>/<path>.
function publishReadModelToGitHub_(model) {
  const props = PropertiesService.getScriptProperties();
  try {
    if (String(props.getProperty('STATIC_FEED_PUBLISH') || '').toUpperCase() !== 'ON') return { ok: false, skipped: 'flag off' };
    const token = props.getProperty('GH_TOKEN');
    if (!token) return { ok: false, skipped: 'no GH_TOKEN' };
    const repo   = props.getProperty('GH_REPO')   || 'aherrerop/Roots-and-Roads-Webpage';
    const branch = props.getProperty('GH_BRANCH') || 'portal-feed';
    const path   = props.getProperty('GH_PATH')   || 'feed.json';
    // Change-detection on the TOURS only (ignore the timestamp) — skip an identical blob.
    const sig = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(model.tours)));
    if (props.getProperty('STATIC_FEED_SIG') === sig) return { ok: true, skipped: 'unchanged' };
    const api = 'https://api.github.com/repos/' + repo + '/contents/' + path;
    const headers = { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' };
    const content = Utilities.base64Encode(JSON.stringify(model), Utilities.Charset.UTF_8);
    const putOnce = function (sha) {
      return UrlFetchApp.fetch(api, { method: 'put', contentType: 'application/json', muteHttpExceptions: true, headers: headers,
        payload: JSON.stringify({ message: 'portal feed ' + model.builtAtText, content: content, branch: branch, sha: sha || undefined }) });
    };
    let resp = putOnce(props.getProperty('STATIC_FEED_SHA') || null);
    let code = resp.getResponseCode();
    // A stale/missing sha returns 409/422 — fetch the current one and retry once.
    if (code === 409 || code === 422) {
      const get = UrlFetchApp.fetch(api + '?ref=' + encodeURIComponent(branch), { method: 'get', muteHttpExceptions: true, headers: headers });
      if (get.getResponseCode() === 200) { resp = putOnce(JSON.parse(get.getContentText()).sha); code = resp.getResponseCode(); }
    }
    if (code >= 200 && code < 300) {
      try { props.setProperty('STATIC_FEED_SHA', JSON.parse(resp.getContentText()).content.sha); } catch (e) {}
      props.setProperty('STATIC_FEED_SIG', sig);
      return { ok: true, code: code };
    }
    return { ok: false, code: code, body: String(resp.getContentText() || '').slice(0, 180) };
  } catch (e) { return { ok: false, error: String(e).slice(0, 180) }; }
}

// Manual one-shot for the editor: build + publish the read-model right now (ignores the 5-min
// trigger). Returns the publish result so the owner can see it worked. Still flag/token-gated.
function publishPortalFeedNow() {
  const feed = readPortalFeed_();
  if (!feed) return { ok: false, error: 'no Portal Feed to build from' };
  const schedule = assembleSchedule_(feed, PORTAL.UPCOMING_DAYS);
  return publishReadModelToGitHub_(portalPublicReadModel_(schedule, feed, todayKey_(), PORTAL.UPCOMING_DAYS));
}

// Install the ~5-min rebuild trigger (run once from the editor). Safe to re-run.
function installNearFutureFeedTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'rebuildNearFuturePortalFeed_') { try { ScriptApp.deleteTrigger(t); } catch (e) {} }
  });
  ScriptApp.newTrigger('rebuildNearFuturePortalFeed_').timeBased().everyMinutes(5).create();
  rebuildNearFuturePortalFeed_();              // build it now so the portal reads it immediately
  return 'near-future Portal feed trigger installed (every 5 min) + built once.';
}

// Like buildScheduleFromFeed_, but for the PAST window the manager History view shows:
// dateKey in [loKey, hiKeyExclusive) — the last HISTORY_DAYS days, up to but not including
// today. Unlike the live build it does NOT drop shifts whose time has passed (every
// history tour is, by definition, over). The guide comes from the snapshot's feedGuide; a
// Completed-Log backfill row with no guide leaves the shift unassigned.
function buildHistoryFromFeed_(feedIndex, loKey, hiKeyExclusive) {
  const byKey = {};
  Object.keys(feedIndex || {}).forEach(sk => {
    const parts = sk.split('|');
    const dateKey = parts[0];
    const minutes = Number(parts[1]);
    const langLower = parts[2] || '';
    if (!dateKey || !Number.isFinite(minutes)) return;
    if (dateKey < loKey || dateKey >= hiKeyExclusive) return;      // past window only
    const language = LANGUAGES.find(l => l.toLowerCase() === langLower) ||
                     (langLower.charAt(0).toUpperCase() + langLower.slice(1));
    const time = Math.floor(minutes / 60) + ':' + String(minutes % 60).padStart(2, '0');
    (feedIndex[sk] || []).forEach(r => {
      if ((r.rowType || 'booking') === 'shift') return;            // placeholders aren't reviewable
      const isSf = isSfExtSource_(r.source);
      const isPriv = !isSf && /privat/i.test(r.note || '');
      const kk = sk + '|' + variantKey_(isSf, isPriv, 1);
      let sh = byKey[kk];
      if (!sh) {
        sh = byKey[kk] = {
          dateKey, minutes, time, timeLabel: to12h_(time),
          language, day: dayNameFromKey_(dateKey), dateText: prettyDate_(dateKey),
          private: isPriv, privIndex: 1, sfExt: isSf, tourName: isSf ? 'SF' : '3h',
          assigned: [], status: 'Not assigned'
        };
      }
      if (r.feedGuide) { addGuideToSet_(sh.assigned, r.feedGuide); sh.status = 'OK'; }   // UNION every guide the snapshot rows carry (a split tour had 2+)
    });
  });
  return Object.keys(byKey).map(k => byKey[k]);
}


/******************************************************
 * 6. LEDGER  (Guide_Ledger_v1: one tab per guide + Rates)
 ******************************************************/

const LEDGER_HEADERS = [
  'Date', 'Day', 'Time', 'Language', 'Booking', 'Phone', 'Source',
  'Guests', 'Children', 'Checked-in', 'We owe guide (€)', 'Guide owes us (€)', 'R&R makes (€)', 'Type', 'Booking ID', 'Updated', 'Note'
];
const LEDGER_BOOKINGID_COL = 14;   // 0-based index of 'Booking ID' (used when re-reading)
const LEDGER_CHECKEDIN_COL = 9;    // 0-based index of 'Checked-in'
const LEDGER_SOURCE_COL = 6;       // 0-based index of 'Source'
const LEDGER_UPDATED_COL = 15;     // 0-based index of 'Updated' (no longer the last column)
const LEDGER_NOTE_COL = 16;        // 0-based index of 'Note' — the per-booking management note

// One-time migration: insert the Children column into any guide tab still on the old
// 15-column layout. Run via setupLedger; idempotent — already-migrated tabs are skipped.
function migrateLedgerChildrenColumn_() {
  const ss = ledgerSS_();
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (name === 'Rates' || name === 'Unassigned' || /no-shows|check-ins/i.test(name)) return;
    const lastCol = sh.getLastColumn();
    if (lastCol < 8) return;
    const header = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
    if (header[8] === 'Children') return;                 // already migrated
    if (header[7] !== 'Guests') return;                   // not a guide ledger tab
    sh.insertColumnAfter(8);                              // after 'Guests'
    sh.getRange(1, 9).setValue('Children');
    if (sh.getLastRow() >= 2) sh.getRange(2, 9, sh.getLastRow() - 1, 1).setValue(0);
  });
}

function ledgerSS_() {
  if (__RRX.ledgerSS) return __RRX.ledgerSS;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('LEDGER_ID');
  // Fail-closed: a staging copy must never point its ledger at the LIVE ledger. On a copy,
  // leave LEDGER_ID unset (a fresh ledger is created below) or set it to a COPY.
  if (id && isCopyEnv_() && id === LIVE_LEDGER_ID) {
    throw new Error('Non-production copy (ENV=staging): LEDGER_ID points at the LIVE ledger — refusing. Unset it (a copy ledger is created) or set a COPY.');
  }
  if (id) {
    try { return (__RRX.ledgerSS = SpreadsheetApp.openById(id)); } catch (e) { /* recreate below */ }
  }

  // Create it, move to the Guide Management folder, seed the Rates tab.
  const ss = SpreadsheetApp.create(PORTAL.LEDGER_NAME);
  props.setProperty('LEDGER_ID', ss.getId());
  try {
    const file = DriveApp.getFileById(ss.getId());
    const folder = DriveApp.getFolderById(PORTAL.LEDGER_FOLDER_ID);
    folder.addFile(file);
    DriveApp.getRootFolder().removeFile(file);
  } catch (e) { /* leave in My Drive if folder move fails */ }

  seedRatesTab_(ss);
  return (__RRX.ledgerSS = ss);
}

function seedRatesTab_(ss) {
  let sh = ss.getSheetByName('Rates') || ss.insertSheet('Rates', 0);
  sh.clear();
  const rows = [
    ['Setting', 'Value'],
    ['Paid tour — we owe guide (€ per checked-in person)', PORTAL.DEFAULT_PAID_RATE],
    ['Free tour — guide owes us (€ per checked-in person)', PORTAL.DEFAULT_FREE_RATE],
    ['Private tour — we owe guide (flat € per tour)', PORTAL.DEFAULT_PRIVATE_PAY],
    ['SF exterior (GetYourGuide) — we owe guide (€ per checked-in person)', PORTAL.DEFAULT_SF_EXT_PAY],
    ['SF exterior (Viator) — we owe guide (€ per checked-in person)', PORTAL.DEFAULT_SF_EXT_PAY]
  ];
  // One editable commission per free-tour platform (€ per checked-in person).
  Object.keys(PORTAL.DEFAULT_FREE_COMMISSIONS).forEach(k => {
    const label = k === '' ? 'other' : k;
    rows.push(['Free tour commission — ' + label + ' (€ per checked-in person)',
               PORTAL.DEFAULT_FREE_COMMISSIONS[k]]);
  });
  rows.push(['Paid sources (comma separated)', PORTAL.PAID_SOURCES.join(', ')]);
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  sh.getRange(1, 1, 1, 2).setFontWeight('bold');
  sh.setColumnWidth(1, 360); sh.setColumnWidth(2, 160);
  // Remove the default empty "Sheet1" if present.
  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && ss.getSheets().length > 1) ss.deleteSheet(s1);
}


/******************************************************
 * 6b. LEDGER BACKUPS  ("time machine": dated copies you can restore from)
 *
 * The ledger holds the money + check-in history — the ONE store that cannot be
 * rebuilt from Gmail (recoverMissingBookings rebuilds bookings, not the ledger).
 * So we keep dated COPIES of the whole file in a "Ledger Backups" subfolder: a
 * corrupted or mis-edited ledger can be rolled back to any weekly/monthly point.
 * No emails; just Drive copies.
 *
 * SET UP: run  installLedgerBackupTriggers  ONCE from the editor.
 * SEE POINTS: run  listLedgerBackups  (logs name/date/id/link, newest first).
 * ROLL BACK: run  restoreLedgerFromBackup('<id from the list>')  — non-destructive.
 ******************************************************/

// Manual snapshot — run anytime from the editor. Returns the copy's URL.
function backupLedgerNow() { return snapshotLedger_('manual'); }

// Scheduled snapshots (installLedgerBackupTriggers). Never throw. Each backs up the ledger
// (with its own restore path) AND every other critical spreadsheet (Control, BookingSheet,
// the two availability files), so a lost/corrupted sheet always has a recent restore point.
function backupLedgerWeekly() {
  try { snapshotLedger_('weekly'); pruneLedgerBackups_('weekly', PORTAL.LEDGER_BACKUP_KEEP_WEEKLY); }
  catch (e) { console.log('backupLedgerWeekly error (swallowed): ' + e); }
  try { backupSystemSheets_('weekly', PORTAL.LEDGER_BACKUP_KEEP_WEEKLY); }
  catch (e) { console.log('backupSystemSheets_ weekly error (swallowed): ' + e); }
}
function backupLedgerMonthly() {
  try { snapshotLedger_('monthly'); pruneLedgerBackups_('monthly', PORTAL.LEDGER_BACKUP_KEEP_MONTHLY); }
  catch (e) { console.log('backupLedgerMonthly error (swallowed): ' + e); }
  try { backupSystemSheets_('monthly', PORTAL.LEDGER_BACKUP_KEEP_MONTHLY); }
  catch (e) { console.log('backupSystemSheets_ monthly error (swallowed): ' + e); }
}

// Manual: back up EVERYTHING now (ledger + every critical spreadsheet). Run from the editor
// before a risky change. Returns a short summary.
function backupEverythingNow() {
  let led = ''; try { led = snapshotLedger_('manual'); } catch (e) { led = 'ledger FAILED: ' + e; }
  let n = 0; try { n = backupSystemSheets_('manual', PORTAL.LEDGER_BACKUP_KEEP_WEEKLY); } catch (e) {}
  const msg = 'Backed up the ledger + ' + n + ' other critical sheet(s) into "' + PORTAL.LEDGER_BACKUP_FOLDER + '". Ledger copy: ' + led;
  console.log(msg);
  return msg;
}

// Copy the whole live ledger file into the Backups folder, dated + tagged.
function snapshotLedger_(tag) {
  const id = PropertiesService.getScriptProperties().getProperty('LEDGER_ID');
  if (!id) throw new Error('No LEDGER_ID yet — run setupLedger first.');
  const file = DriveApp.getFileById(id);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HHmm');
  const name = PORTAL.LEDGER_NAME + ' — backup — ' + tag + ' — ' + stamp;
  const copy = file.makeCopy(name, ledgerBackupFolder_());
  return copy.getUrl();
}

// The "Ledger Backups" subfolder inside the Guide Management folder (made once).
function ledgerBackupFolder_() {
  const parent = DriveApp.getFolderById(PORTAL.LEDGER_FOLDER_ID);
  const it = parent.getFoldersByName(PORTAL.LEDGER_BACKUP_FOLDER);
  return it.hasNext() ? it.next() : parent.createFolder(PORTAL.LEDGER_BACKUP_FOLDER);
}

// Keep only the newest `keep` backups of a given tag; trash the rest. (Drive trash is
// itself recoverable for ~30 days, so pruning is doubly safe.)
function pruneLedgerBackups_(tag, keep) {
  const marker = '— backup — ' + tag + ' —';
  const files = [];
  const it = ledgerBackupFolder_().getFiles();
  while (it.hasNext()) { const f = it.next(); if (f.getName().indexOf(marker) !== -1) files.push(f); }
  files.sort((a, b) => b.getDateCreated().getTime() - a.getDateCreated().getTime());
  files.slice(Math.max(0, Number(keep) || 0)).forEach(f => { try { f.setTrashed(true); } catch (e) {} });
}

// List restore points (newest first): logs date / id / name, and returns them.
function listLedgerBackups() {
  const out = [];
  const it = ledgerBackupFolder_().getFiles();
  while (it.hasNext()) { const f = it.next(); out.push({ id: f.getId(), name: f.getName(), created: f.getDateCreated(), url: f.getUrl() }); }
  out.sort((a, b) => b.created.getTime() - a.created.getTime());
  out.forEach(b => console.log(
    Utilities.formatDate(b.created, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') + '  ' + b.id + '  ' + b.name));
  return out;
}

// Every spreadsheet whose loss would hurt, backed up alongside the ledger. The ledger has
// its own snapshot+restore above; these are the config/data sheets that would be painful to
// rebuild from scratch. {id, label}; a bad id is skipped, never fatal.
function systemBackupTargets_() {
  const out = [];
  try { out.push({ id: control_().getId(), label: 'Control_v1' }); } catch (e) {}
  out.push({ id: bookingSheetId_(), label: 'BookingSheet' });
  try { const g = guideFileId_(); if (g) out.push({ id: g, label: 'Guide_3h_Availability' }); } catch (e) {}
  try { const sf = sfGuideFileId_(); if (sf) out.push({ id: sf, label: 'Guide_SF_Availability' }); } catch (e) {}
  return out;
}

// Copy each critical spreadsheet into the Backups folder, dated + tagged, then prune to the
// newest `keep`. Best-effort PER FILE so one failure never blocks the others. Reuses the
// ledger backup folder. Returns how many copies were made.
function backupSystemSheets_(tag, keep) {
  const folder = ledgerBackupFolder_();
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HHmm');
  const targets = systemBackupTargets_();
  let n = 0;
  targets.forEach(t => {
    try { DriveApp.getFileById(t.id).makeCopy(t.label + ' — backup — ' + tag + ' — ' + stamp, folder); n++; }
    catch (e) { console.log('backupSystemSheets_ ' + t.label + ': ' + e); }
  });
  targets.forEach(t => { try { pruneSystemBackups_(t.label, tag, keep); } catch (e) {} });
  return n;
}

// Keep only the newest `keep` backups of one sheet+tag; trash the rest. Matches files whose
// name STARTS with "<label> — backup — <tag> —", so it never touches another sheet's copies.
function pruneSystemBackups_(label, tag, keep) {
  const marker = label + ' — backup — ' + tag + ' —';
  const files = [];
  const it = ledgerBackupFolder_().getFiles();
  while (it.hasNext()) { const f = it.next(); if (f.getName().indexOf(marker) === 0) files.push(f); }
  files.sort((a, b) => b.getDateCreated().getTime() - a.getDateCreated().getTime());
  files.slice(Math.max(0, Number(keep) || 0)).forEach(f => { try { f.setTrashed(true); } catch (e) {} });
}

// Roll the live ledger back to a chosen backup — NON-DESTRUCTIVE. Makes a fresh working
// copy of the backup and repoints LEDGER_ID at it; the previously-live (possibly
// corrupted) ledger is left untouched in Drive so you can still inspect it. Get the id
// from listLedgerBackups(). Editor-only, manual.
function restoreLedgerFromBackup(backupId) {
  if (!backupId) throw new Error('Pass a backup file id from listLedgerBackups().');
  const backup = DriveApp.getFileById(backupId);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd_HHmm');
  const restored = backup.makeCopy(PORTAL.LEDGER_NAME + ' (restored ' + stamp + ')',
                                   DriveApp.getFolderById(PORTAL.LEDGER_FOLDER_ID));
  const props = PropertiesService.getScriptProperties();
  const prevId = props.getProperty('LEDGER_ID');
  props.setProperty('LEDGER_ID', restored.getId());
  const msg = 'Restored from backup. LIVE ledger is now: ' + restored.getUrl() +
              '  — the previous ledger (id ' + prevId + ') was left untouched in Drive.';
  console.log(msg);
  return msg;
}

// Install the backup schedule — run ONCE from the editor. Weekly (Sun ~03:00) + monthly
// (1st ~03:00, BEFORE the ~04:00 data-retention purge, so a monthly snapshot always
// captures the pre-purge history). Takes one snapshot right now.
function installLedgerBackupTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const f = t.getHandlerFunction();
    if (f === 'backupLedgerWeekly' || f === 'backupLedgerMonthly') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('backupLedgerWeekly').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(3).create();
  ScriptApp.newTrigger('backupLedgerMonthly').timeBased().onMonthDay(1).atHour(3).create();
  const url = snapshotLedger_('manual');
  return 'Ledger backups installed: weekly (Sun ~03:00) + monthly (1st ~03:00). First snapshot: ' + url;
}


// ---- Unstaffed-tour alert -------------------------------------------------
// Where the "a tour tomorrow has guests but no guide" alarm goes (same inbox as the
// weekly schedule email).
const UNSTAFFED_ALERT_TO = 'rootsandroadstours@gmail.com';
const UNSTAFFED_ALERT_PROP = 'UNSTAFFED_ALERT_SENT';       // { tourId: tourDateKey } already alerted

// Shared core for the unstaffed-tour alarm. For every shift in `schedule` whose day is in
// `dateKeys` that has GUESTS but NO guide — nobody manual, no weekly default, a default guide
// on vacation, OR the only guide dropped by the language guard (enforceLanguageCapability_ runs
// inside assembleSchedule_, so an empty `assigned` here is the TRUE "zero VALID guides" state,
// which is exactly how a hard language-lock conflict surfaces) — email management ONE
// subject-only alarm per tour. Fire-once per tour (remembered in a Script Property), and now it
// RE-ARMS: a tour that was alarmed and is since staffed drops out of the set, so if it later
// loses its guide again it alarms again (the old nightly-only version never re-armed). Past days
// are pruned so the set can't grow. On STAGING it logs instead of sending (a copy must never
// email real management) but still records the fire-once mark, so the behaviour is identical and
// testable. Never throws out of here — a mail hiccup must not break the caller (the 5-min rebuild).
function alertUnstaffedFromSchedule_(schedule, feed, dateKeys) {
  if (!Array.isArray(schedule) || !feed) return 0;
  const want = {}; (dateKeys || []).forEach(k => { if (k) want[k] = true; });
  if (!Object.keys(want).length) return 0;
  const today = todayKey_();
  const muted = (function () { try { return isCopyEnv_(); } catch (e) { return false; } })();

  // Already-alarmed set, pruned to drop anything before today so it can't grow forever.
  const props = PropertiesService.getScriptProperties();
  let sent = {}; try { sent = JSON.parse(props.getProperty(UNSTAFFED_ALERT_PROP) || '{}') || {}; } catch (e) { sent = {}; }
  Object.keys(sent).forEach(k => { if (String(sent[k]) < today) delete sent[k]; });

  let n = 0, dirty = false;
  schedule.forEach(s => {
    if (!want[s.dateKey]) return;
    if (shiftIsOver_(s.dateKey, s.minutes)) return;        // already started / over -> can't staff it now
    const id = s.dateKey + '|' + s.minutes + '|' + String(s.language || '').toLowerCase() + '|' +
               variantKey_(s.sfExt, s.private, s.privIndex);
    // RE-ARM: a now-staffed tour drops its fire-once mark, so a later un-staffing re-alarms.
    if (s.assigned && s.assigned.length) { if (sent[id]) { delete sent[id]; dirty = true; } return; }
    const bookings = bookingsForShift_(feed, s);
    const guests = bookings.reduce((t, b) => t + Number(b.guests || 0) + Number(b.children || 0), 0);
    if (guests <= 0) return;                               // no guests -> nothing to staff
    if (sent[id]) return;                                  // already alarmed this exact tour

    const time = s.timeLabel || to12h_(s.time);
    const subject = s.language + ', ' + time + ', ' + prettyDate_(s.dateKey) + ', ' + guests + ' guests without a guide';
    try {
      if (muted) Logger.log('[staging] unstaffed-tour alarm (not sent): ' + subject);
      else MailApp.sendEmail({ to: UNSTAFFED_ALERT_TO, subject: subject, body: '' });   // no body — just an alarm
      sent[id] = s.dateKey;                                // mark only after a successful send/log
      dirty = true; n++;
    } catch (e) { Logger.log('unstaffed-tour alarm send failed: ' + e + ' | ' + subject); }
  });

  if (dirty) { try { props.setProperty(UNSTAFFED_ALERT_PROP, JSON.stringify(sent)); } catch (e) { /* best-effort */ } }
  if (n) Logger.log('Unstaffed-tour alerts sent: ' + n);
  return n;
}

// Nightly alarm (runs ~19:00): the backstop sweep for TOMORROW's tours. The 5-min feed rebuild
// calls the same core for TODAY + TOMORROW, so an intraday (same-day) gap is caught within
// minutes; this nightly run guarantees tomorrow is covered even if a rebuild was skipped. For
// every tour with guests but no guide (nothing manual, no weekly default, a default on vacation,
// or the only guide dropped by the language guard) it emails management ONE subject-only alarm,
// fire-once per tour.
function alertUnstaffedToursTomorrow() {
  __RRX = {};                                              // fresh per-run memo (trigger context)
  const today = todayKey_();
  let feed; try { feed = readPortalFeed_(); } catch (e) { feed = null; }
  if (!feed) return 0;
  // Assemble the schedule exactly as the portal does (grid + weekly defaults + cleared /
  // second-guide / no-show overlays + the language guard), then alarm tomorrow's gaps.
  let schedule; try { schedule = assembleSchedule_(feed, 2); } catch (e) { return 0; }
  return alertUnstaffedFromSchedule_(schedule, feed, [addDaysKey_(today, 1)]);
}

// Install the nightly ~19:00 trigger for the unstaffed-tour alarm. Run ONCE from the editor.
function installUnstaffedAlertTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'alertUnstaffedToursTomorrow') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('alertUnstaffedToursTomorrow').timeBased().everyDays(1).atHour(19).create();
  return 'Unstaffed-tour alert installed: runs daily ~19:00 for the next day\'s tours.';
}


// Read the money rates from the Ledger's Rates tab, starting from the PORTAL defaults so a
// missing row still resolves. Returns { paid, free, privatePay, sfPay, freeCommissions,
// paidSources }. GYG and the SF sources are forced paid whenever their base platform is.
function readRates_() {
  const ss = ledgerSS_();
  const sh = ss.getSheetByName('Rates');
  let paid = PORTAL.DEFAULT_PAID_RATE, free = PORTAL.DEFAULT_FREE_RATE;
  let privatePay = PORTAL.DEFAULT_PRIVATE_PAY;
  let paidSources = PORTAL.PAID_SOURCES.slice();
  // Per-platform SF exterior guide pay (€/checked-in person). Start every SF
  // source at the default; a Rates row naming the platform overrides just that one.
  const sfPay = {};
  PORTAL.SF_EXT_SOURCES.forEach(s => { sfPay[s] = PORTAL.DEFAULT_SF_EXT_PAY; });
  // Start from the defaults so a platform without a Rates row still resolves.
  const freeCommissions = {};
  Object.keys(PORTAL.DEFAULT_FREE_COMMISSIONS).forEach(k => { freeCommissions[k] = PORTAL.DEFAULT_FREE_COMMISSIONS[k]; });
  if (sh && sh.getLastRow() >= 2) {
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    v.forEach(r => {
      const label = String(r[0] || '').toLowerCase();
      if (label.indexOf('free tour commission') === 0) {
        // "Free tour commission — guruwalk (€ …)" -> platform key "guruwalk".
        const m = label.match(/commission\s*[—\-:]\s*([^(]+)/);
        let key = m ? m[1].trim() : '';
        if (key === 'other') key = '';
        freeCommissions[key] = Number(r[1]) || 0;
      }
      else if (label.indexOf('paid tour') === 0) paid = Number(r[1]) || paid;
      else if (label.indexOf('free tour') === 0) free = Number(r[1]) || free;
      // Private flat pay: matches "Private tour — …" AND "Paid private — …"
      // (any label mentioning "private", never the paid/free/commission ones).
      else if (/priv/i.test(label)) privatePay = Number(r[1]) || privatePay;
      // SF exterior guide pay, per platform. Matches any SF-tour label — "SF
      // exterior", "Sagrada …", or a plain "… SF tour …". "(viator)" sets just
      // Viator-SF; "(getyourguide)/(gyg)" sets GYG-SF; no platform named sets
      // every SF source at once.
      else if (/exterior|sagrada|\bsf\b/i.test(label)) {
        const val = Number(r[1]);
        if (isFinite(val) && r[1] !== '' && r[1] != null) {
          if (/viator/i.test(label)) sfPay['Viator-SF'] = val;
          else if (/getyourguide|gyg/i.test(label)) sfPay['GYG-SF'] = val;
          else PORTAL.SF_EXT_SOURCES.forEach(s => { sfPay[s] = val; });
        }
      }
      else if (label.indexOf('paid sources') === 0 && r[1]) {
        paidSources = String(r[1]).split(',').map(s => s.trim()).filter(Boolean);
      }
    });
  }
  // "GYG" (our second GetYourGuide account) and the SF exterior products are paid
  // whenever their base platform is — even if the live Rates tab's paid-sources
  // list was written before those existed.
  if (paidSources.indexOf('GetYourGuide') !== -1) {
    if (paidSources.indexOf('GYG') === -1) paidSources = paidSources.concat('GYG');
    if (paidSources.indexOf('GYG-SF') === -1) paidSources = paidSources.concat('GYG-SF');
  }
  if (paidSources.indexOf('Viator') !== -1 && paidSources.indexOf('Viator-SF') === -1) {
    paidSources = paidSources.concat('Viator-SF');
  }
  PORTAL._paidSources = paidSources; // cache for isPaidSource_
  return { paid, free, privatePay, sfPay, freeCommissions, paidSources };
}

// One-off (run once from the Control editor): write the two Freetour.com platform
// commissions onto the Ledger's Rates tab — account #1 ("free tour") = 2.5 and account #2
// ("free-tour") = 3.5 €/checked-in person — updating each row in place or appending it if
// missing. The live Rates tab is the source of truth, so this makes the new commissions
// take effect. Idempotent; safe to re-run.
function setFreeTourCommissions() {
  const ss = ledgerSS_();
  let sh = ss.getSheetByName('Rates');
  if (!sh) { seedRatesTab_(ss); sh = ss.getSheetByName('Rates'); }
  const targets = { 'free tour': 2.5, 'free-tour': 3.5 };
  const last = sh.getLastRow();
  const rows = last >= 2 ? sh.getRange(2, 1, last - 1, 2).getValues() : [];
  const seen = {};
  rows.forEach((r, i) => {
    const l = String(r[0] || '').toLowerCase();
    if (l.indexOf('free tour commission') !== 0) return;
    const m = l.match(/commission\s*[—\-:]\s*([^(]+)/);
    const key = m ? m[1].trim() : '';
    if (Object.prototype.hasOwnProperty.call(targets, key)) {
      sh.getRange(i + 2, 2).setValue(targets[key]);
      seen[key] = true;
    }
  });
  Object.keys(targets).forEach(key => {
    if (!seen[key]) sh.appendRow(['Free tour commission — ' + key + ' (€ per checked-in person)', targets[key]]);
  });
  SpreadsheetApp.flush();
  return 'Free tour commissions set: #1 (free tour) = 2.5, #2 (free-tour) = 3.5.';
}

// Free-tour platform commission (€ per checked-in person) for a booking's source. Matches
// the Source against the Rates platform keys; falls back to the '' (other) commission.
function freeCommissionFor_(source, rates) {
  const s = String(source || '').toLowerCase();
  const map = (rates && rates.freeCommissions) || {};
  const keys = Object.keys(map).filter(k => k);   // named platforms
  const hit = keys.find(k => s.indexOf(k) !== -1);
  return Number((hit != null ? map[hit] : map['']) || 0);
}

// Get (or create, with its header row) a guide's ledger tab. The name is capped at 90
// chars to stay within the sheet-name limit.
function guideTab_(ss, name) {
  const safe = name.substring(0, 90);
  let sh = ss.getSheetByName(safe);
  if (!sh) {
    sh = ss.insertSheet(safe);
    sh.getRange(1, 1, 1, LEDGER_HEADERS.length).setValues([LEDGER_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// Read prior check-ins for a guide, keyed "shiftKey|bookingId" -> checkedIn.
function readGuideCheckins_(name) {
  const ss = ledgerSS_();
  const sh = ss.getSheetByName(name.substring(0, 90));
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;

  const v = sh.getRange(2, 1, sh.getLastRow() - 1, LEDGER_HEADERS.length).getValues();
  v.forEach(r => {
    const dateKey = toDateKey_(r[0]);
    const minutes = timeToMinutes_(normTime24_(r[2]));
    const language = String(r[3] || '').trim();
    const bookingId = String(r[LEDGER_BOOKINGID_COL] || '').trim();
    if (!dateKey || !bookingId) return;
    // { n: checked-in count, at: "HH:mm" when it was saved } — the time is the
    // Updated stamp, so the portal can show WHEN a guest was checked in.
    out[shiftKey_(dateKey, minutes, language) + '|' + bookingId] = {
      n: Number(r[LEDGER_CHECKEDIN_COL] || 0),
      at: hhmmFromStamp_(r[LEDGER_UPDATED_COL])
    };
  });
  return out;
}

// "2026-08-04 10:03" (or a Date) -> "10:03"; '' if no time is present.
function hhmmFromStamp_(v) {
  if (v instanceof Date && !isNaN(v)) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'HH:mm');
  }
  const m = String(v || '').match(/(\d{1,2}:\d{2})(?::\d{2})?\s*$/);
  return m ? m[1] : '';
}

// Read the ledger tabs of ONLY the named guides, returning both:
//   reservations: shiftKey -> [booking...]         (durable detail for done tours)
//   checkins:     shiftKey|bookingId -> { n, at }   (newest 'Updated' wins)
// A check-in lives in the tab of the guide the tour is ASSIGNED to, and only a tour
// today-or-earlier can have one — so apiTours_ passes just those few guide names instead
// of sweeping every tab on each poll. If two of the tour's guides both ticked people in,
// both tabs are passed, so a co-guide's check-in is still seen.
function readLedgerForGuides_(names) {
  const out = { reservations: {}, checkins: {} };
  const list = (names || []).filter(Boolean);
  if (!list.length) return out;
  let ss; try { ss = ledgerSS_(); } catch (e) { return out; }
  list.forEach(name => {
    const sh = ss.getSheetByName(String(name).substring(0, 90));
    if (!sh || sh.getLastRow() < 2) return;
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, LEDGER_HEADERS.length).getValues();
    v.forEach(r => {
      const dateKey = toDateKey_(r[0]);
      const minutes = timeToMinutes_(normTime24_(r[2]));
      const language = String(r[3] || '').trim();
      const bookingId = String(r[LEDGER_BOOKINGID_COL] || '').trim();
      if (!dateKey || !bookingId) return;
      const key = shiftKey_(dateKey, minutes, language);

      // Durable reservation detail (dedupe by booking id per shift).
      const arr = out.reservations[key] || (out.reservations[key] = []);
      if (!arr.some(b => b.bookingId === bookingId)) {
        arr.push({
          bookingId,
          name: String(r[4] || '').trim(),
          phone: String(r[5] || '').trim(),
          source: String(r[6] || '').trim(),
          guests: Number(r[7] || 0),
          children: Number(r[8] || 0),
          infants: 0, income: 0,
          note: /priv/i.test(String(r[13] || '')) ? 'Private' : '',
          manualNote: String(r[LEDGER_NOTE_COL] || ''),
          checkedIn: Number(r[LEDGER_CHECKEDIN_COL] || 0)
        });
      }

      // Check-in across ALL guides — newest 'Updated' wins if two tabs collide.
      const ckKey = key + '|' + bookingId;
      const updated = String(r[LEDGER_UPDATED_COL] || '');
      const prev = out.checkins[ckKey];
      if (!prev || updated >= prev._u) {
        out.checkins[ckKey] = { n: Number(r[LEDGER_CHECKEDIN_COL] || 0),
                                at: hhmmFromStamp_(r[LEDGER_UPDATED_COL]), _u: updated };
      }
    });
  });
  return out;
}

// ---- Month history (any month, not just the last couple of days) -----------
// The live ledger only holds the CURRENT month (the monthly archive clears it on the
// 1st and keeps a dated copy, "YYYY_MM_Guide_Ledger_v1", in the ledger folder). So a
// month view reads the live ledger for this month and the matching archived copy for
// a past one. These helpers resolve the file, list which months exist, and turn a
// ledger's per-guide tabs into the same feed shape the history cards already render.

// The first day of a month and the first day of the NEXT month, as "yyyy-MM-dd" keys
// (lo inclusive, hi exclusive). Pure string math — no Date/timezone — so it is exact
// at a month boundary. Null if ym isn't "yyyy-MM".
function monthBoundsKeys_(ym) {
  const m = String(ym || '').match(/^(\d{4})-(\d{2})$/);
  if (!m) return null;
  let y = Number(m[1]), mo = Number(m[2]) + 1;               // first day of the next month
  if (mo > 12) { mo = 1; y += 1; }
  return { lo: ym + '-01', hi: y + '-' + String(mo).padStart(2, '0') + '-01' };
}

// The ledger spreadsheet that holds a given month: the live one for the current month,
// else the archived "YYYY_MM_Guide_Ledger_v1" copy in the ledger folder. { ss, found }.
function ledgerFileForMonth_(ym, curYm) {
  if (ym === curYm) { try { return { ss: ledgerSS_(), found: true }; } catch (e) { return { ss: null, found: false }; } }
  const fname = String(ym).replace('-', '_') + '_' + PORTAL.LEDGER_NAME;     // e.g. 2026_10_Guide_Ledger_v1
  try {
    const it = DriveApp.getFolderById(PORTAL.LEDGER_FOLDER_ID).getFilesByName(fname);
    if (it.hasNext()) return { ss: SpreadsheetApp.openById(it.next().getId()), found: true };
  } catch (e) { /* fall through */ }
  return { ss: null, found: false };
}

// Every month a history is available for ("yyyy-MM"), newest first: the current month
// plus every archived ledger copy found in the folder. Drives the portal's month picker.
function listLedgerMonths_(curYm) {
  const months = {}; months[curYm] = true;
  try {
    const esc = PORTAL.LEDGER_NAME.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp('^(\\d{4})_(\\d{2})_' + esc + '$');
    const it = DriveApp.getFolderById(PORTAL.LEDGER_FOLDER_ID).getFiles();
    let guard = 0;
    while (it.hasNext() && guard++ < 500) {
      const mm = String(it.next().getName()).match(re);
      if (mm) months[mm[1] + '-' + mm[2]] = true;
    }
  } catch (e) { /* folder unreadable -> just the current month */ }
  return Object.keys(months).sort().reverse();
}

// A tab is a guide's ledger (not a system tab). Unlike isGuideLedgerTab_ this KEEPS
// Albert & Carlos — they run tours, so their rosters belong in history.
function isLedgerGuideTabForHistory_(sh) {
  const name = sh.getName();
  if (name === 'Rates' || name === 'Unassigned' || name === 'History') return false;
  if (/no-shows|check-ins/i.test(name)) return false;
  const cols = sh.getLastColumn();
  if (cols < LEDGER_BOOKINGID_COL + 1) return false;                         // need at least through Booking ID
  // Read only as many columns as the tab actually has — some guide tabs were trimmed
  // to 16 (no trailing "Note"), and reading past the last column throws.
  const head = sh.getRange(1, 1, 1, Math.min(cols, LEDGER_HEADERS.length)).getValues()[0].map(String);
  return head[0] === 'Date' && head[LEDGER_BOOKINGID_COL] === 'Booking ID';
}

// Turn a ledger's per-guide tabs into a history feed for a date window: one booking per
// ledger row, grouped by shift (date|time|language), carrying the check-in count and the
// guide (= the tab name). Returns { feed, checkins, guideByShift } — the same shape the
// live history path feeds to buildHistoryFromFeed_. `onlyGuideName` limits a guide to
// their own tab (a manager passes null to scan every guide).
function readLedgerMonthFeed_(ss, loKey, hiKeyExcl, onlyGuideName) {
  const feed = {}, checkins = {}, guideByShift = {}, guidesByShift = {};
  if (!ss) return { feed, checkins, guideByShift, guidesByShift };
  const only = onlyGuideName ? String(onlyGuideName).trim().toLowerCase() : null;

  ss.getSheets().forEach(sh => {
   try {
    if (!isLedgerGuideTabForHistory_(sh)) return;
    const guide = sh.getName();
    if (only && guide.trim().toLowerCase() !== only) return;
    if (sh.getLastRow() < 2) return;

    // Read only the columns the tab has (a trimmed 16-col tab has no "Note"); reading
    // past the last column throws, which would otherwise drop the WHOLE month.
    const width = Math.min(sh.getLastColumn(), LEDGER_HEADERS.length);
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues();
    v.forEach(r => {
      const dateKey = toDateKey_(r[0]);
      if (!dateKey || dateKey < loKey || dateKey >= hiKeyExcl) return;       // window only
      const minutes = timeToMinutes_(normTime24_(r[2]));
      const language = String(r[3] || '').trim();
      const bookingId = String(r[LEDGER_BOOKINGID_COL] || '').trim();
      if (!language || !bookingId) return;

      const key = shiftKey_(dateKey, minutes, language);
      guideByShift[key] = guide;                                             // last-wins (kept for back-compat)
      addGuideToSet_(guidesByShift[key] || (guidesByShift[key] = []), guide); // UNION: every guide who ran a slice of this shift
      if (/^NOSHOW\|/.test(bookingId)) return;                              // guide-pay row, not a guest

      const checked = Number(r[LEDGER_CHECKEDIN_COL] || 0);
      const entry = {
        name: String(r[4] || '').trim(), phone: String(r[5] || '').trim(),
        guests: Number(r[7] || 0), children: Number(r[8] || 0), infants: 0,
        source: String(r[LEDGER_SOURCE_COL] || '').trim(), income: Number(r[12] || 0),
        bookingId: bookingId, manualNote: '', note: String(r[LEDGER_NOTE_COL] || '').trim(),
        feedCheckedIn: checked > 0 ? checked : null,
        feedCheckedAt: hhmmFromStamp_(r[LEDGER_UPDATED_COL]),
        feedGuide: guide, rowType: 'booking'
      };
      const arr = feed[key] = feed[key] || [];
      const idx = arr.findIndex(x => x.bookingId === bookingId);
      if (idx === -1) arr.push(entry);
      else if (entry.feedCheckedIn != null && arr[idx].feedCheckedIn == null) arr[idx] = entry;   // prefer the checked-in copy
      if (checked > 0) checkins[key + '|' + bookingId] = { n: checked, at: entry.feedCheckedAt };
    });
   } catch (e) { /* one odd tab must never drop the rest of the month */ }
  });
  return { feed, checkins, guideByShift, guidesByShift };
}


// Full reservation detail from the BookingSheet's "Completed Log", keyed by shift. The
// Completed Log records EVERY completed booking with full detail (name, phone, adults,
// children, source, booking id) whether or not anyone checked in — so a done tour keeps
// showing its guests, and un-checked-in guests still appear (their check-in reads as 0).
// Deduped by booking id per shift.
function readCompletedLogReservations_() {
  const out = {};
  let sh; try { sh = bookingSS_().getSheetByName('Completed Log'); } catch (e) { return out; }
  if (!sh || sh.getLastRow() < 2) return out;
  // Columns: Date, Time, Language, Name, Phone, Adults, Children, Source, Income, Booking ID, Notes, Logged
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues();
  v.forEach(r => {
    const dateKey = toDateKey_(r[0]);
    const minutes = timeToMinutes_(normTime24_(r[1]));
    const language = String(r[2] || '').trim();
    const bookingId = String(r[9] || '').trim();
    if (!dateKey || !bookingId) return;
    const key = shiftKey_(dateKey, minutes, language);
    const arr = out[key] = out[key] || [];
    if (arr.some(b => b.bookingId === bookingId)) return;
    arr.push({
      bookingId,
      name: String(r[3] || '').trim(),
      phone: String(r[4] || '').trim(),
      guests: Number(r[5] || 0),
      children: Number(r[6] || 0),
      source: String(r[7] || '').trim(),
      infants: 0,
      income: Number(r[8] || 0),
      note: String(r[10] || '')
    });
  });
  return out;
}

// Column layout of the Ledger "History" tab — a booking-driven roster of every tour.
const LEDGER_HISTORY_HEADERS = ['Date', 'Day', 'Time', 'Language', 'Type', 'Guide', 'Guests', 'Guest names', 'Sources'];

// Ensure the Ledger "History" tab exists with the current header (upgrading an old header
// in place) and Date/Time kept as text, then return it. Split out so a trigger or the
// setup function can create it before any tour runs.
function historyTab_(ss) {
  let sh = ss.getSheetByName('History');
  if (!sh) sh = ss.insertSheet('History');
  const cur = sh.getLastRow() >= 1 ? sh.getRange(1, 1, 1, LEDGER_HISTORY_HEADERS.length).getValues()[0].map(String) : [];
  if (cur.join('|') !== LEDGER_HISTORY_HEADERS.join('|')) {
    sh.getRange(1, 1, 1, LEDGER_HISTORY_HEADERS.length).setValues([LEDGER_HISTORY_HEADERS]);
    sh.setFrozenRows(1);
  }
  // Keep Date + Time as TEXT so Sheets does not coerce "2026-10-21" / "4:00 PM" into
  // date/time values (which would break the upsert key on re-read).
  sh.getRange('A:A').setNumberFormat('@');
  sh.getRange('C:C').setNumberFormat('@');
  return sh;
}

// The History key for a tour: date|time|language|type, so a regular/SF/private tour at the
// same slot stays a distinct row and a re-sweep updates it in place.
function historyKey_(dateKey, timeLabel, language, type) {
  return toDateKey_(dateKey) + '|' + normalizeTime_(timeLabel) + '|' + String(language || '').toLowerCase() + '|' + String(type || '');
}

// Build one History row per BOOKED tour (today or earlier) from the assembled schedule +
// feed. ALL booked guests are listed whether or not they checked in — the ledger shows who
// actually showed (by their presence there); History is the full roster. UNASSIGNED tours
// are kept too, with their guests' names + sources. Row: [Date, Day, Time, Language,
// Type(3h/SF/Private), Guide|"Not assigned", Guests(all booked, adults+children), names
// joined " | ", sources joined " | "]. Returns a { historyKey_: row } map; future tours
// are skipped (not history yet).
function ledgerHistoryRows_(schedule, bookingsByKey, today) {
  const out = {};
  (schedule || []).forEach(function (shift) {
    if (shift.dateKey > today) return;                                   // today + past only
    const bk = bookingsForShift_(bookingsByKey, shift);
    if (!bk.length) return;                                              // only tours that have guests
    const type = shift.sfExt ? 'SF' : (shift.private ? 'Private' : '3h');
    out[historyKey_(shift.dateKey, shift.timeLabel || shift.time, shift.language, type)] = [
      shift.dateKey, shift.day, shift.timeLabel || shift.time, shift.language, type,
      (shift.assigned && shift.assigned.length) ? shift.assigned.join(' / ') : 'Not assigned',
      bk.reduce(function (n, b) { return n + Number(b.guests || 0) + Number(b.children || 0); }, 0),
      bk.map(function (b) { return String(b.name || '').trim(); }).join(' | '),
      bk.map(function (b) { return String(b.source || '').trim(); }).join(' | ')
    ];
  });
  return out;
}

// Sweep today's (and recent) tours from the feed into the Ledger History tab — one read +
// one write. Idempotent (upsert by historyKey_) and keeps past rows. Booking-driven, so it
// captures tours with no check-in and unassigned tours.
function syncLedgerHistory_() {
  try {
    const feed = readPortalFeed_();
    if (!feed) return 0;
    const rowsByKey = ledgerHistoryRows_(assembleSchedule_(feed, PORTAL.UPCOMING_DAYS), feed, todayKey_());
    const sh = historyTab_(ledgerSS_());
    const W = LEDGER_HISTORY_HEADERS.length;
    const existing = sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, W).getValues() : [];
    const idx = {};
    existing.forEach(function (r, i) { idx[historyKey_(r[0], r[2], r[3], r[4])] = i; });
    Object.keys(rowsByKey).forEach(function (k) {
      if (k in idx) existing[idx[k]] = rowsByKey[k];
      else { idx[k] = existing.length; existing.push(rowsByKey[k]); }
    });
    if (existing.length) sh.getRange(2, 1, existing.length, W).setValues(existing);
    return Object.keys(rowsByKey).length;
  } catch (e) { console.log('syncLedgerHistory_ ' + e); return 0; }
}

// Run from the Apps Script editor to create the History tab AND populate it now.
// Idempotent; safe to re-run.
function setupLedgerHistoryTab() {
  historyTab_(ledgerSS_());
  try { PropertiesService.getScriptProperties().setProperty('HISTORY_TAB_READY', '1'); } catch (e) {}
  let n = 0; try { n = syncLedgerHistory_(); } catch (e) {}
  const msg = 'History tab ready; ' + n + ' tour row(s) synced.';
  console.log(msg);
  return msg;
}

// Managers whose own ledger tab is NOT counted in the Rates summary (they are the
// owners, not guides we settle up with). Edit this list to change who is excluded.
const RATES_SUMMARY_EXCLUDE_GUIDES = ['Albert', 'Carlos'];

// Tell a guide's money ledger apart from the Ledger's helper tabs, so the Rates
// summary only ever sums real guide pay. Every line here answers one question:
// "is this tab one guide's per-booking ledger we want in the summary?"
function isGuideLedgerTab_(sh) {
  const name = sh.getName();

  // Reject the known non-guide tabs by name.
  // Rates = settings + summary; Unassigned = tours with no guide yet; History =
  // the past-tours roster; no-shows / check-ins = manager helper tabs.
  if (name === 'Rates' || name === 'Unassigned' || name === 'History') return false;
  if (/no-shows|check-ins/i.test(name)) return false;

  // Reject the managers' own tabs — the summary is what we owe/are owed by GUIDES.
  if (RATES_SUMMARY_EXCLUDE_GUIDES.some(g => g.toLowerCase() === name.trim().toLowerCase())) return false;

  // Need at least columns K and L — the two money columns we sum. Some older guide tabs
  // stop at column P (no trailing "Note" column); that's fine, we only read K and L.
  if (sh.getLastColumn() < 12) return false;

  // Confirm the money columns sit where we expect, so a tab with a coincidental
  // name can't slip through. head[10] = col K "We owe guide (€)", head[11] = col L.
  const head = sh.getRange(1, 1, 1, LEDGER_HEADERS.length).getValues()[0].map(String);
  return head[10] === 'We owe guide (€)' && head[11] === 'Guide owes us (€)';
}

// Total what every guide is owed and what every guide owes, and write the three
// numbers into the Rates > Summary block. Runs on demand only (the refresh box or
// refreshRatesSummary); nothing recomputes it in the background. `ss` is injectable
// for tests. Returns { owedTo, owedBy, balance }.
function writeRatesSummary_(ss) {
  ss = ss || ledgerSS_();                 // live Ledger by default; a test passes its own

  // Walk every guide tab and add up its two money columns.
  // owedTo = sum of column K (we owe the guide); owedBy = sum of column L (they owe us).
  let owedTo = 0, owedBy = 0;
  ss.getSheets().forEach(function (sh) {
    if (!isGuideLedgerTab_(sh)) return;                         // skip non-guide tabs
    const last = sh.getLastRow();
    if (last < 2) return;                                       // header only -> nothing to add
    const vals = sh.getRange(2, 11, last - 1, 2).getValues();   // K:L, data rows only
    vals.forEach(function (r) {
      const k = Number(r[0]), l = Number(r[1]);                 // a blank/bad cell becomes NaN
      if (!isNaN(k)) owedTo += k;                               // ...and NaN is skipped
      if (!isNaN(l)) owedBy += l;
    });
  });

  // Balance is positive when we owe the guides more than they owe us.
  const balance = owedTo - owedBy;

  // Write each total next to its label on the Rates tab.
  // Rows are found by their column-A label, not a fixed number, so inserting a row
  // or renaming can't land a total in the wrong cell; 13/14/15 are the fallback.
  const rates = ss.getSheetByName('Rates');
  if (rates) {
    const n = rates.getLastRow();
    const colA = n >= 1 ? rates.getRange(1, 1, n, 1).getValues().map(function (r) { return String(r[0] || '').trim().toLowerCase(); }) : [];
    const rowOf = function (label, fallback) {                  // label -> its 1-based row
      const i = colA.indexOf(label);
      return i >= 0 ? i + 1 : fallback;
    };
    rates.getRange(rowOf('owed to guides', 13), 2).setValue(owedTo);   // col 2 = B, the value column
    rates.getRange(rowOf('owed by guides', 14), 2).setValue(owedBy);
    rates.getRange(rowOf('balance', 15), 2).setValue(balance);
  }

  // Hand the totals back so the caller (box / editor) can report them.
  return { owedTo: owedTo, owedBy: owedBy, balance: balance };
}

// Editor shortcut: recompute the Summary now and log the result — the same thing
// ticking the refresh box does, for when you're already in the Apps Script editor.
function refreshRatesSummary() {
  const r = writeRatesSummary_();
  const msg = 'Rates summary updated — owed to guides €' + r.owedTo +
              ', owed by guides €' + r.owedBy + ', balance €' + r.balance + '.';
  console.log(msg);
  return msg;
}

// --- The Rates "Refresh" checkbox -------------------------------------------
// A checkbox the manager ticks to recompute the Summary on the spot. It is the
// ONLY thing that recomputes it — there is no background job. It sits on the
// "Summary" header row and reads:  Summary  [☑ ◄ Refresh].
// Move the box by changing RATES_REFRESH_COL; the label always follows to its right.
const RATES_REFRESH_ROW = 12;   // the "Summary" header row on the Rates tab
const RATES_REFRESH_COL = 2;    // column B — the checkbox cell

// Draw (or redraw) the checkbox and its label on the Rates tab. Safe to re-run.
function ensureRatesRefreshBox_(ss) {
  ss = ss || ledgerSS_();
  const rates = ss.getSheetByName('Rates');
  if (!rates) return;                       // no Rates tab yet -> nothing to draw

  // Wipe the row's control cells first, so moving the box never leaves an old one behind.
  const strip = rates.getRange(RATES_REFRESH_ROW, 2, 1, 4);   // B..E on the Summary row
  strip.clearDataValidations();             // a checkbox is a data validation — remove it
  strip.clearContent();                     // remove the old label / value

  // Place the checkbox unticked, and write its label one column to the right.
  const box = rates.getRange(RATES_REFRESH_ROW, RATES_REFRESH_COL);
  box.insertCheckboxes();
  box.setValue(false);
  rates.getRange(RATES_REFRESH_ROW, RATES_REFRESH_COL + 1).setValue('◄ Refresh');
  try { box.setNote('Tick to update the Summary totals now.'); } catch (e) {}   // note is best-effort
}

// Fires on every edit to the Ledger spreadsheet (wired by installLedgerRefreshButton).
// It reacts to exactly one thing: the manager ticking the Rates refresh box.
function onLedgerEdit_(e) {
  try {
    // Ignore any edit that isn't the refresh box.
    if (!e || !e.range) return;                                 // no edit info
    const sh = e.range.getSheet();
    if (sh.getName() !== 'Rates') return;                       // wrong tab
    if (e.range.getRow() !== RATES_REFRESH_ROW || e.range.getColumn() !== RATES_REFRESH_COL) return;  // wrong cell

    // Act only on a TICK (turned on); an untick or a clear does nothing.
    const on = e.value === 'TRUE' || e.range.getValue() === true;
    if (!on) return;

    // Recompute, then clear the box so it's ready for the next click.
    writeRatesSummary_(e.source || ledgerSS_());                // e.source is the Ledger spreadsheet
    e.range.setValue(false);
  } catch (err) { console.log('onLedgerEdit_ ' + err); }        // a trigger must never throw
}

// Run ONCE from the editor to set everything up: draw the box, attach the
// edit-trigger to the Ledger spreadsheet, and fill the Summary straight away.
function installLedgerRefreshButton() {
  const ss = ledgerSS_();

  // Draw the checkbox + label.
  ensureRatesRefreshBox_(ss);

  // Attach the onEdit trigger, replacing any copy a previous run left behind.
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'onLedgerEdit_') { try { ScriptApp.deleteTrigger(t); } catch (e) {} }
  });
  ScriptApp.newTrigger('onLedgerEdit_').forSpreadsheet(ss).onEdit().create();

  // Fill the totals now so the sheet isn't blank until the first tick.
  writeRatesSummary_(ss);
  const msg = 'Refresh box ready on the Rates tab (cell B12). Tick it to update the Summary totals.';
  console.log(msg);
  return msg;
}

function writeGuideLedger_(name, dateKey, time, language, rows) {
  const ss = ledgerSS_();
  const sh = guideTab_(ss, name);

  // UPSERT per Booking ID — never a blanket "replace the whole shift". The old
  // blanket replace (delete every row with this shift key, then write only the
  // bookings the incoming payload lists) is what let ONE save wipe a check-in
  // ANOTHER device/guide had already made: any booking the batch didn't list got
  // deleted. A save now touches only the bookings it actually carries; every
  // other check-in on the shift is left intact. (Booking IDs are unique, so this
  // also handles the private/regular same-slot split automatically.)
  const incomingIds = new Set();
  rows.forEach(r => {
    const id = String(r[LEDGER_BOOKINGID_COL] || '').trim();
    if (id) incomingIds.add(id + '|' + toDateKey_(r[0]));
  });

  if (sh.getLastRow() >= 2) {
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, LEDGER_HEADERS.length).getValues();
    // PRESERVE each booking's ORIGINAL check-in time. The ledger's "Updated" cell is what
    // the portal shows as the check-in time, so re-stamping it on every save would collapse
    // a tour's individual times into one. Keep the first time we recorded for any booking
    // we are re-writing.
    const origUpdated = {};
    for (let i = 0; i < v.length; i++) {
      const idKey = String(v[i][LEDGER_BOOKINGID_COL] || '').trim() + '|' + toDateKey_(v[i][0]);
      if (incomingIds.has(idKey) && !(idKey in origUpdated)) origUpdated[idKey] = v[i][LEDGER_UPDATED_COL];
    }
    rows.forEach(r => {
      const idKey = String(r[LEDGER_BOOKINGID_COL] || '').trim() + '|' + toDateKey_(r[0]);
      const o = origUpdated[idKey];
      if (o != null && o !== '') r[LEDGER_UPDATED_COL] = o;     // first-seen time wins
    });
    // Delete ONLY the rows we are re-writing (same Booking ID), so re-saving a
    // booking updates in place without stacking a duplicate — while a booking
    // this batch does NOT mention is never touched.
    for (let i = v.length - 1; i >= 0; i--) {
      const idKey = String(v[i][LEDGER_BOOKINGID_COL] || '').trim() + '|' + toDateKey_(v[i][0]);
      if (incomingIds.size && incomingIds.has(idKey)) sh.deleteRow(i + 2);
    }
  }

  if (rows.length) {
    const start = sh.getLastRow() + 1;
    // Time column as TEXT first, so Sheets can never coerce "11:00 AM" into a Date (which
    // would change the key and let a re-save stack a duplicate).
    sh.getRange(start, 3, rows.length, 1).setNumberFormat('@');
    sh.getRange(start, 1, rows.length, LEDGER_HEADERS.length).setValues(rows);
  }
}


// Repair tool (run from the editor): collapse any duplicate check-in rows. Keeps the
// NEWEST row (by the Updated column) per Booking ID + date, rewrites Time cells as text,
// and reports how many it removed.
function repairLedgerDuplicates() {
  const ss = ledgerSS_();
  let removed = 0;
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (name === 'Rates' || name === 'Unassigned') return;
    if (Object.values(QUEUE_TABS).indexOf(name) !== -1) return;
    const lastCol = sh.getLastColumn();
    if (!lastCol) return;
    const header = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
    if (header[7] !== 'Guests') return;   // not a guide ledger tab
    const last = lastDataRow_(sh);
    if (last < 2) return;

    const v = sh.getRange(2, 1, last - 1, LEDGER_HEADERS.length).getValues();
    const bestByKey = {};   // key -> {idx, updated}
    v.forEach((r, i) => {
      const key = String(r[LEDGER_BOOKINGID_COL] || '').trim() + '|' + toDateKey_(r[0]) +
                  '|' + timeToMinutes_(normTime24_(r[2]));
      const updated = String(r[LEDGER_UPDATED_COL] || '');
      if (!bestByKey[key] || updated >= bestByKey[key].updated) {
        bestByKey[key] = { idx: i, updated };
      }
    });
    const keepIdx = new Set(Object.keys(bestByKey).map(k => bestByKey[k].idx));
    const keepRows = v.filter((r, i) => keepIdx.has(i))
      .map(r => { r[2] = to12h_(normTime24_(r[2])); return r; });   // Time back to text
    removed += v.length - keepRows.length;

    sh.getRange(2, 1, last - 1, LEDGER_HEADERS.length).clearContent();
    if (keepRows.length) {
      sh.getRange(2, 3, keepRows.length, 1).setNumberFormat('@');
      sh.getRange(2, 1, keepRows.length, LEDGER_HEADERS.length).setValues(keepRows);
    }
  });
  Logger.log('Duplicate ledger rows removed: ' + removed);
  return removed;
}

// Compute all the money for one ledger row, from the booking's source + checked-in count:
//   Private -> we owe the guide a flat privatePay;       R&R = OTA income - privatePay
//   SF ext  -> we owe the guide its own per-person rate;  R&R = OTA income - that
//   Paid    -> we owe the guide `paid` per checked-in;    R&R = OTA income - that
//   Free    -> the guide owes us `free` per checked-in;   R&R keeps (free - commission) per
//              checked-in person (commission is per-platform, from the Rates tab).
function computeMoney_(source, checkedIn, isPrivate, income, rates) {
  const paid = isPaidSource_(source);
  const inc = Number(income || 0);
  const ppl = Number(checkedIn || 0);

  if (isPrivate) {
    const weOwe = Number(rates.privatePay || 0);
    return { weOwe, theyOwe: 0, rrMakes: round2_(inc - weOwe), type: 'Private' };
  }
  // SF exterior tour (GYG-SF / Viator-SF): prepaid, but its OWN per-person guide
  // rate (not the standard paid rate), set per platform on the Rates tab. `income`
  // is already the platform's NET payout, so R&R keeps that minus the guide pay.
  if (isSfExtSource_(source)) {
    const perPax = sfExtPayFor_(source, rates);
    const weOwe = round2_(ppl * perPax);
    return { weOwe, theyOwe: 0, rrMakes: round2_(inc - weOwe), type: 'SF Exterior' };
  }
  if (paid) {
    const weOwe = round2_(ppl * rates.paid);
    return { weOwe, theyOwe: 0, rrMakes: round2_(inc - weOwe), type: 'Paid' };
  }
  // Free tour: guide owes us `free`/person; platform commission is per-person.
  const commission = freeCommissionFor_(source, rates);
  const theyOwe = round2_(ppl * rates.free);
  return { weOwe: 0, theyOwe, rrMakes: round2_(ppl * (rates.free - commission)), type: 'Free' };
}

// Assemble one ledger row (in LEDGER_HEADERS column order) from a plain object, stamping
// "Updated" with now. The caller preserves an earlier time on a re-write (writeGuideLedger_).
function makeLedgerRow_(o) {
  return [
    o.dateKey, o.day, o.timeLabel, o.language, o.bookingName, o.phone, o.source,
    o.guests, Number(o.children || 0), o.checkedIn, o.weOwe, o.theyOwe, o.rrMakes, o.type, o.bookingId,
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'),
    String(o.note || '')
  ];
}


/******************************************************
 * 7. TOKENS  (simple signed session)
 ******************************************************/

// The signing secret for login tokens. It must be strong and live OUTSIDE the repo (the
// in-code placeholder is public, so anyone could forge a token with it), so this provisions
// one automatically on first use: a random secret is generated and stored in Script
// Properties. Guides just re-login once the first time it replaces the placeholder; after
// that it is stable.
function tokenSecret_() {
  let props;
  try { props = PropertiesService.getScriptProperties(); }
  catch (e) { return PORTAL.TOKEN_SECRET; }              // no properties -> constant

  let p = props.getProperty('TOKEN_SECRET');
  if (p && p.length >= 24 && p.indexOf('CHANGE_ME') !== 0) return p;   // common path, no lock

  // Provision once, under a lock so two first-hits agree on a single value.
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    p = props.getProperty('TOKEN_SECRET');                // re-check inside the lock
    if (!p || p.length < 24 || p.indexOf('CHANGE_ME') === 0) {
      p = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
      props.setProperty('TOKEN_SECRET', p);
    }
  } catch (e) {
    return (p && p.length >= 24) ? p : PORTAL.TOKEN_SECRET;  // busy: use constant this request
  } finally {
    try { lock.releaseLock(); } catch (e) { /* ignore */ }
  }
  return p;
}

// Optional manual override: setTokenSecret('a-long-random-string'). Not required —
// tokenSecret_() auto-provisions a strong secret on its own.
function setTokenSecret(secret) {
  const s = String(secret || '');
  if (s.length < 24) throw new Error('Use at least 24 characters.');
  PropertiesService.getScriptProperties().setProperty('TOKEN_SECRET', s);
  return 'TOKEN_SECRET set (' + s.length + ' chars). Guides will re-login once.';
}

// ONE-TIME SPLIT FIX (run once per lane). tokenSecret_() provisions a secret into EACH
// script's own Script Properties, so the info@ primary and the roots@ backup end up with
// DIFFERENT secrets — a client FAILOVER then rejects the guide's token and forces a
// re-login mid-shift. This makes the two lanes share ONE secret so a session survives
// failover. Mechanism: a tiny secret file in the shared R&R folder both accounts can read.
// RUN ORDER: on the PRIMARY first (it PUBLISHES its CURRENT secret, so guides already
// logged in there stay valid), then on the BACKUP (it ADOPTS the published secret).
// Idempotent and safe to re-run. The secret lives ONLY in that private shared folder and
// each script's Script Properties — never in the repo. Delete the file afterwards if you
// like (both lanes keep the secret in their Properties).
function syncTokenSecretAcrossLanes() {
  const FOLDER_ID = '1j67tTXm_xvDoxPvfSa4r_7coHgT16Di8';   // shared R&R folder (both accounts can read/write)
  const FNAME = 'token-secret.json';
  const props = PropertiesService.getScriptProperties();
  let folder;
  try { folder = DriveApp.getFolderById(FOLDER_ID); }
  catch (e) { return 'ERROR: this account cannot open the shared folder — ' + e; }
  const it = folder.getFilesByName(FNAME);
  // A secret is already published -> ADOPT it (this is the 2nd / backup run).
  if (it.hasNext()) {
    let shared = '';
    try { shared = JSON.parse(it.next().getBlob().getDataAsString()).secret || ''; } catch (e) { shared = ''; }
    if (shared && shared.length >= 24) {
      if (props.getProperty('TOKEN_SECRET') === shared) return 'Already in sync — this lane already uses the shared secret.';
      props.setProperty('TOKEN_SECRET', shared);
      return 'Adopted the shared secret. Guides on THIS lane re-login once; failover now keeps a session.';
    }
  }
  // First run (primary): keep THIS lane's current strong secret and publish it.
  let mine = props.getProperty('TOKEN_SECRET');
  if (!mine || mine.length < 24 || mine.indexOf('CHANGE_ME') === 0) {
    mine = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    props.setProperty('TOKEN_SECRET', mine);
  }
  folder.createFile(FNAME, JSON.stringify({ secret: mine, at: Date.now() }), 'application/json');
  return 'Published this lane\'s secret to the shared folder. Now run syncTokenSecretAcrossLanes on the OTHER lane.';
}

function makeToken_(guideName) {
  const exp = Date.now() + PORTAL.TOKEN_TTL_HOURS * 3600 * 1000;
  const payload = Utilities.base64EncodeWebSafe(guideName + '|' + exp);
  return payload + '.' + sign_(payload);
}

function requireToken_(token) {
  if (!token) return null;
  const parts = String(token).split('.');
  if (parts.length !== 2) return null;
  if (sign_(parts[0]) !== parts[1]) return null;
  const decoded = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString();
  const [name, exp] = decoded.split('|');
  if (Number(exp) < Date.now()) return null;
  return name;
}

function sign_(s) {
  const raw = Utilities.computeHmacSha256Signature(s, tokenSecret_());
  return Utilities.base64EncodeWebSafe(raw);
}

// Gate for actions that are expensive or internal (e.g. a read-model rebuild). The /exec
// URL is public, so without this an anonymous caller could trigger repeated rebuilds
// (quota burn). Returns an error object to short-circuit, or null when the caller is a
// signed-in manager. Use as:  out = requireManagerToken_(p) || doTheThing();
function requireManagerToken_(p) {
  const name = requireToken_(p && p.token);
  if (!name) return { ok: false, error: 'Session expired, please log in again' };
  const me = findGuideByName_(name);
  if (!(me && me.manager)) return { ok: false, error: 'Managers only' };
  return null;
}


/******************************************************
 * 8. HELPERS
 ******************************************************/

function childCountFromNote_(note) {
  const m = String(note || '').match(/(\d+)\s*child/i);
  return m ? Number(m[1]) : 0;
}

function infantCountFromNote_(note) {
  const m = String(note || '').match(/(\d+)\s*infant/i);
  return m ? Number(m[1]) : 0;
}

function isPaidSource_(source) {
  const list = PORTAL._paidSources || PORTAL.PAID_SOURCES;
  return list.some(s => s.toLowerCase() === String(source || '').trim().toLowerCase());
}

// Is this the Sagrada Família exterior product on any platform (GYG-SF / Viator-SF)?
function isSfExtSource_(source) {
  const s = String(source || '').trim().toLowerCase();
  return PORTAL.SF_EXT_SOURCES.some(x => x.toLowerCase() === s);
}

// The guide pay (€/checked-in person) for an SF-exterior booking's platform. Uses the
// per-platform Rates value, else the default.
function sfExtPayFor_(source, rates) {
  const map = (rates && rates.sfPay) || {};
  const key = PORTAL.SF_EXT_SOURCES.find(x => x.toLowerCase() === String(source || '').trim().toLowerCase()) || source;
  const v = map[key];
  return Number(v != null ? v : PORTAL.DEFAULT_SF_EXT_PAY);
}

function normName_(a) { return String(a == null ? '' : a).trim().toLowerCase(); }
function sameName_(a, b) {
  return normName_(a) === normName_(b);
}

function shiftKey_(dateKey, minutes, language) {
  return dateKey + '|' + minutes + '|' + String(language || '').trim().toLowerCase();
}

// TOUR VARIANT — a slot (date|time|language) can hold up to three DISTINCT tours, each its
// own card / grid column / guide:
//   'R'    the regular 3-hour tour
//   'P<n>' a private group
//   'SF'   the Sagrada Família EXTERIOR add-on (GYG-SF / Viator-SF) — a shorter, separate
//          tour that must NOT merge with the 3h one.
// SF is never private, so it's a third mutually-exclusive variant. This one helper is the
// single source of truth for every key/column that needs the variant.
function variantKey_(sfExt, isPrivate, privIndex) {
  return sfExt ? 'SF' : (isPrivate ? 'P' + (privIndex || 1) : 'R');
}


function round2_(n) { return Math.round(Number(n || 0) * 100) / 100; }

// How many "people" a tour counts for the 20-person cap. Adults always count.
// Children are free up to 5; once there are MORE than 5, every child counts as
// half an adult (a group with lots of kids is still a big group to lead). So an
// adult-heavy tour is unchanged, but a child-heavy one is caught: 17 adults + 13
// kids -> 17 + 13*0.5 = 23.5, over 20. The booking project keeps an identical
// copy, so the portal's red "Full" outline and the capacity email never disagree.
function fullTourCount_(adults, children) {
  const a = Number(adults || 0), c = Number(children || 0);
  return a + (c > 5 ? c * 0.5 : 0);
}

// How many guides a GROUP tour wants for a given head-count (fullTourCount_). One guide
// up to the cap, then one more guide per full cap thereafter: 20->2, 40->3, 60->4, and
// capped at 4 (a 60+ tour just stays at "wants 4"). The tier width is the full-tour cap
// (TOUR_FULL_THRESHOLD, 20), so this and the booking project's capacity email agree.
// MUST match booking's guidesWantedFor_ (duplicated across projects — edit both).
function guidesWantedFor_(count) {
  const cap = Number(PORTAL.TOUR_FULL_THRESHOLD) || 20;
  const n = Number(count || 0);
  if (n < cap) return 1;
  return Math.min(4, Math.floor(n / cap) + 1);
}

// Guides NEEDED to keep every guide at or under the full-tour cap (max 20 guests each):
// ceil(people / cap), capped at 4 (the split-check-in max). This is the real "is it
// short-staffed?" bar, and it differs from guidesWantedFor_ (which wants a 2nd guide the
// instant a tour reaches 20): here a single guide WITH 20 guests is fine — 20 is the max,
// not an overflow. A tour is UNDER-staffed (red outline) only when a guide would carry
// MORE than 20: 20->1, 21..40->2, 41..60->3, 61..80->4.
function guidesNeededFor_(count) {
  const cap = Number(PORTAL.TOUR_FULL_THRESHOLD) || 20;
  const n = Number(count || 0);
  if (n <= 0) return 1;
  return Math.min(4, Math.ceil(n / cap));
}

// Work out which cards should show the red "Full" outline. The twist: one guide
// can lead two tours that overlap (10:00 + 10:30 run at the same time), and then
// the 20-cap applies to the COMBINED crowd, so both cards go full together.
// Returns a lookup { shiftKeyFull_ : true } of the cards that are full.
function overloadedShiftKeys_(schedule, bookingsByKey) {
  const sepMs = PORTAL.OVERLAP_LOAD_HOURS * 3600000;   // "overlapping" = starts this close, in ms

  // Reduce each (non-private) shift to a small record we can compare fast:
  // its key, whether it's SF, its guide, its start time, and its headcount.
  const items = (schedule || []).filter(s => !s.private).map(function (s) {
    const bk = bookingsForShift_(bookingsByKey, s);   // the bookings sitting on this card
    return {
      key: shiftKeyFull_(s),
      sf: !!s.sfExt,                                  // SF = short, stackable tour
      guide: String((s.assigned && s.assigned[0]) || '').trim().toLowerCase(),
      ms: shiftStartMs_(s.dateKey, s.minutes),        // start time in ms, for the overlap test
      load: fullTourCount_(bk.reduce((n, b) => n + Number(b.guests || 0), 0),
                           bk.reduce((n, b) => n + Number(b.children || 0), 0))
    };
  });

  // Give each card its effective headcount, then flag it if it reaches the cap.
  const out = {};
  items.forEach(function (it) {
    // Start from the card's own guests. An unassigned or SF card stays on its own.
    let combined = it.load;

    // Only REGULAR, assigned tours combine: a guide leading two overlapping 3h
    // tours leads both crowds at once, so add every same-guide tour starting close
    // by. SF is excluded on both sides — its 9/11/13/15 slots run one after another.
    if (it.guide && !it.sf) {
      combined = 0;
      items.forEach(function (ot) {
        if (!ot.sf && ot.guide === it.guide && Math.abs(ot.ms - it.ms) < sepMs) combined += ot.load;
      });
    }

    // At or over the cap -> this card is full. Store the COMBINED head-count (not just
    // a flag) so each card can work out how many guides it wants: 20->2, 40->3, 60->4
    // (guidesWantedFor_). A count >= 20 is still truthy, so `!!overloaded[key]` is
    // unchanged for every existing "is it full?" caller.
    if (combined >= PORTAL.TOUR_FULL_THRESHOLD) out[it.key] = combined;
  });
  return out;
}

// Accepts a Date or a string, returns "yyyy-MM-dd" (local tz) or ''.
function toDateKey_(v) {
  if (v instanceof Date && !isNaN(v)) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const s = String(v || '').trim();
  if (!s) return '';
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  const d = new Date(s);
  if (!isNaN(d)) return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return '';
}

// Normalise "11:00 AM" / "5:00 PM" / "17:00" / "11:00" to 24h "H:MM". Also handles a real
// Date object: Sheets silently turns a time-looking string in a non-text cell into a Date,
// and every reader goes through here so that never breaks a key.
function normTime24_(v) {
  if (v instanceof Date && !isNaN(v)) {
    return v.getHours() + ':' + String(v.getMinutes()).padStart(2, '0');
  }
  const s = String(v || '').trim();
  if (!s) return '';
  let m = s.match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/i);
  if (m) {
    let h = Number(m[1]);
    if (/pm/i.test(m[3]) && h !== 12) h += 12;
    if (/am/i.test(m[3]) && h === 12) h = 0;
    return h + ':' + m[2];
  }
  m = s.match(/^(\d{1,2}):(\d{2})$/);
  if (m) return Number(m[1]) + ':' + m[2];
  return s;
}

function to12h_(t24) {
  const m = String(t24 || '').match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return String(t24 || '');
  let h = Number(m[1]);
  const suf = h >= 12 ? 'PM' : 'AM';
  const h12 = ((h + 11) % 12) + 1;
  return h12 + ':' + m[2] + ' ' + suf;
}

function timeToMinutes_(t24) {
  const m = String(t24 || '').match(/^(\d{1,2}):(\d{2})$/);
  return m ? Number(m[1]) * 60 + Number(m[2]) : -1;
}

// True once a shift's tour is over, using the evening cutoff of its own day
// (TOUR_VISIBLE_UNTIL_HOUR) — so the tour stays on the portal all day for management to
// review prepaid-vs-free after it ran, then drops off.
function shiftIsOver_(dateKey, minutes) {
  const d = new Date(dateKey + 'T00:00:00');
  if (isNaN(d)) return false;
  // A tour stays on the portal until the EVENING of its own day, so management
  // can still check who was prepaid vs free after it ran. (Guides can only tick
  // check-ins, never untick, so keeping it visible is safe.) It disappears once
  // we pass PORTAL.TOUR_VISIBLE_UNTIL_HOUR on the tour's date.
  const cutoff = d.getTime() + (PORTAL.TOUR_VISIBLE_UNTIL_HOUR || 23) * 3600000;
  return Date.now() > cutoff;
}

// Read a timestamp cell that may be EITHER a text stamp ("2026-07-20 11:57") or a Date
// (Sheets silently coerces such strings). Returns {date, text}, date=null when unreadable.
// Used by the health checks.
function readStampCell_(v) {
  if (v instanceof Date && !isNaN(v)) {
    return { date: v, text: Utilities.formatDate(v, 'Europe/Madrid', 'yyyy-MM-dd HH:mm') };
  }
  const s = String(v || '').trim();
  if (!s) return { date: null, text: '' };
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})(?::(\d{2}))?/);
  if (m) {
    const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]),
                       Number(m[4]), Number(m[5]), Number(m[6] || 0));
    return { date: isNaN(d) ? null : d, text: s };
  }
  const d2 = new Date(s);
  return { date: isNaN(d2) ? null : d2, text: s };
}

// True when two timezone names are currently at the same UTC offset.
function sameUtcOffset_(tzA, tzB) {
  try {
    const now = new Date();
    return Utilities.formatDate(now, tzA, 'Z') === Utilities.formatDate(now, tzB, 'Z');
  } catch (e) { return false; }
}

// Epoch ms of a shift's start.
function shiftStartMs_(dateKey, minutes) {
  const d = new Date(dateKey + 'T00:00:00');
  if (isNaN(d)) return 0;
  return d.getTime() + Math.max(0, Number(minutes) || 0) * 60000;
}

// Unique key of a shift incl. its private index.
function shiftKeyFull_(s) {
  return s.dateKey + '|' + s.minutes + '|' + String(s.language || '').toLowerCase() +
         '|' + variantKey_(s.sfExt, s.private, s.privIndex);
}

// The real (non-placeholder) bookings that belong to a shift. A slot (date|time|language)
// can hold a private AND a regular (and an SF) tour; a private shift takes the
// "Private"-noted bookings, an SF shift the SF-source ones, a regular shift the rest.
// 0-person 'shift' placeholder rows are never bookings. This single definition is used
// everywhere the schedule is rendered or a closed slot is tested, so the split can't drift.
function bookingsForShift_(bookingsByKey, shift) {
  const key = shiftKey_(shift.dateKey, shift.minutes, shift.language);
  return (bookingsByKey[key] || [])
    .filter(b => (b.rowType || 'booking') !== 'shift')
    .filter(b => {
      const bSf = isSfExtSource_(b.source);
      if (shift.sfExt) return bSf;                    // an SF card takes ONLY the SF bookings
      if (bSf) return false;                          // SF bookings never sit on a 3h/private card
      if (shift.private) {
        if (!/privat/i.test(b.note || '')) return false;
        // Split private cards (expandPrivateCards_): a card tagged with a booking id
        // takes ONLY that booking, so two privates at one slot are two cards each
        // with its own guest + check-in. An untagged private card (the single-private
        // case) still takes every private booking at the slot.
        return shift.privBookingId ? String(b.bookingId || '') === String(shift.privBookingId) : true;
      }
      return !/privat/i.test(b.note || '');
    });
}

// Private bookings at a shift's slot, ordered deterministically by booking id so a given
// booking always maps to the same privIndex / card across loads.
function privateBookingsAtSlot_(bookingsByKey, shift) {
  const key = shiftKey_(shift.dateKey, shift.minutes, shift.language);
  return (bookingsByKey[key] || [])
    .filter(b => (b.rowType || 'booking') !== 'shift' && !isSfExtSource_(b.source) && /privat/i.test(b.note || ''))
    .sort((a, b) => String(a.bookingId || '').localeCompare(String(b.bookingId || '')));
}

// Split a slot's SINGLE private shift into ONE card PER private booking, so two private
// tours at the same date/time/language render as separate cards, each with its own guest
// list and check-in. Per-request (needs the bookings): the pre-built feed carries one
// private shell per slot (privIndex 1). Each resulting card is tagged privBookingId
// (bookingsForShift_ then gives it only its booking), and privIndex 1..N drives the distinct
// P1/P2 card ids. Each card shows its own booking's guide (feedGuide); the first keeps the
// weekly-default guide if it has none of its own. 0 or 1 private bookings at a slot -> unchanged.
function expandPrivateCards_(schedule, bookingsByKey) {
  const out = [];
  (schedule || []).forEach(s => {
    if (!s.private) { out.push(s); return; }
    const privB = privateBookingsAtSlot_(bookingsByKey, s);
    if (privB.length <= 1) {
      if (privB.length === 1) s.privBookingId = privB[0].bookingId;   // tag so counts/check-in stay per-booking
      out.push(s);
      return;
    }
    privB.forEach((b, i) => {
      const g = b.feedGuide ? [b.feedGuide] : (i === 0 ? (s.assigned || []).slice() : []);
      out.push(Object.assign({}, s, {
        privIndex: i + 1,
        privBookingId: b.bookingId,
        assigned: g,
        status: g.length ? 'OK' : 'Not assigned'
      }));
    });
  });
  return out;
}

// Build guideNameLower -> [{ ms, k }] of every assignment in the schedule, so eligibility
// and the weekly-default yield rule can quickly ask "is this guide busy near this time?".
function buildBusyMap_(schedule) {
  const busy = {};
  (schedule || []).forEach(s => {
    const ms = shiftStartMs_(s.dateKey, s.minutes);
    const k = shiftKeyFull_(s);
    (s.assigned || []).forEach(n => {
      const nk = String(n).trim().toLowerCase();
      if (!nk) return;
      (busy[nk] = busy[nk] || []).push({ ms, k });
    });
  });
  return busy;
}

// Guides offered for this shift's assign dropdown: every active guide who speaks the
// language and runs this tour type. A guide already on a nearby tour is still offered on
// purpose — a manager may deliberately put one guide on overlapping tours so they hold
// both parties' contacts. (The batch auto-scheduler still spaces guides out.)
function eligibleGuidesForShift_(shift, guidesByLanguage) {
  return (guidesByLanguage[shift.language] || []).filter(n => guideDoesTourType_(n, shift.sfExt));
}

// Does this guide run this tour type? (Guides tab "Tour" column; blank -> 3h.)
function guideDoesTourType_(name, isSf) {
  const g = findGuideByName_(name);
  const t = (g && g.tourTypes) || { threeH: true, sf: false };
  return isSf ? !!t.sf : !!t.threeH;
}

// The availability BUCKET a shift falls in. Guides mark MORNING or AFTERNOON availability,
// not an exact time: a morning tick covers 10:00/10:30/11:00 and an afternoon tick covers
// 15:30/16:00, with 14:00 (840 min) splitting the two. SF is a stackable add-on run
// back-to-back, so ANY SF tick that day counts for every SF slot. Both the availability
// index and the per-shift lookup use this, so they always agree.
function availSlotKey_(dateKey, minutes, sfExt) {
  if (sfExt) return dateKey + '|SF';
  return dateKey + '|' + (Number(minutes) < 840 ? 'AM' : 'PM');
}

// Availability for the assign dropdown's dots: which guides TICKED availability for each
// date + HALF-DAY (morning/afternoon, or SF), read FRESH from the availability files (the
// 3h guide file + the SF file) so a grey "not available" dot reflects what guides actually
// marked, not the last schedule generation. Only the manager path builds this, and it is
// cached (CONFIG_TTL) so a manager's poll reads the files at most once per window.
// FAIL-SAFE: any read problem -> empty -> guideStatusesForShift_ shows every guide as
// 'unavailable' (grey), NEVER a false 'available'. (Reads cannot invent availability.) Returns
// { bySlot: { availSlotKey_: { lowerGuideName: true } }, fromKey, toKey }; fromKey..toKey is the
// span that actually carries ticks — a guide is 'free' only with a confirmed tick, so a date
// with no data is never shown as available.
function availBySlot_() {
  if (__RRX.availBySlot) return __RRX.availBySlot;
  const built = cachedReadConfig_('availslots', PORTAL.CONFIG_TTL, function () {
    const out = { bySlot: {}, fromKey: '', toKey: '' };
    try {
      const tz = Session.getScriptTimeZone();
      const guideSS = SpreadsheetApp.openById(guideFileId_());
      const sfSS = availabilityFile_(true);
      // Read EVERY availability week tab in each file (the rolling set ensureWeekTabs_ keeps),
      // so availability covers the WHOLE manager window — not just the 2-week schedule horizon.
      // Previously only current + 1 week was read, so any shift past ~2 weeks had NO data and
      // (with fail-safe) would grey everyone even though guides had ticked further out. fromKey
      // .. toKey is the span that actually carries ticks.
      const addTicks = function (ss, isSf) {
        if (!ss) return;
        ss.getSheets().forEach(function (sheet) {
          if (!isAvailWeekTab_(sheet.getName())) return;
          let rows; try { rows = readAvailability_(ss, sheet.getName()); } catch (e) { return; }
          rows.forEach(function (a) {
            const dk = Utilities.formatDate(a.dateObj, tz, 'yyyy-MM-dd');
            const mins = timeToMinutes_(normTime24_(a.time));
            if (!dk || !(mins >= 0)) return;
            if (!out.fromKey || dk < out.fromKey) out.fromKey = dk;
            if (!out.toKey || dk > out.toKey) out.toKey = dk;
            const k = availSlotKey_(dk, mins, isSf);
            (out.bySlot[k] = out.bySlot[k] || {})[String(a.guideName).trim().toLowerCase()] = true;
          });
        });
      };
      addTicks(guideSS, false);
      if (sfSS && sfSS !== guideSS) addTicks(sfSS, true);
    } catch (e) { /* fail-open */ }
    return out;
  });
  return (__RRX.availBySlot = built);
}

// For the assign dropdown: every active guide who speaks this shift's language, each tagged
// with an availability STATUS relative to this shift — so the manager gets a colour dot but
// can still assign ANYONE (no filtering).
//   'unavailable' -> did NOT tick availability for this slot (grey)
//   'free'        -> ticked available, no other tour within the separation window
//   'overlap'     -> another tour within the separation window (a nearby clash)
//   'busy'        -> another tour at the SAME time (a hard double-book)
//   'vacation'    -> on their blocked/vacation dates
// Precedence: vacation, then grey, then the clash dots among the guides who ticked
// available. The busy map costs no extra reads; the availability index is a cached,
// manager-only read. A guide's own assignment on THIS shift never counts against them.
function guideStatusesForShift_(shift, guidesByLanguage, busyMap) {
  const sepMs = ASSIGN_CFG.MIN_SEPARATION_HOURS * 3600000;
  const st = shiftStartMs_(shift.dateKey, shift.minutes);
  const thisKey = shiftKeyFull_(shift);
  // Who ticked availability for THIS slot. FAIL-SAFE: a guide counts as available ONLY
  // when we have availability data covering this date (fromKey..toKey) AND they positively
  // ticked it. A date we have NO data for (e.g. a day the availability sheet does not reach
  // yet, or a read that came back empty) means NOT available -> grey, NEVER green. Previously
  // such a date fell through to 'free', showing guides as available for days nobody could have
  // marked — the cause of guides being scheduled onto shifts they never offered.
  const avail = availBySlot_();
  const haveAvail = avail.fromKey && shift.dateKey >= avail.fromKey && shift.dateKey <= avail.toKey;
  const slotSet = haveAvail ? (avail.bySlot[availSlotKey_(shift.dateKey, shift.minutes, shift.sfExt)] || {}) : {};
  return (guidesByLanguage[shift.language] || []).filter(n => guideDoesTourType_(n, shift.sfExt)).map(function (name) {
    const nameLc = String(name).trim().toLowerCase();
    // On vacation this date -> flag it so a manager doesn't reassign them by accident
    // (they still CAN — the option stays selectable; this is only the status dot).
    const gv = findGuideByName_(name);
    if (gv && isGuideOnVacation_(gv, shift.dateKey)) return { name: name, status: 'vacation' };
    // Clash with the guide's other tours: same start -> busy (red), within the separation
    // window -> overlap (yellow).
    const slots = busyMap[nameLc] || [];
    let clash = '';
    for (let i = 0; i < slots.length; i++) {
      if (slots[i].k === thisKey) continue;          // their own assignment here doesn't count
      // SF exterior tours are ~1h and stackable: the same guide runs consecutive SF
      // slots (9/11/13/15), so SF-vs-SF never clashes (the 5h separation is the 3h
      // rule). Only a same-start clash with a non-SF tour still flags. Mirrors the SF
      // exemptions in applyWeeklyDefaults_/visibleShiftsForGuide_/pickAutoEligible_.
      if (shift.sfExt && /\|SF$/.test(slots[i].k)) continue;
      const d = Math.abs(slots[i].ms - st);
      if (d === 0) { clash = 'busy'; break; }         // same start time -> red (hard clash)
      if (d < sepMs) clash = 'overlap';               // nearby -> yellow (keep scanning for a same-time red)
    }
    // A hard same-time double-book is always surfaced (red) — it is never misread as "available".
    if (clash === 'busy') return { name: name, status: 'busy' };
    // FAIL-SAFE: 'free'/'overlap' (green/yellow = assignable-looking) require a CONFIRMED
    // availability tick. Not ticked — or no availability data for this date — stays grey.
    if (!slotSet[nameLc]) return { name: name, status: 'unavailable' };
    if (clash === 'overlap') return { name: name, status: 'overlap' };
    return { name: name, status: 'free' };
  });
}

// yyyy-MM-dd of the Sunday ending the current week (today..Sunday window).
function weekEndKey_() {
  const now = new Date();
  const dow = (now.getDay() + 6) % 7;          // 0=Mon..6=Sun
  const sunday = new Date(now.getFullYear(), now.getMonth(), now.getDate() + (6 - dow), 12);
  return Utilities.formatDate(sunday, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function todayKey_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function addDaysKey_(dateKey, days) {
  const d = new Date(dateKey + 'T12:00:00');
  d.setDate(d.getDate() + days);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function prettyDate_(dateKey) {
  const d = new Date(dateKey + 'T12:00:00');
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'EEE, MMM d');
}

function dayNameFromKey_(dateKey) {
  const d = new Date(dateKey + 'T12:00:00');
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'EEEE');
}


/******************************************************
 * 8b. UNASSIGNED TAB  (paid + free tours with no guide yet)
 *
 * Lists every active booking whose shift has NO assigned guide in the grids,
 * so management can see what still needs staffing. Once a guide is assigned
 * (grid edited or makeSchedule run), the booking drops off this tab and belongs
 * to that guide (their ledger tab + portal). Zero-people Guruwalk is skipped.
 * Set a time trigger on updateUnassignedLedger (e.g. every 30 min).
 ******************************************************/

function updateUnassignedLedger() { rebuildUnassignedLedger_(); }

// "Unassigned" = TOURS THAT ALREADY RAN WITH NOBODY ASSIGNED — a post-mortem alert that
// guests had a booking for a now-past tour that no guide was ever put on. It is NOT a list
// of upcoming bookings awaiting assignment (that's the normal pipeline, in the portal's All
// tours). Source of truth: the BookingSheet's "Completed Log" (bookings whose tour is over),
// cross-checked against the schedule grids read INCLUDING past dates. Lookback is bounded by
// UNASSIGNED_LOOKBACK_DAYS; it is rebuilt from scratch each run, so it can't accumulate
// duplicates.
const UNASSIGNED_LOOKBACK_DAYS = 14;

// Which dates each Schedule_<Language> grid actually contains as ROWS; returns
// { language: { dateKey: true } }. Needed because the grids only span the generated window
// (~2 weeks): for a date outside it there's no evidence either way, so a tour on such a
// date must NOT be reported as "ran with no guide" — absence of a grid row isn't absence of
// a guide.
function readScheduleDateCoverage_() {
  const cover = {};
  control_().getSheets().forEach(sh => {
    const name = sh.getName();
    const parsed = parseScheduleTabName_(name);       // merge Schedule_SF_<lang> dates into the base language
    if (!parsed) return;
    const language = parsed.language;
    if (!language || sh.getLastRow() < 3) return;
    const vals = sh.getDataRange().getDisplayValues();
    const anchor = gridAnchor_(String((vals[0] && vals[0][0]) || ''));
    cover[language] = cover[language] || {};
    for (let r = 2; r < vals.length; r++) {
      const dk = gridLabelToKey_(String(vals[r][0] || '').trim(), anchor);
      if (dk) cover[language][dk] = true;
    }
  });
  return cover;
}

function rebuildUnassignedLedger_() {
  const rates = readRates_();

  // Who was assigned — including dates already in the past.
  const asg = {};
  try {
    readSchedule_({ includePast: true }).forEach(s => {
      const k = shiftKey_(s.dateKey, s.minutes, s.language) + '|' + variantKey_(s.sfExt, s.private, s.privIndex);
      asg[k] = (asg[k] || []).concat(s.assigned || []);
      // Regular shifts also answer for private groups at the same slot when a
      // grid predates the private-column layout.
      const loose = shiftKey_(s.dateKey, s.minutes, s.language);
      asg[loose] = (asg[loose] || []).concat(s.assigned || []);
    });
  } catch (e) { /* no grids yet: everything will look unassigned, which is safe */ }

  // Only judge dates the grids actually cover (see readScheduleDateCoverage_).
  let coverage = {};
  try { coverage = readScheduleDateCoverage_(); } catch (e) { /* judge nothing */ }

  const cutoff = addDaysKey_(todayKey_(), -UNASSIGNED_LOOKBACK_DAYS);
  const rows = [];
  let skippedNoGrid = 0;

  readCompletedLog_().forEach(b => {
    if (!b.dateKey || b.dateKey < cutoff) return;             // bounded lookback
    // No grid row for that date+language -> no evidence -> do not accuse.
    if (!(coverage[b.language] && coverage[b.language][b.dateKey])) { skippedNoGrid++; return; }
    const minutes = timeToMinutes_(normTime24_(b.time));
    if (!shiftIsOver_(b.dateKey, minutes)) return;            // paranoia: past only
    const guests = Number(b.adults || 0);
    const source = String(b.source || '');
    if (/guruwalk/i.test(source) && guests <= 0) return;      // zero-people Guruwalk
    const isPriv = /privat/i.test(b.notes || '');

    const exact = shiftKey_(b.dateKey, minutes, b.language) + '|' +
                  variantKey_(isSfExtSource_(source), isPriv, 1);
    const loose = shiftKey_(b.dateKey, minutes, b.language);
    const assigned = (asg[exact] || []).concat(asg[loose] || []);
    if (assigned.length) return;                              // a guide ran it

    const m = computeMoney_(source, guests, isPriv, b.income, rates);
    rows.push([
      b.dateKey, dayNameFromKey_(b.dateKey), to12h_(normTime24_(b.time)), b.language,
      source, b.name || '', guests,
      isPriv ? 'Private' : (isPaidSource_(source) ? 'Paid' : 'Free'),
      Number(b.income || 0), m.rrMakes, b.bookingId || ''
    ]);
  });

  rows.sort((a, b) => (a[0] + a[2]).localeCompare(b[0] + b[2]));
  if (skippedNoGrid) {
    console.log('Unassigned audit: ' + skippedNoGrid +
      ' completed booking(s) skipped — their date is outside the schedule grids.');
  }

  const ss = ledgerSS_();
  const sh = ss.getSheetByName('Unassigned') || ss.insertSheet('Unassigned');
  sh.clear();
  const title = 'TOURS THAT RAN WITH NO GUIDE ASSIGNED — last ' +
                UNASSIGNED_LOOKBACK_DAYS + ' days (rebuilt automatically)';
  sh.getRange(1, 1, 1, 11).merge().setValue(title)
    .setFontWeight('bold').setBackground('#fde68a').setFontColor('#7c2d12');
  const header = ['Date', 'Day', 'Time', 'Language', 'Source', 'Booking', 'Guests',
                  'Type', 'OTA income (€)', 'R&R makes (€)', 'Booking ID'];
  sh.getRange(2, 1, 1, header.length).setValues([header])
    .setFontWeight('bold').setBackground('#2563eb').setFontColor('#ffffff');
  if (rows.length) sh.getRange(3, 1, rows.length, header.length).setValues(rows);
  sh.setFrozenRows(2);
  return rows.length;
}

function minutesToTime_(minutes) {
  const m = Number(minutes);
  if (isNaN(m) || m < 0) return '';
  const h = Math.floor(m / 60), mm = m % 60;
  return h + ':' + (mm < 10 ? '0' + mm : mm);
}


/******************************************************
 * 9. ONE-TIME / MANUAL HELPERS
 ******************************************************/

/* ---- Data-subject rights (GDPR access + erasure) -------------------------
 * Client PII isn't in one tab — it's spread across the Booking sheet (language
 * Tours tabs, Portal Feed, Completed Log) and the Ledger. Rather than keep a
 * permanent "all clients" copy (which GDPR's storage-limitation principle works
 * AGAINST), these run on demand from the editor:
 *   exportClientData('name / phone / booking id')  -> lists everywhere they appear
 *   eraseClientData('EXACT-BOOKING-ID')            -> deletes every matching row
 * Email lives in Brevo + Gmail, not the sheets, so erase those separately.
 * -------------------------------------------------------------------------- */

// ACCESS request: log every row across the Booking sheet + Ledger that mentions the query
// (a booking id, name, phone or email fragment). Read-only.
function exportClientData(query) {
  const q = String(query || '').trim().toLowerCase();
  if (!q) throw new Error('Pass a booking id, name, phone or email fragment.');
  const hits = [];
  [bookingSS_(), ledgerSS_()].forEach(function (ss) {
    ss.getSheets().forEach(function (sh) {
      if (sh.getLastRow() < 2) return;
      const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
      const header = vals[0];
      for (let r = 1; r < vals.length; r++) {
        if (vals[r].some(function (c) { return String(c).toLowerCase().indexOf(q) !== -1; })) {
          hits.push({ tab: sh.getName(), row: r + 1, data: header.map(function (h, i) { return h + '=' + vals[r][i]; }).join(' | ') });
        }
      }
    });
  });
  Logger.log(hits.length + ' row(s) reference "' + query + '":\n' +
    hits.map(function (h) { return '• [' + h.tab + ' r' + h.row + '] ' + h.data; }).join('\n'));
  return hits;
}

// ERASURE request: delete EVERY row whose cells contain the EXACT booking id, across the
// Booking sheet + Ledger. Requires the exact id (never mass-deletes by name). Returns rows
// removed. Run exportClientData first to review.
function eraseClientData(bookingId) {
  const id = String(bookingId || '').trim().toUpperCase().replace(/\s+/g, '');
  if (id.length < 3) throw new Error('Pass the exact Booking ID to erase (run exportClientData first).');
  let removed = 0;
  [bookingSS_(), ledgerSS_()].forEach(function (ss) {
    ss.getSheets().forEach(function (sh) {
      if (sh.getLastRow() < 2) return;
      const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
      for (let r = vals.length - 1; r >= 1; r--) {   // bottom-up so indices stay valid
        if (vals[r].some(function (c) { return String(c).toUpperCase().replace(/\s+/g, '') === id; })) {
          sh.deleteRow(r + 1); removed++;
        }
      }
    });
  });
  if (removed) { bumpCacheVersion_(); bumpFeedCacheVersion_(); }
  Logger.log('Erased ' + removed + ' row(s) for Booking ID ' + bookingId +
    '. Email is in Brevo + Gmail, not the sheets — delete those threads/contacts separately.');
  return removed;
}

// Run once from the editor to create the ledger + Rates tab + one tab per guide.
function setupLedger() {
  const ss = ledgerSS_();
  migrateLedgerChildrenColumn_();
  repairLedgers();
  ensureGuideTabs_(ss);
  ensureQueueTabs_(ss);
  repairQueueTabs();
  setupLedgerControls();
  Logger.log('Ledger ready: ' + ss.getUrl());
}

// Create one ledger tab per guide listed in Control_v1 -> Guides (if missing), so
// management sees every guide immediately, not only after their first check-in. Run
// setupLedger (or add a guide + re-run) to sync.
function ensureGuideTabs_(ss) {
  ss = ss || ledgerSS_();
  const { header, rows } = readGuidesRaw_();
  const cols = guideColumns_(header);
  rows.forEach(row => {
    const g = parseGuideRow_(row, cols);
    if (g.name) guideTab_(ss, g.name);   // creates the tab + header row if absent
  });
}

// Quick self-test you can run from the editor.
function debugPortal() {
  Logger.log('Schedule (upcoming): ' + JSON.stringify(readSchedule_().slice(0, 3), null, 2));
  const idx = readBookingsIndex_();
  Logger.log('Booking shift keys: ' + Object.keys(idx).slice(0, 10).join('\n'));
  Logger.log('Rates: ' + JSON.stringify(readRates_()));
}


/******************************************************
 * 10. MANAGEMENT QUEUES
 *
 * Tabs in Guide_Ledger_v1 (management-only spreadsheet):
 *   "Viator No-shows"    completed Viator bookings never checked in
 *   "GYG No-shows"       completed GetYourGuide bookings never checked in
 *   "GuruWalk Check-ins" guide-checked GuruWalk bookings management must
 *                        report on the GuruWalk platform within 48 h of the
 *                        tour start
 *
 * No-show source of truth: the BookingSheet's hidden "Completed Log" tab
 * (written by bookingList_v2 the moment a finished booking leaves the active
 * tabs — "Done Tours" is aggregated and has no booking ids).
 * A booking is a no-show when no guide ledger tab holds a check-in row for
 * its bookingId + date.
 *
 * Idempotent: every queue entry is keyed (Booking ID | date). Existing rows —
 * including the manager's "Done" checkbox and timestamp — are never
 * recreated or overwritten. Set a time trigger:
 *   updateManagementQueues  — every hour
 *   archiveLedgerMonthly    — monthly, 1st, 02:00-03:00
 ******************************************************/

// Queue tab layout: row 1 = clear button, row 2 = headers, row 3+ = entries.
const QUEUE_BUTTON_ROW = 1;
const QUEUE_HEADER_ROW = 2;
const QUEUE_FIRST_DATA_ROW = 3;

const QUEUE_TABS = {
  VIATOR_NOSHOW: 'Viator No-shows',
  GYG_NOSHOW: 'GYG No-shows',
  GURUWALK: 'GuruWalk Check-ins'
};

const NOSHOW_HEADERS = [
  'Tour date', 'Time', 'Language', 'Source', 'Booking ID', 'Guest', 'Adults',
  'Children', 'Guide', 'Private', 'Portal status', 'OTA action done', 'Done at', 'Notes'
];
const GURUWALK_HEADERS = [
  'Tour date', 'Time', 'Language', 'Booking ID', 'Guest', 'Booked', 'Checked-in',
  'Attendance', 'Children', 'Guide', 'Checked-in at', '48h deadline',
  'Reported in GuruWalk', 'Reported at', 'Notes'
];
// 0-based columns used when reading GuruWalk rows.
const GW_BOOKINGID = 3, GW_BOOKED = 5, GW_CHECKEDIN = 6, GW_ATTEND = 7,
      GW_CHILDREN = 8, GW_GUIDE = 9, GW_DEADLINE = 11, GW_REPORTED = 12;

// All (everyone came), Some (N of M), or None (no-show) for a guru booking.
function attendanceLabel_(booked, checkedIn) {
  booked = Number(booked || 0); checkedIn = Number(checkedIn || 0);
  if (checkedIn <= 0) return 'None';
  if (checkedIn >= booked) return 'All';
  return 'Some (' + checkedIn + ' of ' + booked + ')';
}

// Last row that actually holds DATA in column A (ignores stray checkboxes). On a queue tab
// data starts at QUEUE_FIRST_DATA_ROW; anything above is the clear button + header.
function lastDataRow_(sh) {
  const vals = sh.getRange(1, 1, sh.getMaxRows(), 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]).trim() !== '') return i + 1;
  }
  return 0;
}

// Last data row of a QUEUE tab (never less than the header row).
function lastQueueRow_(sh) {
  const last = lastDataRow_(sh);
  return Math.max(last, QUEUE_HEADER_ROW);
}

// Repair tool: fix a guide ledger tab whose columns look misaligned (headers not matching
// the data, e.g. "R&R makes" missing). For every guide tab: if the data is still on the old
// 15-column layout (no Children column), insert Children after Guests so the data shifts
// into place; then rewrite row 1 to the canonical 16-column header. All reads/writes are
// positional, so this only fixes the header + the one-time Children insertion — money values
// are never recomputed. Safe to re-run.
function repairLedgers() {
  const ss = ledgerSS_();
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (name === 'Rates' || name === 'Unassigned') return;
    if (Object.values(QUEUE_TABS).indexOf(name) !== -1) return;

    const hdr = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
    const looksLikeGuideTab = hdr[0] === 'Date' || hdr.indexOf('Guests') !== -1;
    if (!looksLikeGuideTab) return;

    // Width of actual data (row 2), to detect the pre-Children 15-col layout.
    let dataWidth = 0;
    const dataRows = Math.max(0, lastDataRow_(sh) - 1);
    if (dataRows > 0) {
      const r2 = sh.getRange(2, 1, 1, sh.getMaxColumns()).getValues()[0];
      for (let i = r2.length - 1; i >= 0; i--) {
        if (String(r2[i]).trim() !== '') { dataWidth = i + 1; break; }
      }
    }

    if (dataWidth === 15) {   // pre-Children 15-col layout -> needs Children inserted
      sh.insertColumnAfter(8);                        // after 'Guests'
      sh.getRange(1, 9).setValue('Children');
      if (dataRows > 0) sh.getRange(2, 9, dataRows, 1).setValue(0);
    }

    // Canonical header (fixes any drift such as a missing 'R&R makes').
    sh.getRange(1, 1, 1, LEDGER_HEADERS.length).setValues([LEDGER_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  Logger.log('Ledgers repaired.');
}

// Repair tool: clear any stray full-column checkboxes/content below a queue tab's real
// entries (a full-column checkbox inflates getLastRow() and makes appends land far down).
// Safe to re-run.
function repairQueueTabs() {
  const ss = ledgerSS_();
  ensureQueueTabs_(ss);
  [QUEUE_TABS.VIATOR_NOSHOW, QUEUE_TABS.GYG_NOSHOW, QUEUE_TABS.GURUWALK].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    const last = Math.max(QUEUE_HEADER_ROW, lastQueueRow_(sh));
    const max = sh.getMaxRows();
    if (max > last) {
      // Wipe stray checkboxes/content below the real entries.
      sh.getRange(last + 1, 1, max - last, sh.getMaxColumns())
        .clearContent().clearDataValidations();
    }
  });
  Logger.log('Queue tabs repaired.');
}

// Ensure each queue tab has the 3-part layout (mirroring the Control sheet's phone controls):
//   row 1  [ Clear button label | checkbox | status ]
//   row 2  headers
//   row 3+ entries
// Ticking the row-1 checkbox clears every entry (once the info has been entered on the
// platform). Safe to re-run: an existing tab is upgraded without losing entries.
function ensureQueueTabs_(ss) {
  ss = ss || ledgerSS_();
  const mk = (name, headers, label) => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
    } else if (String(sh.getRange(QUEUE_HEADER_ROW, 1).getValue() || '') !== headers[0]) {
      // Old layout (headers on row 1): push everything down one row.
      sh.insertRowBefore(1);
    }
    // Button row (always rewritten; cheap and self-healing).
    sh.getRange(QUEUE_BUTTON_ROW, 1, 1, 3)
      .setValues([[label, false, 'Tick the box after entering these on the platform']]);
    sh.getRange(QUEUE_BUTTON_ROW, 2).insertCheckboxes();
    sh.getRange(QUEUE_BUTTON_ROW, 1, 1, 3)
      .setFontWeight('bold').setBackground('#fde68a').setFontColor('#7c2d12');
    sh.getRange(QUEUE_HEADER_ROW, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#2563eb').setFontColor('#ffffff');
    sh.setFrozenRows(QUEUE_HEADER_ROW);
    // NOTE: checkboxes are inserted per appended row, never for a whole
    // column — a full-column checkbox makes getLastRow() = max rows.
    return sh;
  };
  mk(QUEUE_TABS.VIATOR_NOSHOW, NOSHOW_HEADERS, 'CLEAR — after marking these no-shows in Viator');
  mk(QUEUE_TABS.GYG_NOSHOW, NOSHOW_HEADERS, 'CLEAR — after marking these no-shows in GetYourGuide');
  mk(QUEUE_TABS.GURUWALK, GURUWALK_HEADERS, 'CLEAR — after reporting these check-ins in GuruWalk');
}


// Run once: install the on-edit trigger on the LEDGER spreadsheet so the row-1 "CLEAR"
// checkboxes work. (Triggers are per-spreadsheet, and the ledger is a different file from
// the Control sheet.)
function setupLedgerControls() {
  const ss = ledgerSS_();
  ensureQueueTabs_(ss);
  const exists = ScriptApp.getProjectTriggers().some(t =>
    t.getHandlerFunction() === 'handleLedgerEdit');
  if (!exists) {
    ScriptApp.newTrigger('handleLedgerEdit').forSpreadsheet(ss).onEdit().create();
  }
  Logger.log('Ledger queue controls ready: ' + ss.getUrl());
}

// Installable on-edit handler for the ledger's queue-tab CLEAR buttons.
function handleLedgerEdit(e) {
  try {
    if (!e || !e.range) return;
    const sh = e.range.getSheet();
    const name = sh.getName();
    if (Object.values(QUEUE_TABS).indexOf(name) === -1) return;
    if (e.range.getRow() !== QUEUE_BUTTON_ROW || e.range.getColumn() !== 2) return;
    if (e.range.getValue() !== true) return;

    const lock = LockService.getScriptLock();
    if (!lock.tryLock(5000)) {
      sh.getRange(QUEUE_BUTTON_ROW, 3).setValue('Busy — try again in a moment');
      e.range.setValue(false);
      return;
    }
    try {
      const last = lastQueueRow_(sh);
      const n = Math.max(0, last - QUEUE_HEADER_ROW);
      if (n > 0) {
        sh.getRange(QUEUE_FIRST_DATA_ROW, 1, n, sh.getMaxColumns())
          .clearContent().clearDataValidations();
      }
      sh.getRange(QUEUE_BUTTON_ROW, 3).setValue(
        'Cleared ' + n + ' entr' + (n === 1 ? 'y' : 'ies') + ' — ' +
        Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm'));
    } catch (err) {
      sh.getRange(QUEUE_BUTTON_ROW, 3).setValue('Error: ' + String(err).slice(0, 80));
      console.error('handleLedgerEdit: ' + err);
    } finally {
      e.range.setValue(false);      // script writes never re-fire onEdit
      lock.releaseLock();
    }
  } catch (outer) {
    console.error('handleLedgerEdit outer: ' + outer);
  }
}

// Main entry point — run on a time trigger (hourly).
function updateManagementQueues() {
  safeTriggerRun_('updateManagementQueues', updateManagementQueuesCore_);
}

// The hourly background job. Under one lock it runs each queue/reconcile step within a
// wall-clock budget, so a slow cycle always returns before the ~6-min hard kill.
function updateManagementQueuesCore_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  // Budget the run so it ALWAYS returns before the ~6-min hard kill. Each step is
  // idempotent and rebuilt hourly, so skipping the tail of a slow (Google-I/O
  // stalled) cycle just defers that work to the next run — never a failure email.
  __RRX = { qRun: true };                      // fresh per-run memo; qRun enables the
                                               // heavy-read memoisation only in THIS
                                               // background job (the poll never sets it,
                                               // so a read-after-write there stays fresh).
  QUEUES_DEADLINE_ = Date.now() + PORTAL.QUEUES_BUDGET_MS;
  const step = (fn) => { if (queuesHaveTimeLeft_()) fn(); };
  try {
    ensureQueueTabs_();
    step(reconcilePortalFeed_);      // keep the feed's check-ins and the ledger honest
    step(syncFeedGuides_);           // keep the feed's Guide column in step with the schedule
    step(updateNoShowQueues_);
    step(updateGuruwalkCheckinQueue_);
    step(rebuildUnassignedLedger_);
    step(syncLedgerHistory_);        // booking-driven roster of every tour -> Ledger History tab
    markHealthEvent_('HB_QUEUES');
    step(updateControlHealth_);
  } finally {
    lock.releaseLock();
  }
}

// Wall-clock deadline for the current updateManagementQueues run (0 = unset).
var QUEUES_DEADLINE_ = 0;
function queuesHaveTimeLeft_() { return !QUEUES_DEADLINE_ || Date.now() < QUEUES_DEADLINE_; }

// All check-in keys across every guide tab: "bookingId|dateKey" -> guide (+ detail).
// Memoised per-run (__RRX): the hourly queue build reads this a few times (reconcile,
// no-show, GuruWalk) with no guide-ledger write between them, so one read serves them all.
function readAllCheckins_() {
  if (__RRX.qRun && __RRX.checkins) return __RRX.checkins;
  const ss = ledgerSS_();
  const out = {};
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    if (name === 'Rates' || name === 'Unassigned') return;
    if (Object.values(QUEUE_TABS).indexOf(name) !== -1) return;
    if (sh.getLastRow() < 2) return;
    const header = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    if (header[7] !== 'Guests') return;   // not a guide ledger tab
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, LEDGER_HEADERS.length).getValues();
    v.forEach(r => {
      const bookingId = String(r[LEDGER_BOOKINGID_COL] || '').trim();
      const dateKey = toDateKey_(r[0]);
      if (!bookingId || !dateKey) return;
      out[bookingId + '|' + dateKey] = {
        guide: name,
        source: String(r[LEDGER_SOURCE_COL] || ''),
        checkedIn: Number(r[LEDGER_CHECKEDIN_COL] || 0),
        // Format if the ledger cell holds a real Date (Sheets stores it as one):
        // String(Date) would leak "Thu Aug 06 2026 12:56:00 GMT+0200 (…)" into the
        // GuruWalk queue's "Checked-in at". A plain string passes through as-is.
        updated: (r[LEDGER_UPDATED_COL] instanceof Date)
          ? Utilities.formatDate(r[LEDGER_UPDATED_COL], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
          : String(r[LEDGER_UPDATED_COL] || ''),
        time: String(r[2] || ''),
        language: String(r[3] || ''),
        booking: String(r[4] || ''),
        guests: Number(r[7] || 0),
        children: Number(r[8] || 0)
      };
    });
  });
  if (__RRX.qRun) __RRX.checkins = out;
  return out;
}

// Completed bookings from the BookingSheet's hidden Completed Log tab. Memoised per-run
// (__RRX): the hourly queue build reads it a few times (unassigned, no-show, GuruWalk) and
// only the booking project writes it, so one read serves the whole run.
function readCompletedLog_() {
  if (__RRX.qRun && __RRX.completedLog) return __RRX.completedLog;
  const out = [];
  if (__RRX.qRun) __RRX.completedLog = out;   // cache now; a mid-read failure still memoises what we have
  try {
    const sh = bookingSS_().getSheetByName('Completed Log');
    if (!sh || sh.getLastRow() < 2) return out;
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues();
    v.forEach(r => {
      const bookingId = String(r[9] || '').trim();
      const dateKey = toDateKey_(r[0]);
      if (!bookingId || !dateKey) return;
      out.push({
        // normTime24_ handles a Date-coerced cell; String() would produce
        // "Sat Dec 30 1899 11:00:00 GMT…" and silently break shift matching.
        dateKey, time: normTime24_(r[1]), language: String(r[2] || ''),
        name: String(r[3] || ''), phone: String(r[4] || ''),
        adults: Number(r[5] || 0), children: Number(r[6] || 0),
        source: String(r[7] || ''), income: Number(r[8] || 0),
        bookingId, notes: String(r[10] || '')
      });
    });
  } catch (e) { /* BookingSheet unreachable: skip this cycle */ }
  return out;
}

// Which guide was assigned to a given completed booking's shift.
function guideForShift_(schedule, dateKey, time, language, isPrivate, isSf) {
  const minutes = timeToMinutes_(normTime24_(time));
  const hit = schedule.find(s =>
    s.dateKey === dateKey && s.minutes === minutes &&
    sameName_(s.language, language) && !!s.sfExt === !!isSf && !!s.private === !!isPrivate);
  if (hit && hit.assigned.length) return hit.assigned.join(', ');
  if (hit && hit.cleared) return '';   // manager explicitly cleared this slot -> genuinely nobody
  // No grid assignment: fall back to the weekly default so the management queues
  // attribute the SAME recurring guide the portal already shows. Without this a
  // tour staffed only by the weekly pattern (e.g. the weekday English slots that
  // are never hand-assigned) would show blank here and get mis-flagged as
  // "ran with no guide". Private shifts have no weekly default.
  return weeklyDefaultGuide_(dateKey, time, language, isSf, isPrivate);
}

// Fill the Viator + GYG no-show queues: a completed booking with no check-in (or a
// checked-in count of 0) that the manager must still mark as a no-show on that OTA.
// Idempotent — keyed by Booking ID | date, so existing rows (and their Done checkbox) are
// never recreated.
function updateNoShowQueues_() {
  const ss = ledgerSS_();
  const checkins = readAllCheckins_();
  const completed = readCompletedLog_();
  let schedule = [];
  try { schedule = readSchedule_(); } catch (e) { /* guide column left blank */ }

  const targets = {
    'viator': ss.getSheetByName(QUEUE_TABS.VIATOR_NOSHOW),
    'getyourguide': ss.getSheetByName(QUEUE_TABS.GYG_NOSHOW)
  };

  // Existing keys so completed/pending rows are never recreated.
  const existing = {};
  Object.keys(targets).forEach(k => {
    const sh = targets[k];
    existing[k] = new Set();
    if (!sh) return;
    const last = lastQueueRow_(sh);
    if (last < QUEUE_FIRST_DATA_ROW) return;
    const v = sh.getRange(QUEUE_FIRST_DATA_ROW, 1, last - QUEUE_HEADER_ROW, NOSHOW_HEADERS.length).getValues();
    v.forEach(r => {
      if (String(r[4] || '').trim()) existing[k].add(String(r[4] || '') + '|' + toDateKey_(r[0]));
    });
  });

  const newRows = { 'viator': [], 'getyourguide': [] };
  completed.forEach(b => {
    let srcKey = String(b.source || '').trim().toLowerCase();
    if (srcKey === 'gyg') srcKey = 'getyourguide';      // 2nd GYG account -> same no-show queue
    if (!targets[srcKey]) return;                       // only Viator + GYG queues
    const key = b.bookingId + '|' + b.dateKey;
    // Checked in with >0 guests -> someone came, not a no-show. But a check-in of
    // ZERO (the guide confirmed nobody showed) IS a no-show the manager must still
    // report on the OTA — so it must NOT be treated as "handled" and skipped.
    if (checkins[key] && Number(checkins[key].checkedIn || 0) > 0) return;
    if (existing[srcKey].has(key)) return;              // already queued
    existing[srcKey].add(key);
    const isSf = isSfExtSource_(b.source);
    const isPriv = !isSf && /privat/i.test(b.notes || '');
    newRows[srcKey].push([
      b.dateKey, b.time, b.language, b.source, b.bookingId, b.name,
      b.adults, b.children,
      guideForShift_(schedule, b.dateKey, b.time, b.language, isPriv, isSf),
      isPriv ? 'Yes' : '', 'Not checked in', false, '', ''
    ]);
  });

  Object.keys(newRows).forEach(k => {
    const rows = newRows[k], sh = targets[k];
    if (!sh || !rows.length) return;
    const start = Math.max(QUEUE_FIRST_DATA_ROW, lastQueueRow_(sh) + 1);
    sh.getRange(start, 1, rows.length, NOSHOW_HEADERS.length).setValues(rows);
    sh.getRange(start, 12, rows.length, 1).insertCheckboxes();
  });
}

// Fill the GuruWalk check-in queue: GuruWalk tours the guide checked people in on, which
// management must report on the GuruWalk platform within 48h of the tour. Idempotent by
// Booking ID | date.
function updateGuruwalkCheckinQueue_() {
  const ss = ledgerSS_();
  ensureQueueTabs_(ss);
  const sh = ss.getSheetByName(QUEUE_TABS.GURUWALK);
  const checkins = readAllCheckins_();
  const completed = readCompletedLog_();

  // Already-queued keys (skip blanks / phantom rows).
  const existing = new Set();
  const lastG = lastQueueRow_(sh);
  if (lastG >= QUEUE_FIRST_DATA_ROW) {
    const v = sh.getRange(QUEUE_FIRST_DATA_ROW, 1, lastG - QUEUE_HEADER_ROW, GURUWALK_HEADERS.length).getValues();
    v.forEach(r => {
      if (String(r[GW_BOOKINGID] || '').trim()) existing.add(String(r[GW_BOOKINGID]) + '|' + toDateKey_(r[0]));
    });
  }

  const rows = [];
  const add = (dateKey, time, language, bookingId, guest, booked, checkedIn, children, guide, checkedAt) => {
    const key = bookingId + '|' + dateKey;
    if (!bookingId || existing.has(key)) return;
    existing.add(key);
    rows.push([
      dateKey, time, language, bookingId, guest, booked, checkedIn,
      attendanceLabel_(booked, checkedIn), children, guide, checkedAt,
      guruwalkDeadline_(dateKey, time), false, '', ''
    ]);
  };

  // 1. Guide-checked GuruWalk bookings -> All / Some.
  Object.keys(checkins).forEach(key => {
    const c = checkins[key];
    if (!/guruwalk/i.test(c.source)) return;
    const parts = key.split('|');
    add(parts[1], c.time, c.language, parts[0], c.booking, c.guests, c.checkedIn, c.children, c.guide, c.updated);
  });

  // 2. Completed GuruWalk bookings with NO check-in -> None (no-show).
  //    Managers still report these (mark as no-show so no commission is owed).
  let schedule = [];
  try { schedule = readSchedule_(); } catch (e) { /* guide left blank */ }
  completed.forEach(b => {
    if (!/guruwalk/i.test(b.source)) return;
    if (checkins[b.bookingId + '|' + b.dateKey]) return;   // handled in pass 1
    const isPriv = /privat/i.test(b.notes || '');   // GuruWalk is never the SF product
    add(b.dateKey, b.time, b.language, b.bookingId, b.name, b.adults, 0, b.children,
        guideForShift_(schedule, b.dateKey, b.time, b.language, isPriv, false), '');
  });

  if (rows.length) {
    const start = Math.max(QUEUE_FIRST_DATA_ROW, lastQueueRow_(sh) + 1);
    sh.getRange(start, 1, rows.length, GURUWALK_HEADERS.length).setValues(rows);
    sh.getRange(start, GW_REPORTED + 1, rows.length, 1).insertCheckboxes();
  }
}

// Tour start + 48 h, formatted for managers.
function guruwalkDeadline_(dateKey, timeLabel) {
  const minutes = timeToMinutes_(normTime24_(timeLabel));
  const d = new Date(dateKey + 'T12:00:00');
  d.setHours(0, 0, 0, 0);
  const start = new Date(d.getTime() + Math.max(0, minutes) * 60000);
  const deadline = new Date(start.getTime() + 48 * 3600000);
  return Utilities.formatDate(deadline, 'Europe/Madrid', 'yyyy-MM-dd HH:mm');
}

/******************************************************
 * 10B. MANAGER HEALTH DASHBOARD  (Control tab, A1:B14)
 *
 * A phone-glanceable status block. Refreshed by updateManagementQueues
 * (hourly) and by makeSchedule. Timestamps come from script
 * properties written by the functions themselves; counters are recomputed
 * live. The Mobile Controls block lives at N2:P12 on the same tab.
 ******************************************************/

// Stamp a Script Property with "now" (e.g. HB_QUEUES), for the health dashboard heartbeats.
function markHealthEvent_(key) {
  try {
    PropertiesService.getScriptProperties().setProperty(
      key, Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm'));
  } catch (e) { /* ignore */ }
}

// Rewrite the manager SYSTEM HEALTH block on the Control tab: heartbeats (booking run,
// schedule, queues, self-test), live counters (unassigned tours, pending queues, recent
// errors), and the automatic-scheduling toggle. Best-effort — never throws.
function updateControlHealth_() {
  try {
    const control = control_();
    let sh = control.getSheetByName('Control');
    if (!sh) sh = control.insertSheet('Control');
    const props = PropertiesService.getScriptProperties();

    // Booking heartbeat straight from the BookingSheet's Status tab.
    let bookingBeat = '(no Status tab)';
    try {
      const st = bookingSS_().getSheetByName('Status');
      if (st) bookingBeat = readStampCell_(st.getRange(1, 2).getValue()).text || '(empty)';
    } catch (e) { bookingBeat = 'BookingSheet unreachable'; }

    // Live counters.
    let unassigned = 0, pendingGuru = 0, pendingNoShows = 0, openErrors = 0;
    try {
      // Rows on the Unassigned tab = tours that already RAN with no guide.
      const u = ledgerSS_().getSheetByName('Unassigned');
      if (u) unassigned = Math.max(0, lastDataRow_(u) - 2);   // title + header rows
    } catch (e) { /* leave 0 */ }
    try {
      const ss = ledgerSS_();
      const g = ss.getSheetByName(QUEUE_TABS.GURUWALK);
      if (g) {
        const lastG = lastQueueRow_(g);
        if (lastG >= QUEUE_FIRST_DATA_ROW) {
          g.getRange(QUEUE_FIRST_DATA_ROW, 1, lastG - QUEUE_HEADER_ROW, GURUWALK_HEADERS.length).getValues()
            .forEach(r => { if (String(r[GW_BOOKINGID] || '').trim() && r[GW_REPORTED] !== true) pendingGuru++; });
        }
      }
      [QUEUE_TABS.VIATOR_NOSHOW, QUEUE_TABS.GYG_NOSHOW].forEach(name => {
        const q = ss.getSheetByName(name);
        if (!q) return;
        const lastQ = lastQueueRow_(q);
        if (lastQ < QUEUE_FIRST_DATA_ROW) return;
        q.getRange(QUEUE_FIRST_DATA_ROW, 1, lastQ - QUEUE_HEADER_ROW, NOSHOW_HEADERS.length).getValues()
          .forEach(r => { if (String(r[4] || '').trim() && r[11] !== true) pendingNoShows++; });
      });
    } catch (e) { /* leave 0 */ }
    try {
      const errSh = control.getSheetByName('Errors');
      if (errSh && errSh.getLastRow() > 1) {
        const n = Math.min(50, errSh.getLastRow() - 1);
        const cutoff = Date.now() - 48 * 3600000;
        // Errors are written NEWEST-ON-TOP (row 2 down), so the most recent n rows
        // are the first n after the header.
        errSh.getRange(2, 1, n, 1).getValues()
          .forEach(r => { if (r[0] instanceof Date && r[0].getTime() > cutoff) openErrors++; });
      }
    } catch (e) { /* leave 0 */ }

    let autoOn = true;
    try { autoOn = String(props.getProperty('AUTO_SCHEDULE') || 'ON').toUpperCase() !== 'OFF'; } catch (e) {}

    // Guide portal (info@ primary) liveness — a live ping so a primary-only break shows
    // here (guides stay up on the failover backup, but slower). Dashboard-only, no email.
    let portalStat = '(not checked)';
    try { const s = primaryPortalStatus_(); portalStat = (s.ok ? '✅ ' : '⚠ ') + s.detail; } catch (e) { portalStat = '⚠ check failed'; }

    const rows = [
      ['SYSTEM HEALTH', 'Updated ' + Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm')],
      ['Automatic scheduling (tick = ON)', ''],   // col B becomes a live checkbox below
      ['Guide portal (info@) now', portalStat],
      ['Booking system last run', bookingBeat],
      ['Last schedule generation', props.getProperty('HB_SCHEDULE') || '(never)'],
      ['Last queue/ledger refresh', props.getProperty('HB_QUEUES') || '(never)'],
      ['Last daily self-test', props.getProperty('HB_SELFTEST') || '(never)'],
      ['Tours that ran with NO guide (14d)', unassigned],
      ['Pending GuruWalk check-ins', pendingGuru],
      ['Pending OTA no-shows', pendingNoShows],
      ['Schedule errors (last 48h)', openErrors],
      ['', ''],
      ['How to read this', 'All timestamps should be recent. Non-zero pending ' +
        'counts = open the Guide_Ledger_v1 queue tabs. Errors = Control sheet ' +
        'Errors tab. Full diagnosis: systemStatus (BookingSheet editor).']
    ];
    // Health block sits BELOW the functions block (which is top-left at A1),
    // separated by one gap row. Position tracks the functions block size.
    const healthFirstRow = MC.FIRST_ACTION_ROW + mcActions_().length + 1;
    // Clear everything from the gap row down to the last used row (A:C), so any
    // stray/duplicate health block left below by an earlier layout is removed.
    // Rows above (the functions block) are never touched.
    const clearTo = Math.max(sh.getLastRow(), healthFirstRow + rows.length + 2);
    sh.getRange(healthFirstRow - 1, 1, clearTo - healthFirstRow + 2, 3).clearContent();
    sh.getRange(healthFirstRow, 1, rows.length, 2).setValues(rows);
    sh.getRange(healthFirstRow, 1, 1, 2).setFontWeight('bold').setBackground('#2563eb').setFontColor('#ffffff');
    sh.getRange(healthFirstRow + 1, 1, rows.length - 1, 1).setFontWeight('bold');
    // The "Automatic scheduling" row (index 1) is a LIVE toggle: a real checkbox in
    // col B (ticked = ON) that the manager flips, plus the state text in col C. The
    // onEdit handler (handleMobileControlsEdit) writes AUTO_SCHEDULE from the tick.
    const autoRow = healthFirstRow + 1;
    sh.getRange(autoRow, MC.COL_RUN).insertCheckboxes();
    sh.getRange(autoRow, MC.COL_RUN).setValue(!!autoOn);
    sh.getRange(autoRow, MC.COL_STATUS).setValue(autoOn ? 'ON' : 'OFF — manual only');
    sh.setColumnWidth(1, 300);
    sh.setColumnWidth(2, 150);
  } catch (e) { console.log('updateControlHealth_: ' + e); }
}


/******************************************************
 * 10B. PRE-FLIGHT HEALTH CHECK  (watchdog: catch "about to break" before it does)
 ******************************************************/

// Where a critical-failure alarm goes (same inbox as the other alerts).
const SYSTEM_ALERT_TO = UNSTAFFED_ALERT_TO;

// The watchdog's checklist — the things whose failure actually takes the system down. Each
// is READ-ONLY + best-effort and returns {name, critical, ok, detail}. A `critical` failure
// is one the system cannot self-heal and that needs a human now; non-critical ones show on
// the health dashboard but never email. This is the single source of truth for "what to
// check before things break" — add a check here when you learn a new failure mode.
function preflightCheck_() {
  const BOOKING_STALE_MIN = 180;   // booking system polls often; a 3h gap = it stalled
  const BACKUP_STALE_DAYS = 8;     // weekly backup -> something within ~8 days must exist
  const MAX_ERRORS_48H = 50;       // a spike above this is worth a look (warn, not critical)
  const checks = [];
  const add = (name, critical, test) => {
    try { const r = test() || {}; checks.push({ name: name, critical: critical, ok: !!r.ok, detail: r.detail || '' }); }
    catch (e) { checks.push({ name: name, critical: critical, ok: false, detail: 'check threw: ' + e }); }
  };

  // Dates/cutoffs silently break if the project timezone drifts.
  add('timezone is Europe/Madrid', true, function () {
    const tz = Session.getScriptTimeZone();
    return { ok: tz === 'Europe/Madrid' || sameUtcOffset_(tz, 'Europe/Madrid'), detail: 'tz=' + tz };
  });

  // The booking system writes a heartbeat to its Status tab each run; a stale one = emails
  // stopped processing (quota, a throw, a missing trigger).
  add('booking system heartbeat fresh', true, function () {
    const st = bookingSS_().getSheetByName('Status');
    if (!st) return { ok: false, detail: 'no Status tab on the BookingSheet' };
    const stamp = readStampCell_(st.getRange(1, 2).getValue());
    if (!stamp.date) return { ok: false, detail: 'Status timestamp unreadable' };
    const ageMin = Math.round((Date.now() - stamp.date.getTime()) / 60000);
    return { ok: ageMin <= BOOKING_STALE_MIN, detail: 'last run ' + ageMin + ' min ago (limit ' + BOOKING_STALE_MIN + ')' };
  });

  // The money record must be reachable and shaped like a ledger.
  add('ledger reachable with guide tabs', true, function () {
    const ss = ledgerSS_();
    const guideTabs = ss.getSheets().filter(isLedgerGuideTabForHistory_).length;
    return { ok: guideTabs > 0, detail: guideTabs + ' guide ledger tab(s)' };
  });

  // The portal reads bookings from the Portal Feed; if it's gone the portal shows nothing.
  add('Portal Feed reachable', true, function () {
    const sh = bookingSS_().getSheetByName('Portal Feed');
    if (!sh) return { ok: false, detail: 'no Portal Feed tab' };
    const head = sh.getRange(1, 1, 1, 3).getDisplayValues()[0];
    return { ok: String(head[0]).toLowerCase() === 'date', detail: 'rows=' + Math.max(0, sh.getLastRow() - 1) };
  });

  // A recent backup must exist — the whole point of fail-proofing is the restore point.
  add('a backup exists in the last ' + BACKUP_STALE_DAYS + ' days', true, function () {
    const cutoff = Date.now() - BACKUP_STALE_DAYS * 86400000;
    let newest = 0;
    const it = ledgerBackupFolder_().getFiles();
    while (it.hasNext()) { const t = it.next().getDateCreated().getTime(); if (t > newest) newest = t; }
    return { ok: newest > cutoff, detail: newest ? ('newest ' + Math.round((Date.now() - newest) / 86400000) + ' days old') : 'no backups found' };
  });

  // Each booking id must appear on at most one active Portal Feed row — a duplicate is data
  // corruption that double-counts a tour.
  add('no duplicate active booking ids', true, function () {
    const sh = bookingSS_().getSheetByName('Portal Feed');
    if (!sh || sh.getLastRow() < 2) return { ok: true, detail: 'empty' };
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, 16).getValues();
    const seen = {}, dups = [];
    v.forEach(function (r) {
      if (String(r[15] || '').trim().toLowerCase() === 'shift') return;   // P = Type: placeholder, not a booking
      const id = String(r[9] || '').trim();                               // J = Booking ID
      if (!id) return;
      if (seen[id]) { if (dups.indexOf(id) === -1) dups.push(id); } else seen[id] = true;
    });
    return { ok: dups.length === 0, detail: dups.length ? ('duplicates: ' + dups.slice(0, 10).join(', ')) : 'none' };
  });

  // An error spike is informative, not fatal — surfaced, never emailed.
  add('errors in last 48h under ' + MAX_ERRORS_48H, false, function () {
    const errSh = control_().getSheetByName('Errors');
    if (!errSh || errSh.getLastRow() < 2) return { ok: true, detail: '0' };
    const n = Math.min(200, errSh.getLastRow() - 1);
    const cutoff = Date.now() - 48 * 3600000;
    let count = 0;
    // Errors are written NEWEST-ON-TOP (row 2 down).
    errSh.getRange(2, 1, n, 1).getValues()
      .forEach(function (r) { if (r[0] instanceof Date && r[0].getTime() > cutoff) count++; });
    return { ok: count < MAX_ERRORS_48H, detail: count + ' in 48h' };
  });

  // The portal goes stale if its 5-minute feed rebuild trigger is gone (informative).
  add('portal feed-rebuild trigger installed', false, function () {
    const has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'rebuildNearFuturePortalFeed_'; });
    return { ok: has, detail: has ? 'yes' : 'MISSING — run installNearFutureFeedTrigger' };
  });

  // The info@ primary deployment guides actually hit is responding. WARN not critical:
  // client failover keeps guides working on the backup, so a primary outage is degraded
  // (slower), not down — surfaced here + on the dashboard, never emailed (owner's choice).
  add('guide portal (info@) primary responding', false, function () {
    return primaryPortalStatus_();
  });

  const criticalFails = checks.filter(function (c) { return c.critical && !c.ok; });
  return { ok: criticalFails.length === 0, checks: checks, criticalFails: criticalFails };
}

// Daily watchdog (scheduled). Runs the pre-flight, refreshes the health dashboard, and emails
// management ONLY when the set of CRITICAL failures changes to a new non-empty set — so a new
// break alerts once, a persisting one doesn't re-spam, and a cleared one re-arms. Best-effort.
function dailyHealthCheck() {
  __RRX = {};
  let r; try { r = preflightCheck_(); } catch (e) { r = { ok: false, checks: [], criticalFails: [{ name: 'preflight', detail: String(e) }] }; }
  try { updateControlHealth_(); } catch (e) { /* dashboard is best-effort */ }
  markHealthEvent_('HB_PREFLIGHT');

  const props = PropertiesService.getScriptProperties();
  const sig = r.criticalFails.map(function (c) { return c.name; }).sort().join(',');
  const prev = props.getProperty('PREFLIGHT_ALERT_SIG') || '';
  try {
    if (sig && sig !== prev) {
      MailApp.sendEmail({
        to: SYSTEM_ALERT_TO,
        subject: '⚠️ R&R system health: ' + r.criticalFails.length + ' critical check(s) failing',
        body: r.criticalFails.map(function (c) { return '• ' + c.name + ' — ' + c.detail; }).join('\n') +
              '\n\nFull detail: run fullSystemTest() (Control editor) or systemStatus() (BookingSheet editor).'
      });
      props.setProperty('PREFLIGHT_ALERT_SIG', sig);
    } else if (!sig) {
      props.setProperty('PREFLIGHT_ALERT_SIG', '');   // all clear -> re-arm
    }
  } catch (e) { console.log('dailyHealthCheck alert: ' + e); }
  return r;
}

// Run the pre-flight now and print a PASS/FAIL report (no email). Use before/after a change.
function runPreflightNow() {
  const r = preflightCheck_();
  console.log('PRE-FLIGHT: ' + (r.ok ? 'ALL CRITICAL CHECKS PASS' : r.criticalFails.length + ' CRITICAL FAILURE(S)'));
  r.checks.forEach(function (c) {
    console.log((c.ok ? 'PASS ' : (c.critical ? 'FAIL ' : 'WARN ')) + c.name + '  —  ' + c.detail);
  });
  return r;
}

// Install the daily watchdog (~07:00, so a problem is in the inbox first thing). Run ONCE.
function installHealthCheckTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'dailyHealthCheck') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyHealthCheck').timeBased().everyDays(1).atHour(7).create();
  return 'Daily system health check installed (~07:00). It emails ' + SYSTEM_ALERT_TO + ' only when a critical check newly fails.';
}


/******************************************************
 * 11. MONTHLY LEDGER ARCHIVE
 *
 * Time trigger: monthly, day 1, 02:00-03:00.
 * Copies Guide_Ledger_v1 to "YYYY_MM_Guide_Ledger_v1" (previous month) in the
 * same folder, then clears data rows from every tab except Rates so the live
 * ledger starts the month empty. Idempotent via LAST_LEDGER_ARCHIVE property.
 ******************************************************/

function archiveLedgerMonthly() {
  safeTriggerRun_('archiveLedgerMonthly', archiveLedgerMonthlyCore_);
}

function archiveLedgerMonthlyCore_() {
  const props = PropertiesService.getScriptProperties();
  const now = new Date();
  const prev = new Date(now.getFullYear(), now.getMonth() - 1, 15);
  const stamp = Utilities.formatDate(prev, 'Europe/Madrid', 'yyyy_MM');
  if (props.getProperty('LAST_LEDGER_ARCHIVE') === stamp) return;   // already archived

  const ss = ledgerSS_();

  // Freeze the month's balances into the Rates > Summary block BEFORE copying, so
  // the archived copy carries this month's final totals (and the live Rates tab,
  // which survives the clear, is current too). The summary is otherwise only
  // recomputed on demand, so without this the archive would show stale numbers.
  try { writeRatesSummary_(ss); } catch (e) { Logger.log('writeRatesSummary_ before archive failed: ' + e); }
  SpreadsheetApp.flush();   // make sure the summary is written before the copy is taken

  const file = DriveApp.getFileById(ss.getId());
  const name = stamp + '_' + PORTAL.LEDGER_NAME;
  let folder;
  try { folder = DriveApp.getFolderById(PORTAL.LEDGER_FOLDER_ID); }
  catch (e) { folder = DriveApp.getRootFolder(); }
  file.makeCopy(name, folder);

  // Clear data rows (keep headers) everywhere except Rates.
  ss.getSheets().forEach(sh => {
    const nm = sh.getName();
    if (nm === 'Rates') return;
    // Queue tabs keep their button row + headers; guide tabs keep headers.
    const firstData = Object.values(QUEUE_TABS).indexOf(nm) !== -1 ? QUEUE_FIRST_DATA_ROW : 2;
    if (sh.getLastRow() >= firstData) {
      sh.getRange(firstData, 1, sh.getLastRow() - firstData + 1, sh.getMaxColumns()).clearContent();
    }
  });

  props.setProperty('LAST_LEDGER_ARCHIVE', stamp);
  // No email: the Control health dashboard shows the last archive instead.
  markHealthEvent_('HB_ARCHIVE');
  Logger.log('Ledger archived to "' + name + '" and cleared for the new month.');
}


/******************************************************
 * 12. QUEUE ACCEPTANCE TEST (idempotency)
 *
 * Runs updateManagementQueues twice and verifies the second run adds no rows.
 ******************************************************/

function testQueueIdempotency() {
  const ss = ledgerSS_();
  ensureQueueTabs_(ss);
  const count = () => [QUEUE_TABS.VIATOR_NOSHOW, QUEUE_TABS.GYG_NOSHOW, QUEUE_TABS.GURUWALK, 'Unassigned']
    .map(n => { const s = ss.getSheetByName(n); return s ? lastDataRow_(s) : 0; });

  updateManagementQueues();
  const first = count();
  updateManagementQueues();
  const second = count();

  const stable = JSON.stringify(first) === JSON.stringify(second);
  console.log('Queue rows after run 1: ' + first + ' | after run 2: ' + second +
              ' -> ' + (stable ? 'PASS (idempotent)' : 'FAIL (duplicates added)'));
  return stable;
}


/******************************************************
 * 13. FULL SYSTEM TEST  (read-only, safe any time)
 *
 * Run fullSystemTest() from the Control project editor. It checks every
 * component end to end and prints a PASS/FAIL/WARN report. It writes
 * NOTHING except the health dashboard, so it is safe to run in production
 * at any moment, including mid-tour.
 ******************************************************/

function fullSystemTest() {
  const R = [];
  const ok   = (m, d) => R.push(['PASS', m, d || '']);
  const bad  = (m, d) => R.push(['FAIL', m, d || '']);
  const warn = (m, d) => R.push(['WARN', m, d || '']);

  /* --- 1. Configuration --- */
  try {
    const tz = Session.getScriptTimeZone();
    if (tz === 'Europe/Madrid') ok('Timezone Europe/Madrid');
    else if (sameUtcOffset_(tz, 'Europe/Madrid')) {
      warn('Timezone is ' + tz + ' (same clock as Madrid, no data impact)',
           'set Project Settings > Time zone to Europe/Madrid for consistency');
    } else {
      bad('Timezone is ' + tz + ' — different offset to Madrid',
          'Project Settings > Time zone must be Europe/Madrid');
    }
  } catch (e) { bad('Timezone unreadable', e); }

  const props = PropertiesService.getScriptProperties();
  ['LEDGER_ID', 'BOOKING_WEBAPP_URL', 'ADMIN_KEY'].forEach(k => {
    props.getProperty(k) ? ok('Script property ' + k + ' set')
                         : warn('Script property ' + k + ' MISSING',
                                k === 'LEDGER_ID' ? 'run setupLedger' : 'phone booking controls will not work');
  });
  if (tokenSecret_().indexOf('CHANGE_ME') === 0) {
    warn('TOKEN_SECRET is still the placeholder — login tokens are forgeable',
         'run setTokenSecret(\'a-long-random-string\') so the key lives outside the public repo');
  } else { ok('TOKEN_SECRET customised (from Script Properties)'); }

  /* --- 2. Spreadsheets + tabs --- */
  let control, booking, ledger;
  try { control = control_(); ok('Control sheet reachable'); } catch (e) { bad('Control sheet unreachable', e); }
  try { booking = bookingSS_(); ok('BookingSheet reachable'); } catch (e) { bad('BookingSheet unreachable', e); }
  try { ledger = ledgerSS_(); ok('Ledger reachable'); } catch (e) { bad('Ledger unreachable', e); }

  if (control) {
    ['Guides', 'Weekly_Schedule', 'Control'].forEach(t =>
      control.getSheetByName(t) ? ok('Control tab "' + t + '"') : bad('Control tab "' + t + '" MISSING'));
    const grids = control.getSheets().filter(s => s.getName().indexOf('Schedule_') === 0);
    grids.length ? ok('Schedule grids: ' + grids.map(s => s.getName().substring(9)).join(', '))
                 : bad('No Schedule_<Language> grids', 'run makeSchedule');
  }
  if (booking) {
    ['English Tours', 'German Tours', 'Spanish Tours', 'Italian Tours', 'French Tours', 'Done Tours', 'Errors', 'Status']
      .forEach(t => booking.getSheetByName(t) ? ok('BookingSheet tab "' + t + '"')
                                              : warn('BookingSheet tab "' + t + '" missing'));
    booking.getSheetByName('Completed Log') ? ok('Completed Log present')
      : warn('Completed Log missing', 'created the first time a tour completes');
  }
  if (ledger) {
    Object.values(QUEUE_TABS).forEach(t => {
      const sh = ledger.getSheetByName(t);
      if (!sh) { bad('Queue tab "' + t + '" missing', 'run setupLedger'); return; }
      const btn = String(sh.getRange(QUEUE_BUTTON_ROW, 1).getValue() || '');
      /^CLEAR/.test(btn) ? ok('Queue tab "' + t + '" has its CLEAR button')
                         : bad('Queue tab "' + t + '" missing CLEAR button', 'run setupLedger');
    });
  }

  /* --- 3. Booking system heartbeat --- */
  try {
    const st = booking && booking.getSheetByName('Status');
    const hb = st ? readStampCell_(st.getRange(1, 2).getValue()) : { date: null, text: '' };
    if (!hb.text) { warn('No booking heartbeat yet', 'has runBookingSystem run?'); }
    else if (!hb.date) { warn('Booking heartbeat unreadable', hb.text); }
    else {
      const mins = Math.round((Date.now() - hb.date.getTime()) / 60000);
      mins <= 15 ? ok('Booking system ran ' + mins + ' min ago')
                 : bad('Booking system last ran ' + mins + ' min ago (' + hb.text + ')',
                       'check its 5-minute trigger / Executions');
    }
  } catch (e) { warn('Heartbeat check failed', e); }

  /* --- 4. Guides + language coverage --- */
  try {
    const raw = readGuidesRaw_();
    const cols = guideColumns_(raw.header);
    const guides = raw.rows.map(r => parseGuideRow_(r, cols)).filter(g => g.name);
    const active = guides.filter(g => g.active);
    active.length ? ok(active.length + ' active guides', active.map(g => g.name).join(', '))
                  : bad('No active guides in the Guides tab');
    guides.filter(g => g.manager).length ? ok('Manager account(s) present')
                                         : warn('No guide flagged as Manager', 'portal assign/move needs one');
    guides.filter(g => g.active && !g.email).forEach(g => warn(g.name + ' has no portal email'));
    cols.languages.forEach(l => {
      const n = active.filter(g => g.languages[l.name] === true).length;
      n ? ok('Language ' + l.name + ': ' + n + ' guide(s)')
        : warn('Language ' + l.name + ': NO active guide');
    });
  } catch (e) { bad('Guides tab unreadable', e); }

  /* --- 5. Schedule integrity --- */
  let schedule = [];
  try {
    schedule = readSchedule_();
    ok('Portal reads ' + schedule.length + ' upcoming shift(s)');
    const dupes = {};
    schedule.forEach(s => { const k = shiftKeyFull_(s); dupes[k] = (dupes[k] || 0) + 1; });
    const dup = Object.keys(dupes).filter(k => dupes[k] > 1);
    dup.length ? bad(dup.length + ' duplicate shift(s) in the grids', dup.join(' | '))
               : ok('No duplicate shifts');

    // Overlaps and language eligibility across the whole live schedule.
    const busy = buildBusyMap_(schedule);
    const sep = ASSIGN_CFG.MIN_SEPARATION_HOURS * 3600000;
    let overlaps = 0;
    Object.keys(busy).forEach(g => {
      const list = busy[g].slice().sort((a, b) => a.ms - b.ms);
      for (let i = 1; i < list.length; i++) {
        // SF-vs-SF is stackable (short add-on), so consecutive SF slots are not overlaps.
        if (/\|SF$/.test(list[i].k) && /\|SF$/.test(list[i - 1].k)) continue;
        if (list[i].ms - list[i - 1].ms < sep) overlaps++;
      }
    });
    overlaps ? bad(overlaps + ' overlapping assignment(s) (<' + ASSIGN_CFG.MIN_SEPARATION_HOURS + 'h)',
                   'run validateScheduleGrids for detail')
             : ok('No overlapping guide assignments');

    let wrongLang = 0;
    schedule.forEach(s => (s.assigned || []).forEach(n => {
      const g = findGuideByName_(n);
      if (g && g.languages[s.language] !== true) {
        wrongLang++;
        bad(n + ' assigned to ' + s.language + ' on ' + s.dateKey, 'does not speak it');
      }
    }));
    if (!wrongLang) ok('Every assigned guide speaks the tour language');

    // Only the CURRENT scheduling window is actionable — tours further out
    // are staffed by the Friday run as the window rolls forward.
    const horizon = formatDate_(endOfScheduleRange_());
    const unassigned = schedule.filter(s => !(s.assigned || []).length && s.dateKey <= horizon);
    const laterUn = schedule.filter(s => !(s.assigned || []).length && s.dateKey > horizon).length;
    unassigned.length ? warn(unassigned.length + ' tour(s) unassigned INSIDE the scheduling window (to ' + horizon + ')',
                             unassigned.slice(0, 5).map(s => s.dateKey + ' ' + s.timeLabel + ' ' + s.language).join(' | '))
                      : ok('All tours in the scheduling window have a guide');
    if (laterUn) ok(laterUn + ' unassigned tour(s) beyond ' + horizon + ' (normal — scheduled on Friday)');
  } catch (e) { bad('Schedule read failed', e); }

  /* --- 6. Bookings vs schedule --- */
  try {
    const idx = readBookingsIndex_();
    const keys = Object.keys(idx);
    const total = keys.reduce((n, k) => n + idx[k].length, 0);
    ok(total + ' active booking(s) across ' + keys.length + ' shift(s)');

    const ids = {};
    let dupes = 0;
    keys.forEach(k => idx[k].forEach(b => {
      if (!b.bookingId) return;
      if (ids[b.bookingId]) { dupes++; bad('Duplicate booking id ' + b.bookingId); }
      ids[b.bookingId] = true;
    }));
    if (!dupes) ok('No duplicate booking ids');

    const schedKeys = {};
    schedule.forEach(s => { schedKeys[shiftKey_(s.dateKey, s.minutes, s.language)] = true; });
    // A booking beyond the scheduling window has no grid row YET, by design.
    const horizon2 = formatDate_(endOfScheduleRange_());
    const orphans = keys.filter(k => !schedKeys[k] && k.split('|')[0] <= horizon2);
    const later = keys.filter(k => !schedKeys[k] && k.split('|')[0] > horizon2).length;
    orphans.length ? warn(orphans.length + ' booked shift(s) INSIDE the window with no schedule row',
                          'run makeSchedule — they should appear as extra tour columns')
                   : ok('Every booked shift inside the scheduling window is in the grids');
    if (later) ok(later + ' booked shift(s) beyond ' + horizon2 + ' (normal — not scheduled yet)');
  } catch (e) { bad('Booking index failed', e); }

  /* --- 7. Ledger + queues --- */
  try {
    const ck = readAllCheckins_();
    ok(Object.keys(ck).length + ' check-in record(s) in the ledger');
    const rates = readRates_();
    ok('Rates: paid ' + rates.paid + '€, free ' + rates.free + '€, private ' + rates.privatePay + '€');
    const u = ledger && ledger.getSheetByName('Unassigned');
    const n = u ? Math.max(0, lastDataRow_(u) - 2) : 0;
    n ? warn(n + ' tour(s) RAN with no guide assigned', 'see the Unassigned tab')
      : ok('No tours ran unassigned');
  } catch (e) { bad('Ledger check failed', e); }

  /* --- 8. Triggers --- */
  try {
    const fns = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
    ['runWeeklyScheduling', 'updateManagementQueues', 'archiveLedgerMonthly',
     'handleMobileControlsEdit', 'handleScheduleEdit', 'handleLedgerEdit'].forEach(f => {
      fns.indexOf(f) !== -1 ? ok('Trigger installed: ' + f)
                            : bad('Trigger MISSING: ' + f, 'see the deployment checklist');
    });
    ['dailyScheduleSelfTest', 'sendGuruwalkCheckinReminder'].forEach(f => {
      if (fns.indexOf(f) !== -1) bad('Obsolete trigger still installed: ' + f, 'delete it');
    });
  } catch (e) { warn('Trigger check failed', e); }

  /* --- report --- */
  try { updateControlHealth_(); } catch (e) { /* best effort */ }
  const fails = R.filter(r => r[0] === 'FAIL');
  const warns = R.filter(r => r[0] === 'WARN');
  console.log('================ FULL SYSTEM TEST ================');
  R.forEach(r => console.log(r[0].padEnd(5) + ' ' + r[1] + (r[2] ? '  — ' + r[2] : '')));
  console.log('=================================================');
  console.log('PASS ' + R.filter(r => r[0] === 'PASS').length +
              ' | WARN ' + warns.length + ' | FAIL ' + fails.length);
  console.log(fails.length ? 'ACTION NEEDED — fix the FAIL lines above.'
                           : (warns.length ? 'Healthy. WARNs are informational.' : 'All green.'));
  return { pass: R.filter(r => r[0] === 'PASS').length, warn: warns.length, fail: fails.length };
}


/******************************************************
 * LIVE SELF-TEST — proves the assign + check-in flow end to end.
 *
 * Run it from the Apps Script editor: Run > runPortalSelfTest. It creates
 * throwaway "Testing <Language>" bookings on a FAKE time slot (13:37, which no
 * real tour uses, so it can never collide with or overwrite real data), then
 * drives the real API exactly as a phone would:
 *   booking surfaces as a shift  ->  manager assigns a guide  ->  the
 *   assignment STICKS on reload with NO duplicate row  ->  a check-in saves
 *   and PERSISTS on reload.
 * Every step is timed. Results land in a "Self Test" tab (Step | ms | Result |
 * Detail) and in the execution log, and it cleans up after itself.
 * Pass { keep: true } to leave the Testing data in place for inspection.
 ******************************************************/
function runPortalSelfTest(opts) {
  const keep = !!(opts && opts.keep);
  const ST = { time24: '13:37', timeLabel: '1:37 PM', langs: ['English', 'Italian'] };
  const R = [];
  const step = (name, fn) => {
    const t0 = Date.now();
    try { const d = fn(); R.push({ name: name, ms: Date.now() - t0, ok: true, detail: d || '' }); return d; }
    catch (e) { R.push({ name: name, ms: Date.now() - t0, ok: false, detail: String(e && e.message ? e.message : e) }); return null; }
  };

  // A real manager + token, so we exercise the exact path the browser uses.
  let managerName = null;
  try {
    const raw = readGuidesRaw_(); const cols = guideColumns_(raw.header);
    raw.rows.forEach(row => {
      const g = parseGuideRow_(row, cols);
      if (!managerName && g.name && g.active && g.manager) managerName = g.name;
    });
  } catch (e) { /* handled below */ }
  if (!managerName) {
    R.push({ name: 'find an active manager in Guides', ms: 0, ok: false, detail: 'none found' });
    return selfTestReport_(R);
  }
  const token = makeToken_(managerName);
  const dateKey = addDaysKey_(todayKey_(), 2);           // upcoming, in-window
  const minutes = timeToMinutes_(ST.time24);
  const guidesByLang = (apiTours_({ token: token }).guidesByLanguage) || {};

  try {
    ST.langs.forEach((lang, li) => {
      const guide = (guidesByLang[lang] || []).find(n => n && n !== managerName) || (guidesByLang[lang] || [])[0];
      const bid = 'TEST-' + lang.toUpperCase() + '-' + Date.now() + '-' + li;

      step('[' + lang + '] create a Testing booking', () => {
        createTestBookingRow_(lang, dateKey, ST.timeLabel, 'Testing ' + lang, bid, 2);
        return bid;
      });

      step('[' + lang + '] the booking surfaces as a shift at the RIGHT date', () => {
        const t = apiTours_({ token: token });
        const ok = (t.allTours || []).some(s => s.dateKey === dateKey && s.time === ST.time24 &&
          s.language === lang && (s.bookings || []).some(b => b.bookingId === bid));
        if (!ok) throw new Error('booking/shift not visible in the portal');
        return dateKey + ' ' + ST.timeLabel;
      });

      if (!guide) { R.push({ name: '[' + lang + '] assign a guide', ms: 0, ok: false, detail: 'no active guide speaks ' + lang }); return; }

      step('[' + lang + '] manager assigns ' + guide, () => {
        const r = apiAssign_({ token: token, dateKey: dateKey, time: ST.time24, language: lang, guide: guide, force: '1' });
        if (!r.ok) throw new Error(r.error || 'assign failed');
        return guide;
      });

      step('[' + lang + '] assignment STICKS on reload, with NO duplicate row', () => {
        const t = apiTours_({ token: token });
        const shifts = (t.allTours || []).filter(s => s.dateKey === dateKey && s.time === ST.time24 && s.language === lang);
        if (!shifts.length) throw new Error('shift vanished after assign');
        if (shifts.length > 1) throw new Error('DUPLICATE shift: ' + shifts.length + ' rows');
        const names = (shifts[0].assigned || []).concat(shifts[0].guide ? [shifts[0].guide] : []);
        if (!names.some(n => n && n.toLowerCase() === guide.toLowerCase())) {
          throw new Error('assigned to ' + JSON.stringify(names) + ', expected ' + guide);
        }
        const gridRows = readSchedule_({ includePast: true })
          .filter(s => s.dateKey === dateKey && s.time === ST.time24 && s.language === lang);
        if (gridRows.length > 1) throw new Error('grid has ' + gridRows.length + ' duplicate rows for the slot');
        return 'assigned=' + guide;
      });

      step('[' + lang + '] a check-in SAVES', () => {
        const data = {
          dateKey: dateKey, time: ST.time24, timeLabel: ST.timeLabel, day: dayNameFromKey_(dateKey),
          language: lang, guide: guide, walkins: [],
          bookings: [{ bookingId: bid, source: 'Website', name: 'Testing ' + lang, phone: '', guests: 2,
                       income: 0, isPrivate: false, manualNote: '', checked: true, checkedIn: 2 }]
        };
        const r = apiSave_({ token: token, data: JSON.stringify(data) });
        if (!r.ok) throw new Error(r.error || 'save failed');
        return 'checkedIn=2';
      });

      step('[' + lang + '] the check-in PERSISTS on reload', () => {
        const ck = readGuideCheckins_(guide);
        const kk = shiftKey_(dateKey, minutes, lang) + '|' + bid;
        const cke = ck[kk];
        if (!cke) throw new Error('no ledger check-in stored');
        if (Number(cke.n) !== 2) throw new Error('checkedIn=' + JSON.stringify(cke) + ', expected 2');
        return 'persisted at ' + (cke.at || '?');
      });
    });

    // ---- SF exterior tour leg: its OWN card, its OWN grid (Schedule_SF_<lang>),
    //      and the 3€/pax "SF Exterior" ledger — the full SF parity path. ----
    const sfLang = 'English';
    const sfGuide = guidesParsed_().list.find(g =>
      g.active && g.tourTypes && g.tourTypes.sf && g.name !== managerName);
    if (!sfGuide) {
      R.push({ name: '[SF] assign an SF guide', ms: 0, ok: false, detail: 'no active SF-capable guide (set a guide to SF in the Guides "Tour" column)' });
    } else {
      const sfBid = 'TEST-SF-' + Date.now();
      step('[SF] create a Testing SF (GYG-SF) booking', () => {
        createTestBookingRow_(sfLang, dateKey, ST.timeLabel, 'Testing SF', sfBid, 2, true);
        return sfBid;
      });
      step('[SF] it surfaces as its OWN SF card (sfExt), separate from any 3h card', () => {
        const t = apiTours_({ token: token });
        const sf = (t.allTours || []).find(s => s.dateKey === dateKey && s.time === ST.time24 && s.language === sfLang && s.sfExt);
        if (!sf) throw new Error('no SF card for the SF booking');
        if (!(sf.bookings || []).some(b => b.bookingId === sfBid)) throw new Error('SF booking not on the SF card');
        return 'tourName=' + sf.tourName;
      });
      step('[SF] manager assigns ' + sfGuide.name + ' to the SF tour', () => {
        const r = apiAssign_({ token: token, dateKey: dateKey, time: ST.time24, language: sfLang, sfExt: '1', guide: sfGuide.name, force: '1' });
        if (!r.ok) throw new Error(r.error || 'SF assign failed');
        return sfGuide.name;
      });
      step('[SF] the assignment lands in the Schedule_SF grid and sticks on reload', () => {
        const t = apiTours_({ token: token });
        const sf = (t.allTours || []).find(s => s.dateKey === dateKey && s.time === ST.time24 && s.language === sfLang && s.sfExt);
        if (!sf) throw new Error('SF card vanished after assign');
        const names = (sf.assigned || []).concat(sf.guide ? [sf.guide] : []);
        if (!names.some(n => n && n.toLowerCase() === sfGuide.name.toLowerCase())) throw new Error('SF assigned to ' + JSON.stringify(names));
        const grid = control_().getSheetByName(scheduleTabName_(sfLang, true));
        if (!grid) throw new Error('Schedule_SF_' + sfLang + ' grid was not created');
        return 'grid=' + grid.getName();
      });
      step('[SF] a check-in pays the 3€/pax "SF Exterior" rate into the guide tab', () => {
        const r = apiSave_({ token: token, data: JSON.stringify({
          dateKey: dateKey, time: ST.time24, timeLabel: ST.timeLabel, day: dayNameFromKey_(dateKey),
          language: sfLang, guide: sfGuide.name,
          bookings: [{ bookingId: sfBid, source: PORTAL.SF_EXT_SOURCES[0], name: 'Testing SF', phone: '', guests: 2, income: 0, isPrivate: false, checked: true, checkedIn: 2 }]
        }) });
        if (!r.ok) throw new Error(r.error || 'SF save failed');
        const tab = ledgerSS_().getSheetByName(sfGuide.name);
        if (!tab || tab.getLastRow() < 2) throw new Error('no ledger tab for ' + sfGuide.name);
        const rows = tab.getRange(2, 1, tab.getLastRow() - 1, LEDGER_HEADERS.length).getValues();
        const led = rows.find(x => String(x[LEDGER_BOOKINGID_COL]) === sfBid);
        if (!led) throw new Error('no SF ledger row');
        if (String(led[13]) !== 'SF Exterior') throw new Error('type=' + led[13] + ', expected SF Exterior');
        if (Number(led[10]) !== 6) throw new Error('weOwe=' + led[10] + ', expected 6 (2 pax x 3€)');
        return 'SF Exterior, we owe 6€';
      });
    }
  } finally {
    if (!keep) step('clean up all Testing data', () => deleteSelfTestArtifacts_(ST));
  }

  return selfTestReport_(R);
}

// Append one throwaway Testing booking row to a BookingSheet language tab. isSf -> an SF
// exterior test booking (source GYG-SF + the feed's SF marker), so the self-test can
// exercise the dedicated SF card / grid / 3€ ledger path.
function createTestBookingRow_(language, dateKey, timeLabel, name, id, guests, isSf) {
  const source = isSf ? PORTAL.SF_EXT_SOURCES[0] : 'Website';
  const ss = bookingSS_();
  const sh = ss.getSheetByName(language + PORTAL.BOOKING_TAB_SUFFIX);
  if (!sh) throw new Error(language + ' Tours tab not found');
  const row = sh.getLastRow() + 1;
  sh.getRange(row, 2, 1, 1).setNumberFormat('@');   // phone as text
  sh.getRange(row, 5, 1, 1).setNumberFormat('@');   // time as text
  sh.getRange(row, 8, 1, 1).setNumberFormat('@');   // booking id as text
  sh.getRange(row, 1, 1, 9).setValues([[
    name, '', Number(guests || 0), new Date(dateKey + 'T12:00:00'), timeLabel, source, 0, id, ''
  ]]);

  // The live portal reads the Portal Feed (a language tab only reaches it on the booking
  // system's next ~5-min rebuild), so also drop a matching feed row and bump the feed cache,
  // or the "booking surfaces as a shift" step would fail purely on feed lag. Best-effort.
  try {
    const feed = ss.getSheetByName('Portal Feed');
    if (feed) {
      const fr = feed.getLastRow() + 1;
      feed.getRange(fr, 1, 1, 1).setNumberFormat('@');    // Date as text (ISO)
      feed.getRange(fr, 2, 1, 1).setNumberFormat('@');    // Time as text
      feed.getRange(fr, 10, 1, 1).setNumberFormat('@');   // Booking ID as text
      feed.getRange(fr, 1, 1, 16).setValues([[
        dateKey, timeLabel, language, name, '', Number(guests || 0), 0, source, 0, id,
        (isSf ? 'SF' : ''), '', '', '', '', 'booking'
      ]]);
      bumpFeedCacheVersion_();
    }
  } catch (e) { /* feed optional (unit tests / first run) */ }
}

// Remove every Testing artefact: booking rows, feed rows, ledger rows, and the fake grid column.
function deleteSelfTestArtifacts_(ST) {
  const removed = { bookings: 0, feed: 0, ledger: 0, gridCols: 0 };

  bookingSS_().getSheets().forEach(sh => {
    const tab = sh.getName();
    if (tab.indexOf(PORTAL.BOOKING_TAB_SUFFIX) === -1 || /^done\b/i.test(tab)) return;
    const last = sh.getLastRow(); if (last < 2) return;
    const ids = sh.getRange(2, 8, last - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if (/^TEST-/i.test(String(ids[i][0] || ''))) { sh.deleteRow(i + 2); removed.bookings++; }
    }
  });

  // Also pull the Testing rows out of the Portal Feed (the portal reads it).
  try {
    const feed = bookingSS_().getSheetByName('Portal Feed');
    if (feed && feed.getLastRow() >= 2) {
      const fids = feed.getRange(2, 10, feed.getLastRow() - 1, 1).getValues();   // J = Booking ID
      for (let i = fids.length - 1; i >= 0; i--) {
        if (/^TEST-/i.test(String(fids[i][0] || ''))) { feed.deleteRow(i + 2); removed.feed = (removed.feed || 0) + 1; }
      }
      if (removed.feed) bumpFeedCacheVersion_();
    }
  } catch (e) { /* feed optional */ }

  try {
    ledgerSS_().getSheets().forEach(sh => {
      const last = sh.getLastRow(); if (last < 2) return;
      const hdr = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
      if (hdr[0] !== 'Date' || hdr.indexOf('Booking ID') === -1) return;
      const ids = sh.getRange(2, LEDGER_BOOKINGID_COL + 1, last - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (/^TEST-/i.test(String(ids[i][0] || ''))) { sh.deleteRow(i + 2); removed.ledger++; }
      }
    });
  } catch (e) { /* ledger optional */ }

  control_().getSheets().forEach(sh => {
    if (sh.getName().indexOf('Schedule_') !== 0) return;
    const lastCol = sh.getLastColumn(); if (lastCol < 2) return;
    const hdr = sh.getRange(2, 1, 1, lastCol).getDisplayValues()[0];
    for (let c = lastCol; c >= 2; c--) {
      const h = parseGridTimeHeader_(hdr[c - 1]);
      if (h && h.time === ST.time24) { sh.deleteColumn(c); removed.gridCols++; }
    }
  });

  return 'bookings=' + removed.bookings + ' feed=' + removed.feed + ' ledger=' + removed.ledger + ' gridCols=' + removed.gridCols;
}

// Write the self-test results to a "Self Test" tab and the log; return a summary.
function selfTestReport_(R) {
  const fails = R.filter(r => !r.ok);
  const slow = R.filter(r => r.ms > PORTAL.SLOW_MS);
  const totalMs = R.reduce((s, r) => s + r.ms, 0);
  const slowest = R.reduce((m, r) => (r.ms > (m ? m.ms : -1) ? r : m), null);
  try {
    const ss = control_();
    let sh = ss.getSheetByName('Self Test') || ss.insertSheet('Self Test');
    sh.clear();
    sh.getRange(1, 1, 1, 4).setValues([['Step', 'ms', 'Result', 'Detail']]).setFontWeight('bold');
    const rows = R.map(r => [r.name, r.ms,
      r.ok ? (r.ms > PORTAL.SLOW_MS ? 'PASS (SLOW)' : 'PASS') : 'FAIL', String(r.detail || '')]);
    if (rows.length) sh.getRange(2, 1, rows.length, 4).setValues(rows);
    sh.getRange(rows.length + 3, 1, 1, 4).setValues([[
      'TOTAL', totalMs, fails.length ? (fails.length + ' FAILED') : 'ALL PASS',
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss')
    ]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } catch (e) { /* report tab is best-effort */ }

  console.log('================ PORTAL SELF TEST ================');
  R.forEach(r => console.log((r.ok ? 'PASS' : 'FAIL') + ' ' + String(r.ms).padStart(5) + 'ms  ' +
    r.name + (r.detail ? '  — ' + r.detail : '')));
  console.log('TOTAL ' + totalMs + 'ms | ' + (fails.length ? (fails.length + ' FAILED — see the FAIL lines') : 'ALL PASS') +
    (slowest ? (' | slowest: ' + slowest.name + ' ' + slowest.ms + 'ms') : '') +
    (slow.length ? (' | ' + slow.length + ' step(s) OVER ' + PORTAL.SLOW_MS + 'ms') : ''));
  return { pass: R.length - fails.length, fail: fails.length, totalMs: totalMs, slowMs: PORTAL.SLOW_MS,
           slow: slow.map(s => s.name + ' ' + s.ms + 'ms'), fails: fails.map(f => f.name + ': ' + f.detail) };
}

// Manager-gated: do the availability-sheet maintenance the weekly trigger does, but NOW —
// create/extend the "Week <N>" tabs out to the month horizon (ASSIGN_CFG.AVAILABILITY_MONTHS_AHEAD),
// prune months older than the keep window, and refresh each tab's columns. Guide ticks are
// carried over by rebuildAvailabilityWeekSheet_ (it writes a checkbox TRUE only where that
// guide already had it). Runs in the web-app context, which IS bound to the Control
// spreadsheet, so getActiveSpreadsheet() works here (unlike `clasp run`). Returns the tab
// list per availability file so the caller can confirm the new coverage without opening Drive.
function extendAvailabilityNow_() {
  ensureWeekTabs_();          // create the upcoming weeks + prune old ones + clear any stale same-name tab
  syncAvailabilityFile();     // rebuild each week tab's columns, carrying every existing tick forward
  // Report the resulting week tabs (name + whether it carries dates) per file.
  const describe = function (isSf) {
    try {
      const ss = availabilityFile_(isSf);
      if (!ss) return { file: isSf ? 'SF' : '3h', ok: false, note: 'file not found' };
      const weeks = ss.getSheets()
        .map(function (s) { return s.getName(); })
        .filter(function (n) { return isAvailWeekTab_(n); });
      return { file: isSf ? 'SF' : '3h', ok: true, weekTabCount: weeks.length, weekTabs: weeks };
    } catch (e) {
      return { file: isSf ? 'SF' : '3h', ok: false, note: String(e && e.message ? e.message : e) };
    }
  };
  const files = [describe(false)];
  // Only touch the SF file when SF tours are actually offered (mirrors syncAvailabilityFile).
  try {
    if (availabilityRulesFor_(SpreadsheetApp.getActiveSpreadsheet(), true).length) files.push(describe(true));
  } catch (e) { /* SF optional */ }
  return { ok: true, ran: 'ensureWeekTabs_ + syncAvailabilityFile', files: files };
}
