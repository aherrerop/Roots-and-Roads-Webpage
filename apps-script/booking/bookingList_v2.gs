/* ============================================================================
   BOOKING SYSTEM — CRISIS PLAYBOOK  (read this first when something looks wrong)
   ----------------------------------------------------------------------------
   THE TWO MAXIMS this whole file serves:
     1. NEVER miss a booking — a missed booking can ruin the company.
     2. Every safety net is idempotent + SILENT — it self-heals with no new emails,
        tabs or warnings.

   WHY A MISSED BOOKING SELF-HEALS: a confirmed booking STAYS in the Gmail inbox
   until its tour is over, so the inbox IS the live upcoming-bookings list. The
   audit's reconcile re-reads EVERY upcoming confirmation (the WHOLE label, not a
   capped slice — a newest-N cap once lost a 30-pax booking) and re-inserts anything
   missing. It covers all sources INCLUDING the Website (reconcileSourceConfigs_).

   ── WHEN SOMETHING IS WRONG, RUN ONE OF THESE (Apps Script editor; reload it first) ──
   • Bookings missing from the sheet     -> recoverMissingBookings()  (idempotent:
       re-inserts every missing upcoming booking, dedupes, rebuilds the portal feed)
   • A modification didn't apply, or a     -> fixModificationsNow()
       duplicate after a guest was moved
   • Full re-read of everything            -> runBookingAudit()  (reconcile + invariants
       (ignores the Processed marker)          + cleanup; also the twice-daily trigger)
   • "How does THIS booking parse?"        -> diagnoseBooking('GYG…')  (field by field)

   ── SAFETY NETS (defence in depth; full reference: docs/Booking_System_Reliability.md) ──
   • Fast pass (runBookingSystem, 1-min trigger gated by fastPollWindowMin_: 2 min
     around tour starts, 5 min daytime, 10/30 min overnight): new confirm/modify/
     cancel. TIME-BUDGETED (MAX_FAST_RUN_MS) so a run always exits before Apps
     Script's platform limits — that is what avoids the rare "server error" email.
   • Reliability net (getThreadsSafe_): reads the newest few by LABEL membership, so
     a just-arrived confirmation is never missed while Gmail's search index lags.
   • Reconcile (reconcileConfirmationsToBookingList_): the FLOOR — re-inserts any
     missing upcoming booking from the whole Confirmations label (+ a Done deep sweep).
   • Invariants (checkInvariants_): LOGS rows that shouldn't exist (duplicate,
     cancelled-still-active, contaminated name) — it never deletes blindly.
   • dedupeActiveSheets_ is SURGICAL: it only removes a real duplicate, never a
     singleton, so a MANUALLY typed row is always safe.

   ── GOLDEN RULES when editing (each was learned from a real outage) ──
   • A change that can REMOVE a row is acceptable only because reconcile restores it
     if wrong — never weaken reconcile or the "stays in the inbox until done" rule.
   • Trigger entry points must NEVER throw: runBookingSystem / runBookingAudit are
     wrapped in safeTriggerRun_ so a transient Google error is logged, not emailed.
   • Keep parsing TOLERANT: read a field by several label variants and add a fallback
     rather than a stricter regex (one added comma once broke every GYG date).
   • `node test/run-tests.js` must stay green — it also fails the build on any
     undefined call or duplicate function (the reference check).
   ============================================================================ */

/******************************************************
 * ROOTS & ROADS BOOKING SYSTEM  (v2)
 *
 * WHAT THIS DOES
 *   Reads Gmail messages that your Gmail filters have already labelled per
 *   source (Confirmations / Cancellations / Modifications), parses each
 *   booking, and keeps the language tabs of the BookingSheet in sync.
 *   Completed tours are aggregated into the "Done Tours" tab.
 *
 * SOURCES SUPPORTED
 *   Viator, Guruwalk, Airbnb, Website, GetYourGuide, Free Tour
 *
 * SHEET TABS
 *   English / German / Spanish / Italian / French Tours  -> active bookings
 *   Done Tours                                     -> aggregated past tours
 *   Errors                                         -> run-time error log
 *
 * TRIGGERS (set these in Apps Script > Triggers)
 *   runBookingSystem()  -> every 1 min (run installBookingFastTrigger() once to
 *                          install it). Fast pass, skips threads already tagged
 *                          Processed. Each fire is gated by fastPollWindowMin_, so
 *                          the real poll is 2 min near tour starts, 5 min daytime,
 *                          10/30 min overnight — most fires are a cheap no-op.
 *   runBookingAudit()   -> 2-3x/day. Identical pipeline but ignores the
 *                          Processed marker, so every labelled thread gets
 *                          fully re-read for consistency.
 *
 * WEBSITE ENDPOINT
 *   doPost(e)
 *
 * ---------------------------------------------------------------
 * LABEL LIFECYCLE — how a thread flows through Gmail
 *
 *   - A confirmation, modification OR cancellation thread gets the
 *     "Publishing Pages/Processed" label once it has been read and acted on. The
 *     fast (gated) run then skips its body on later passes; the daily audit ignores
 *     the marker and re-reads everything. This Processed-gating is what keeps the
 *     Gmail read quota under control.
 *   - When a booking is cancelled, the matching Confirmations AND Modifications
 *     threads for that booking id have their Confirm/Modify label REMOVED and the
 *     Cancel label ADDED; all are archived.
 *   - When a booking reaches Done, every other label this system uses
 *     (Confirm/Modify/Cancel/Processed) is stripped and only Done is left — so the
 *     live Confirmations/Modifications labels show ONLY upcoming tours, and anything
 *     present in Gmail but missing from the sheet stands out at a glance.
 *   - A cancelled booking is terminal: once labelled Cancel it is archived and left
 *     alone forever (never re-touched, never moved to Done).
 *
 *   Viator "Amended Booking:" mail files into Viator/Modifications. Those emails are
 *   delta-style ("1 traveler added / removed"), so the Viator modification branch sums
 *   the deltas per booking id across a thread's full message history.
 *
 *   Read/unread and inbox state are NEVER used as a processing signal — only labels.
 *   Fast-run thread caps (MAX_THREADS_FAST) are smaller than audit caps
 *   (MAX_THREADS_AUDIT), so a fast pass reads less per label and the daily audit can
 *   clear a bigger backlog.
 * ---------------------------------------------------------------
 ******************************************************/


/******************************************************
 * 1. CONFIGURATION
 ******************************************************/

const RNR = {

  SHEETS: {
    ENGLISH: 'English Tours',
    GERMAN: 'German Tours',
    SPANISH: 'Spanish Tours',
    ITALIAN: 'Italian Tours',
    FRENCH: 'French Tours',
    DONE: 'Done Tours',
    ERRORS: 'Errors',
    // Read-optimised view for the guide portal: EVERY upcoming reservation across
    // all languages in ONE visible tab, so the portal reads one tab instead of
    // opening and scanning six. Rebuilt every run. Columns L,M (Checked-in,
    // Check-in time) are the portal's alone — the rebuild preserves them by
    // Booking ID and never overwrites them.
    PORTAL_FEED: 'Portal Feed',
    // Rolling snapshot of the Portal Feed rows for the last PAST_FEED_DAYS days as
    // they age out of the live feed. Same columns as the Portal Feed, incl. the
    // check-in (M/N) and Guide (O) the Completed Log does NOT keep — so the
    // manager "History" view in the portal can show who ran each past tour, who was
    // checked in, and let a no-show / undo be recorded after the tour ran.
    PAST_FEED: 'Past2Days'
  },

  // Portal Feed columns. A-L are reservation data (rebuilt); M-N are check-in
  // (written by the portal in a later phase, preserved by the rebuild).
  //   J(10)=Booking ID, L(12)=Manager note (portal's col-J note), M(13)=Checked-in, N(14)=Check-in time
  PORTAL_FEED_HEADERS: [
    'Date', 'Time', 'Language', 'Name', 'Phone', 'Adults', 'Children',
    'Source', 'Income', 'Booking ID', 'Notes', 'Manager note', 'Checked-in', 'Check-in time',
    // O = Guide: the assigned guide for this shift, written by the CONTROL project
    //   (on assign + a periodic sync). Preserved here by Booking ID across rebuilds
    //   like the check-in columns, so the portal can read assignments from the feed.
    // P = Type: 'booking' for a real reservation row; 'shift' for a 0-person
    //   placeholder that marks an empty assignable shift (added by Control).
    'Guide', 'Type'
  ],
  // How far ahead the feed carries reservations. Matches the portal's upcoming
  // window so My-tours (which can look weeks out) is fully served from the feed.
  PORTAL_FEED_DAYS: 45,
  // How many days BACK the Past2Days snapshot keeps (today-N .. yesterday). Must
  // match the portal's PORTAL.HISTORY_DAYS so the manager History view and the
  // snapshot agree on the window.
  PAST_FEED_DAYS: 2,

  ACTIVE_HEADERS: [
    'Name',
    'Phone',
    'Number of Guests',
    'Tour date',
    'Time',
    'Source',
    'Income',
    'Booking ID',
    'Notes'
  ],

  DONE_HEADERS: [
    'Date',
    'Time',
    'Language',
    'Number of Free Guests',
    'Number of Paid Guests',
    'Income',
    'Guide',
    'Comments'
  ],

  // Structured + deduplicated: a repeating unresolved error updates its
  // existing row's Count/Last seen instead of adding a row every 5 minutes.
  ERROR_HEADERS: [
    'Timestamp',
    'Type',
    'Details',
    'Raw data',
    'Count',
    'Last seen'
  ],

  // Gmail label names. These MUST match the labels your Gmail filters apply. (Viator
  // "Amended Booking:" mail files straight into Viator/Modifications.)
  LABELS: {
    VIATOR_CONFIRM: 'Publishing Pages/Viator/Confirmations',
    VIATOR_CANCEL: 'Publishing Pages/Viator/Cancellations',
    VIATOR_MODIFY: 'Publishing Pages/Viator/Modifications',
    VIATOR_DONE: 'Publishing Pages/Viator/Done',
    VIATOR_CONVERSATIONS: 'Viator/Conversations',

    GURUWALK_CONFIRM: 'Publishing Pages/Guruwalk/Confirmations',
    GURUWALK_CANCEL: 'Publishing Pages/Guruwalk/Cancellations',
    GURUWALK_MODIFY: 'Publishing Pages/Guruwalk/Modifications',
    GURUWALK_DONE: 'Publishing Pages/Guruwalk/Done',

    AIRBNB_CONFIRM: 'Publishing Pages/Airbnb/Confirmations',
    AIRBNB_CANCEL: 'Publishing Pages/Airbnb/Cancellations',
    AIRBNB_DONE: 'Publishing Pages/Airbnb/Done',

    GYG_CONFIRM: 'Publishing Pages/GetYourGuide/Confirmations',
    GYG_CANCEL: 'Publishing Pages/GetYourGuide/Cancellations',
    GYG_MODIFY: 'Publishing Pages/GetYourGuide/Modifications',
    GYG_DONE: 'Publishing Pages/GetYourGuide/Done',

    FREETOUR_CONFIRM: 'Publishing Pages/FreeTour/Confirmations',
    FREETOUR_CANCEL: 'Publishing Pages/FreeTour/Cancellations',
    FREETOUR_MODIFY: 'Publishing Pages/FreeTour/Modifications',
    FREETOUR_DONE: 'Publishing Pages/FreeTour/Done',

    WEB_CONFIRM: 'Webpage/Confirmations',
    WEB_DONE: 'Webpage/Done',

    // Applied to a Confirmation, Modification OR Cancellation thread once it
    // has been read and fully acted on this run. Frequent (5-min) runs skip
    // any thread already carrying this label; the twice-daily audit ignores
    // it and re-reads everything. Never used to mean read/unread or archived
    // — it is purely "the algorithm has already considered this thread".
    PROCESSED: 'Publishing Pages/Processed'
  },

  SOURCE: {
    VIATOR: 'Viator',
    GURUWALK: 'Guruwalk',
    WEBSITE: 'Website',
    AIRBNB: 'Airbnb',
    GYG: 'GetYourGuide',
    GYG2: 'GYG',            // our SECOND GetYourGuide account (a different listing/password)
    SF_EXT: 'GYG-SF',       // GetYourGuide "Sagrada Família Ultimate Exterior Tour" (prepaid ~8€, own guide rate)
    SF_EXT_VIATOR: 'Viator-SF',  // the same Sagrada exterior product on Viator (coming later; own payout)
    FREETOUR: 'Free Tour',
    FREETOUR2: 'Free-Tour'  // our SECOND Freetour.com account (a different listing); rides the SAME Free Tour labels/parser, own ledger commission
  },

  // The SECOND GetYourGuide account forwards its emails into this mailbox. They
  // ride the SAME GetYourGuide labels + parser + reschedule handling; we only tag
  // the SOURCE as "GYG" (vs "GetYourGuide") so the two accounts are told apart on
  // the sheet. Detection is by the address the email was sent to (see parseGyg).
  GYG_SECOND_EMAIL: 'destinationstewards@gmail.com',

  // The SECOND Freetour.com account (DB Tours) forwards its bookings into this
  // mailbox. They ride the SAME Free Tour labels + parser; we only tag the SOURCE
  // as "Free-Tour" (vs "Free Tour") so the two accounts are told apart on the
  // sheet and paid their own ledger commission. Detection is by this address in
  // the forwarding envelope / forwarded header (see freetourSourceFor_).
  FREETOUR_SECOND_EMAIL: 'delbarritour@gmail.com',

  // Guest accounting model per source: 'paid' -> "Number of Paid Guests" in Done Tours,
  // 'free' -> "Number of Free Guests".
  MODEL: {
    Viator: 'paid',
    Airbnb: 'paid',
    GetYourGuide: 'paid',
    GYG: 'paid',            // second GetYourGuide account — same paid model
    'GYG-SF': 'paid',       // Sagrada exterior prepaid tour (GYG) — paid guests (own guide rate in the Ledger)
    'Viator-SF': 'paid',    // Sagrada exterior prepaid tour (Viator) — paid guests (own guide rate)
    Guruwalk: 'free',
    'Free Tour': 'free',
    'Free-Tour': 'free',    // second Freetour.com account — same free model, own ledger commission
    Website: 'free'
  },

  LANGUAGE: {
    ENGLISH: 'English',
    GERMAN: 'German',
    SPANISH: 'Spanish',
    ITALIAN: 'Italian',
    FRENCH: 'French'
  },

  DEFAULT_TIME: '11:00 AM',

  WEBSITE_WEEKDAY_TIME: '10:30 AM',
  WEBSITE_WEEKEND_TIME: '4:30 PM',

  DONE_AFTER_HOURS: 2,

  // A booking's row stays in its active language tab (so it keeps showing in the
  // guide portal WITH its reservations and check-ins) until this hour (24h) of
  // the tour's own day — matching the portal's TOUR_VISIBLE_UNTIL_HOUR. Only
  // then is it moved to Done. Management keeps full visibility all day.
  DONE_VISIBLE_UNTIL_HOUR: 23,

  // Fast runs only ever see Processed-labelled threads on repeat passes, so they can
  // afford a smaller cap; the audit run needs a bigger one to clear whatever backlog piled
  // up. Raise MAX_THREADS_AUDIT further if the Errors tab still shows quota errors.
  MAX_THREADS_FAST: 20,
  MAX_THREADS_AUDIT: 60,
  // The "tour finished -> archive to Done" sweep must look at the OLDEST confirmations, not the
  // newest: a tour that just finished was BOOKED long ago, so its email is an OLD thread, while
  // the newest threads are far-future bookings that cannot be done yet. getThreads caps at 500 per
  // call, so the sweep PAGES the whole label (500 at a time) up to this many threads, then walks
  // them oldest-first. The cap must exceed the label's real size or the oldest (stuck) threads are
  // never reached — the exact failure a flat 500-thread window caused: months of newer upcoming
  // bookings kept the finished tours past position 500, so they piled up in the inbox forever.
  // Paging lists stubs only (cheap); bodies are read oldest-first, time-boxed and cached per run.
  MAX_THREADS_COMPLETION_SWEEP: 6000,

  // The reconcile safety net reads EVERY confirmation still in the inbox (= every
  // upcoming, not-yet-run booking), so its cap must cover the whole inbox, not a
  // recent slice. A fixed newest-N cap (like 60) silently dropped bookings booked
  // months ahead whose confirmation had aged past N newer ones. 500 is the Gmail
  // search ceiling and far above the number of upcoming bookings we ever hold.
  MAX_RECONCILE_THREADS: 500,

  // Fast-run reliability net: how many of the NEWEST threads to read straight
  // from each CONFIRMATION label (by membership, not search) so a just-arrived
  // confirmation is caught even if Gmail's search index hasn't indexed it yet.
  // Small = cheap (one getThreads + a getLabels per thread, confirmations only);
  // confirmations are the cannot-miss core. 3 covers a normal 5-minute arrival
  // burst; the search catches the rest once indexed, and the audit backstops all.
  RECENT_RELIABLE_FAST: 3,

  MAX_RUN_MS: 180000,        // audit + manual recovery budget (full pipeline)
  // The frequent run gets a TIGHTER budget so it always exits with margin, well before
  // Apps Script's platform limits — a run that reaches the hard edge can trip an uncatchable
  // "server error occurred" that escapes even safeTriggerRun_ and emails the owner. Exiting
  // sooner shrinks that near-limit window. Safe: the fast run only processes NEW threads, and
  // anything it defers is picked up next run and guaranteed by reconcile.
  MAX_FAST_RUN_MS: 120000,

  // When the fast run can't register a confirmation it escalates to the audit,
  // but no more than once per this window (so a persistent parser gap doesn't
  // launch an audit every 5 minutes). No emails are ever sent.
  AUDIT_TRIGGER_THROTTLE_MS: 1800000,   // 30 min

  /* ============================================================
   * COMMISSIONS / INCOME MODEL  — edit these numbers only.
   * ============================================================ */

  GYG_COMMISSION: 0.25,
  FREE_COMMISSION_PER_GUEST: 6,
  GURUWALK_FEE_PER_BOOKING: 4.70,

  /* ============================================================
   * PRIVATE TOURS
   * ============================================================ */
  PRIVATE_TOUR_KEYWORDS: /\bprivate\b|tour privado|grupo privado|group up to|grupo de hasta/i,
  PRIVATE_TOUR_NOTE: 'Private',

  /* ============================================================
   * FULL-TOUR ALERTS  (close it, or schedule a 2nd guide)
   * ============================================================ */
  // When an upcoming GROUP tour (a date/time/language/variant card — private
  // tours are excluded, they are their own single group) reaches this many
  // PEOPLE, email management ONCE so they can close it on the platforms or add a
  // second guide. The count is fullTourCount_(adults, children): adults always
  // count, and children are FREE up to 5 — beyond that each child counts as HALF
  // an adult. SAME rule as the guide portal's red "Full" outline (its own
  // fullTourCount_, kept identical), so the email and the portal always agree.
  // Fires again only if it drops back below and later refills.
  TOUR_FULL_THRESHOLD: 20,
  // Script Property holding the JSON map { tourKey: peopleWhenAlerted } of tours
  // already alerted, so we never spam the same full tour every 5 minutes.
  CAPACITY_ALERT_PROP: 'rnr_capacity_alerts_v1',
  // PRIVATE-TOUR ALERTS: a private tour takes the whole slot, so when one is booked
  // management must CLOSE the other private tours at that same day+time (so a 2nd
  // private can't be booked for the same slot with no guide free). Fires ONCE per
  // day+time slot; re-arms if the private is cancelled and a new one is booked.
  PRIVATE_ALERT_PROP: 'rnr_private_alerts_v1',

  INTERNAL_ALERT_TO: 'rootsandroadstours@gmail.com',

  // INBOX POLICY
  //   A processed booking email STAYS IN THE INBOX until its tour is over.
  //   The inbox is therefore the live "upcoming tours" list: anything sitting
  //   there is a tour that still has to happen. It leaves the inbox only when
  //   the tour completes (start + DONE_AFTER_HOURS) or when it is cancelled.
  //   Cancelled bookings are archived immediately — that tour will never run,
  //   so leaving it in the inbox would be noise. Set this to false if you
  //   would rather keep cancellations in the inbox too.
  ARCHIVE_CANCELLED_IMMEDIATELY: true,

  // Hidden handoff tab: full detail of every completed booking, written just
  // before its row leaves the active tabs for the aggregated "Done Tours".
  // The guide portal's no-show queues read this (Done Tours has no booking
  // ids, so this is the only place a completed booking's id survives).
  COMPLETED_LOG_TAB: 'Completed Log',
  COMPLETED_LOG_KEEP_DAYS: 21
};


// Spanish month names -> 0-based month index. Used to parse GYG modification dates like
// "16 de julio de 2026 a las 11:00" (confirmations use English dates).
const RNR_SPANISH_MONTHS_ = {
  enero: 0, febrero: 1, marzo: 2, abril: 3, mayo: 4, junio: 5,
  julio: 6, agosto: 7, septiembre: 8, setiembre: 8, octubre: 9,
  noviembre: 10, diciembre: 11
};


// Central per-source configuration table (each source's Gmail labels). Adding another OTA =
// add one entry here + one parser function; the loops below iterate this table instead of
// hard-coding each source.
function sourceConfigs_() {
  return [
    {
      source: RNR.SOURCE.VIATOR,
      confirm: RNR.LABELS.VIATOR_CONFIRM,
      cancel: RNR.LABELS.VIATOR_CANCEL,
      modify: RNR.LABELS.VIATOR_MODIFY,
      done: RNR.LABELS.VIATOR_DONE
    },
    {
      source: RNR.SOURCE.GURUWALK,
      confirm: RNR.LABELS.GURUWALK_CONFIRM,
      cancel: RNR.LABELS.GURUWALK_CANCEL,
      modify: RNR.LABELS.GURUWALK_MODIFY,
      done: RNR.LABELS.GURUWALK_DONE
    },
    {
      source: RNR.SOURCE.AIRBNB,
      confirm: RNR.LABELS.AIRBNB_CONFIRM,
      cancel: RNR.LABELS.AIRBNB_CANCEL,
      done: RNR.LABELS.AIRBNB_DONE
    },
    {
      source: RNR.SOURCE.GYG,
      confirm: RNR.LABELS.GYG_CONFIRM,
      cancel: RNR.LABELS.GYG_CANCEL,
      modify: RNR.LABELS.GYG_MODIFY,
      done: RNR.LABELS.GYG_DONE
    },
    {
      source: RNR.SOURCE.FREETOUR,
      confirm: RNR.LABELS.FREETOUR_CONFIRM,
      cancel: RNR.LABELS.FREETOUR_CANCEL,
      modify: RNR.LABELS.FREETOUR_MODIFY,
      done: RNR.LABELS.FREETOUR_DONE
    }
  ];
}


/******************************************************
 * 2. RUN STATE + PER-RUN CACHES
 *
 * All caches are reset at the top of every run so one execution never reads
 * a given Gmail message more than once.
 ******************************************************/

let RNR_RUN_STARTED_AT_ = 0;
// Wall-clock budget for THIS run. Defaults to the full budget (audit + manual recovery); the
// frequent run lowers it to MAX_FAST_RUN_MS for a safe margin.
let RNR_RUN_BUDGET_MS_ = 180000;
let RNR_RUN_STATS_ = { processed: 0, upserts: 0, errors: 0, confirmFailures: [] };
let RNR_LABEL_CACHE_ = null;     // labelName -> GmailLabel (1 lookup per run)
let RNR_THREADS_CACHE_ = null;   // mode|labelName -> threads[] (1 fetch per run)
let RNR_TEXT_CACHE_ = null;              // messageId -> best text
let RNR_CANCEL_CACHE_ = null;            // array of cancellation bookings
let RNR_CONFIRMATION_CACHE_ = null;      // "source|id" -> confirmation booking
let RNR_CONFIRM_THREAD_INDEX_ = null;    // "source|id" -> Gmail thread
let RNR_MODIFY_THREAD_INDEX_ = null;     // "source|id" -> Gmail thread
let RNR_REINSTATED_IDS_ = null;          // Set of "source|id" rebooked this run
let RNR_RESOLVED_SUBJECTS_ = null;       // subjects processed this run (to clear stale Errors rows)
let RNR_SUPERSEDED_IDS_ = null;          // normalized ids a modification replaced (don't resurrect)

// When true, getThreadsSafe_ skips threads already carrying the PROCESSED
// label. Set true by the frequent run, false by the twice-daily audit.
var RNR_SKIP_PROCESSED_ = false;


function resetRunCaches_() {
  RNR_RUN_STATS_ = { processed: 0, upserts: 0, errors: 0, confirmFailures: [] };
  RNR_RESOLVED_SUBJECTS_ = new Set();
  RNR_LABEL_CACHE_ = new Map();
  RNR_THREADS_CACHE_ = new Map();
  RNR_TEXT_CACHE_ = new Map();
  RNR_CANCEL_CACHE_ = null;
  RNR_CONFIRMATION_CACHE_ = null;
  RNR_CONFIRM_THREAD_INDEX_ = null;
  RNR_MODIFY_THREAD_INDEX_ = null;
  RNR_REINSTATED_IDS_ = new Set();
  RNR_SUPERSEDED_IDS_ = null;
}

// Superseded booking ids, memoised once per run. It scans Gmail, so it's computed lazily and
// only when the audit/reconcile actually needs it.
function getSupersededIds_() {
  if (RNR_SUPERSEDED_IDS_) return RNR_SUPERSEDED_IDS_;
  return (RNR_SUPERSEDED_IDS_ = supersededBookingIds_());
}


// Mark a booking as reinstated for this run. A GetYourGuide rebooking ("reprogramada") reuses
// the ORIGINAL booking code, so a stale cancellation email for that code must NOT delete the
// rebooked tour or strip its Confirm/Modify labels to Cancel. Any id in this set is treated as
// active for the rest of the run.
function markReinstated_(source, bookingId) {
  const id = normalizeId_(bookingId);
  const src = threadSourceFor_(source);   // GYG family shares one reinstatement key
  if (src && id && RNR_REINSTATED_IDS_) RNR_REINSTATED_IDS_.add(src + '|' + id);
}

function isReinstated_(source, bookingId) {
  const id = normalizeId_(bookingId);
  const src = threadSourceFor_(source);   // ...so a 'GYG' mark is seen by a 'GetYourGuide' check
  return Boolean(RNR_REINSTATED_IDS_ && src && id && RNR_REINSTATED_IDS_.has(src + '|' + id));
}


function runHasTimeLeft_() {
  return !RNR_RUN_STARTED_AT_ || (Date.now() - RNR_RUN_STARTED_AT_ < RNR_RUN_BUDGET_MS_);
}

// Run ONE pipeline phase in isolation: skip if out of time, and if it throws, log it and
// CARRY ON to the next phase. Isolating each phase means a booking can never be missed because
// a *different* phase broke (a single shared try block would skip every later phase, including
// confirmations, on one early error). Errors are deduped in the Errors tab and counted on the
// Status tab. `cond` (optional) gates audit-only phases without an extra `if` at the call.
function runPhase_(name, fn, cond) {
  if (cond === false) return;
  if (!runHasTimeLeft_()) return;
  try { return fn(); }
  catch (e) { logError_('phase ' + name + ' failed', e, ''); }
}


/******************************************************
 * 3. MAIN FUNCTIONS
 ******************************************************/

// FULL setup: run once from the editor, or automatically on audit runs. ensureLabels_ +
// formatSheets_ are Gmail/Spreadsheet-heavy, so the fast run does NOT call this (see
// runBookingCore_).
function setupBookingSystem() {
  ensureSheets_();
  ensureLabels_();          // ~24 Gmail lookups — audit/manual only
  formatSheets_();
}

// Cheap: create the tabs if missing. No Gmail calls.
function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // Wrap in withRetry_: these structural reads/writes are where the two logged "Service
  // Spreadsheets failed" blips happened (Nov 5 + Nov 8) — a transient under contention (the
  // portal reading the sheet at the same moment). One retry after a short pause clears it in
  // the SAME run, instead of failing the whole pass and waiting for the next poll. ensureSheet_
  // is idempotent, so re-running all seven is safe. (The split further cuts this contention.)
  withRetry_(function () {
    ensureSheet_(ss, RNR.SHEETS.ENGLISH, RNR.ACTIVE_HEADERS);
    ensureSheet_(ss, RNR.SHEETS.GERMAN, RNR.ACTIVE_HEADERS);
    ensureSheet_(ss, RNR.SHEETS.SPANISH, RNR.ACTIVE_HEADERS);
    ensureSheet_(ss, RNR.SHEETS.ITALIAN, RNR.ACTIVE_HEADERS);
    ensureSheet_(ss, RNR.SHEETS.FRENCH, RNR.ACTIVE_HEADERS);
    ensureSheet_(ss, RNR.SHEETS.DONE, RNR.DONE_HEADERS);
    ensureSheet_(ss, RNR.SHEETS.ERRORS, RNR.ERROR_HEADERS);
  });
}


// Trigger entry points must NEVER throw. Apps Script emails the owner a "Summary of failures"
// for every trigger run that ends in an exception, and a transient "Service Spreadsheets timed
// out" is normal under contention (someone editing the sheet, or the Control project reading it
// at the same moment). Those are logged to the Errors tab and swallowed — the next poll picks
// the work up again.
function safeTriggerRun_(label, fn) {
  try {
    fn();
  } catch (err) {
    try { logError_(label + ' failed (transient; swallowed so the trigger does not email)', err, ''); } catch (e) { /* logging must never throw either */ }
    console.log(label + ' error: ' + (err && err.stack ? err.stack : err));
  }
}

// --- How often to poll Gmail for new bookings -------------------------------
// Poll more when it matters, less overnight. Two ideas combine: (1) a base rate
// by time of day, and (2) a faster burst around each tour's start so a last-minute
// sign-up lands on the sheet before/just after the tour begins.
// The time trigger fires every 1 MINUTE (run installBookingFastTrigger once); each
// fire asks fastPollDue_ "is a poll due yet?", so most fires are a cheap no-op with
// no Gmail read. Cutting the overnight polls saves the ~20k reads/day Gmail budget,
// which pays for the tighter daytime + tour-window polling. A skipped poll can never
// miss a booking: the next poll catches up, and the daily audit + reconcile backstop
// it. EDIT the tour times, windows and intervals right here. `now` is injectable so
// tests can pin the clock; it returns the minutes-between-polls for the given moment.
function fastPollWindowMin_(now) {
  // Turn the current time into minutes-past-midnight, in the Barcelona timezone.
  // The try uses the sheet's timezone; the catch is a plain-clock fallback if it throws.
  let mins;
  try {
    const hm = Utilities.formatDate(now || new Date(), Session.getScriptTimeZone(), 'HH:mm').split(':');
    mins = Number(hm[0]) * 60 + Number(hm[1]);
  } catch (e) { const d = now || new Date(); mins = d.getHours() * 60 + d.getMinutes(); }

  // Fast burst: inside the window around any tour start, poll every 2 minutes.
  // BEFORE/AFTER set how wide that window is: 20 min before, 10 min after a start.
  const TOUR_STARTS = [10 * 60 + 30, 15 * 60 + 30, 16 * 60];   // 10:30, 15:30, 16:00
  const BEFORE = 20, AFTER = 10;                               // minutes around a start
  for (let i = 0; i < TOUR_STARTS.length; i++) {
    if (mins >= TOUR_STARTS[i] - BEFORE && mins <= TOUR_STARTS[i] + AFTER) return 2;
  }

  // Otherwise use the base rate for this time of day.
  const h = Math.floor(mins / 60);
  if (h < 6) return 30;     // 00:00–06:00 — quiet hours
  if (h < 8) return 10;     // 06:00–08:00 — waking up
  return 5;                 // 08:00–24:00 — daytime
}

// Run ONCE from the editor to switch the poll to a 1-minute trigger (the 2-minute
// tour bursts need it). Every fire is still gated, so most of them do nothing.
function installBookingFastTrigger() {
  // Remove any existing poll trigger first, so we never end up with two.
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'runBookingSystem') { try { ScriptApp.deleteTrigger(t); } catch (e) {} }
  });

  // Create the fresh 1-minute trigger and report what changed.
  ScriptApp.newTrigger('runBookingSystem').timeBased().everyMinutes(1).create();
  const msg = 'Booking poll now fires every 1 min (gated: 2-min near 10:30/15:30/16:00, 5/10/30-min otherwise).';
  console.log(msg);
  return msg;
}

// The gate. The trigger fires every minute; this decides whether THIS minute is
// actually due for a Gmail read, based on the current window's interval.
function fastPollDue_() {
  try {
    const props = PropertiesService.getScriptProperties();

    // How long must pass between real polls right now. The -30s is slack so a
    // minute of trigger jitter doesn't bump a poll just past its window.
    const needMs = fastPollWindowMin_() * 60000 - 30000;

    // Compare now against the last poll time; too soon -> skip this fire.
    const last = Number(props.getProperty('LAST_FAST_POLL_AT') || 0);
    const now = Date.now();
    if (now - last < needMs) return false;

    // Due: record this moment and let the poll run.
    props.setProperty('LAST_FAST_POLL_AT', String(now));
    return true;
  } catch (e) { return true; }   // if the gate itself errors, poll anyway — never block a booking
}

// The entry point the 1-minute trigger calls. It asks the gate whether a poll is
// due, then runs one fast pass. A manual / reprocess call passes { force:true } to
// skip the gate and always run.
function runBookingSystem(opts) {
  if (!(opts && opts.force) && !fastPollDue_()) return;                            // not due this minute -> stop
  safeTriggerRun_('runBookingSystem', function () { runBookingCore_(true); });     // true = skip already-processed threads
}

// Audit trigger: identical pipeline, ignores PROCESSED so every labelled thread
// is re-read for full consistency. The FULL (heavy) re-read is the single biggest
// Gmail-quota cost, so it runs at most ONCE PER DAY — extra scheduled firings fall
// back to a fast pass (new threads only). A MANUAL run (Control tab) and the
// confirmation-failure one-shot pass force=true, so they always do the full re-read.
function runBookingAudit(force) {
  safeTriggerRun_('runBookingAudit', function () {
    if (!force && fullAuditRanToday_()) { runBookingCore_(true); return; }
    markFullAuditToday_();                // mark before running: guarantees once/day even if a run is cut short
    runBookingCore_(false);
  });
}
function auditDayKey_() { return Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd'); }
function fullAuditRanToday_() {
  try { return (PropertiesService.getScriptProperties().getProperty('RNR_LAST_FULL_AUDIT_DAY') || '') === auditDayKey_(); }
  catch (e) { return false; }
}
function markFullAuditToday_() {
  try { PropertiesService.getScriptProperties().setProperty('RNR_LAST_FULL_AUDIT_DAY', auditDayKey_()); } catch (e) {}
}


function runBookingCore_(skipProcessed) {
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(5000)) {
    console.log('Skipped: another run is already active.');
    return;
  }

  RNR_RUN_STARTED_AT_ = Date.now();
  resetRunCaches_();
  RNR_SKIP_PROCESSED_ = !!skipProcessed;
  // Fast (5-min) run exits with margin; audit gets the full budget.
  RNR_RUN_BUDGET_MS_ = skipProcessed ? RNR.MAX_FAST_RUN_MS : RNR.MAX_RUN_MS;

  try {
    // Fast (5-min) runs must be Gmail-cheap: only create tabs. Labels already
    // exist, and getThreadsSafe_ finds unprocessed mail via Gmail SEARCH
    // (label:… -label:…-processed) instead of listing+inspecting every thread.
    // The audit does the full, heavier setup a few times a day.
    if (skipProcessed) {
      ensureSheets_();
    } else {
      setupBookingSystem();
      ensureProcessedLabel_();
    }

    // ONE complete, idempotent pass. Every labelled thread is read every run
    // (read/unread and inbox state are NEVER used as a signal). Re-processing
    // is safe because upsertActiveBooking_ updates in place instead of
    // duplicating, and every Gmail mutation is itself idempotent.

    // 1. Cancellations first (nothing cancelled should survive). This pass
    //    only removes sheet rows and finalises the CANCELLATION thread
    //    itself (Processed + archive); it deliberately does NOT relabel the
    //    matching Confirm/Modify threads yet — see step 4, which runs after
    //    modifications so a same-run GYG reinstatement is already known and
    //    can't be wrongly cancelled.
    // Every phase runs in isolation (runPhase_): if one throws, it is logged and
    // the rest STILL run, so a failure in (say) cancellations can never stop
    // confirmations from being processed. Maxim: cannot miss a booking.
    runPhase_('cancellations', processCancellations_);

    // 1b. AUDIT-only recovery, run BEFORE the heavy confirmation re-read — the audit's time
    //     budget is consumed mostly by processConfirmations_, so anything placed AFTER it can
    //     be skipped when time runs out. Do recovery FIRST: drop any row a modification
    //     superseded, then apply modifications stuck under the Done label.
    runPhase_('removeSuperseded', removeSupersededActiveBookings_, !RNR_SKIP_PROCESSED_);
    runPhase_('strayModifications', processStrayModifications_, !RNR_SKIP_PROCESSED_);

    // 2. Confirmations + modifications.
    runPhase_('confirmations', processConfirmations_);
    runPhase_('modifications', processModifications_);

    // 3. Consistency: relabel any Confirm/Modify thread whose booking id is
    //    now known-cancelled (and not reinstated this run) to Cancel, drop
    //    any active row that has a cancellation email, and run cancellations
    //    once more to catch anything newly exposed.
    runPhase_('reconcileCancelledLabels', reconcileCancelledThreadLabels_);
    runPhase_('removeCancelledActive', removeActiveBookingsThatHaveCancellationEmails_);
    runPhase_('cancellations2', processCancellations_);
    // Audit catch-up: guarantee no cancelled booking still has its confirmation
    // sitting in the inbox (covers confirmations that were Processed before the
    // cancellation arrived, which the frequent-run sweeps cannot see).
    runPhase_('archiveCancelledConfirmations', archiveAllCancelledConfirmations_, !RNR_SKIP_PROCESSED_);

    // 4. Finished tours -> Done. Sheet rows move every run (cheap, Sheets
    //    only). The Gmail side (archive + relabel to Done) runs every run too
    //    but only inspects the small "still in inbox" candidate set on fast
    //    runs (see getThreadsForCompletionSweep_).
    const completedNow = runPhase_('completeRows', moveCompletedBookingRowsToDone_) || [];
    runPhase_('completeGmail', function () { moveCompletedGmailThreadsToDone_(completedNow); });

    // 4a2. SAFETY NET (audits only): re-read the confirmation threads and recover
    //      any confirmed, upcoming booking missing from the list, so nothing can
    //      hide a booking. Scans the whole Confirmations label every audit, and —
    //      about once a day (deepReconcileDue_) — also the Done label, to catch a
    //      still-upcoming booking that an earlier step wrongly archived. Runs before
    //      the invariant checks so a just-recovered booking is counted as present.
    runPhase_('reconcileConfirmations',
      function () { return reconcileConfirmationsToBookingList_(deepReconcileDue_()); },
      !RNR_SKIP_PROCESSED_);

    // 4b. INVARIANT CHECKS (audits only): duplicates, cancelled-still-active,
    //     completed-still-active, invalid rows — the sheet -> Gmail direction.
    runPhase_('invariants', checkInvariants_, !RNR_SKIP_PROCESSED_);

    // 5. Tidy the sheets — a full rewrite of every tab, so only when
    //    something actually changed this run, or on audits.
    const dirty = RNR_RUN_STATS_.upserts > 0 || !RNR_SKIP_PROCESSED_;
    runPhase_('dedupe', dedupeActiveSheets_, dirty);
    runPhase_('sortActive', sortActiveSheets_, dirty);
    runPhase_('sortDone', sortDoneSheet_, dirty);

    // 6. Rebuild the guide portal's read-optimised feed EVERY run (even when
    //    nothing changed) so it tracks the rolling date window. One tab the
    //    portal can read instead of scanning six; check-ins are preserved.
    runPhase_('portalFeed', safeRebuildPortalFeed_);

    // 7. FULL-TOUR ALERTS: right after the feed is current, check whether any
    //    upcoming group tour has just reached the people cap and, if so, email
    //    management ONCE (close it / add a 2nd guide). Isolated: a mail hiccup
    //    can never break the booking pipeline.
    runPhase_('capacityAlerts', capacityAlerts_);

    // 7a. PRIVATE-TOUR ALERTS: when a private tour is booked at a day+time, email
    //     management ONCE to close the OTHER private tours at that slot (a private
    //     takes the whole slot). Reads the same feed; MailApp-send only, no Gmail
    //     read-quota cost on the fast run.
    runPhase_('privateAlerts', privateBookingAlerts_);

    // 7b. CLEAN UP STALE ALERTS: trash a full-tour OR private alert once its tour has run.
    //     AUDIT-ONLY (it does a Gmail search every pass): housekeeping that doesn't need the
    //     frequent cadence, and keeping Gmail calls off the fast run protects the daily Gmail
    //     quota (quota exhaustion stalls ALL processing).
    runPhase_('capacityAlertCleanup', cleanupExpiredCapacityAlerts_, !RNR_SKIP_PROCESSED_);

    // 7c. MODIFICATION SELF-CHECK (audit-only, METHOD 2): re-read recent modification
    //     emails and confirm each booking's live row matches what the email says it
    //     should be. Alerts on any mismatch (wrong date/time/language/guests/children,
    //     or a missing upcoming booking). Runs AFTER modifications + dedupe/sort so it
    //     judges the settled sheet. Gmail-heavy (reads whole modify labels) → audit only.
    runPhase_('reconcileModifications', reconcileModifications_, !RNR_SKIP_PROCESSED_);

  } catch (err) {
    // Errors are logged, never rethrown, so Google does not email failure alerts.
    logError_('runBookingSystem error', err, '');
    console.log(String(err && err.stack ? err.stack : err));

  } finally {
    pruneResolvedErrors_();   // drop Errors rows for emails we resolved this run
    // If the FAST run met confirmations it could not register, escalate to the
    // fuller audit re-read (more permissive parse + reconcile) — soon, not inline,
    // so it doesn't fight this run's lock. No email is ever sent: the signal is the
    // UNREAD confirmation(s) left in the inbox + the count on the Status tab.
    if (RNR_SKIP_PROCESSED_ && RNR_RUN_STATS_ && (RNR_RUN_STATS_.confirmFailures || []).length) {
      triggerAuditSoon_();
    }
    writeRunStatus_(skipProcessed ? 'fast (gated poll)' : 'audit (full re-read)');
    lock.releaseLock();
  }
}


// Heartbeat: rewrite the small "Status" tab after EVERY run so a manager can see at a glance
// that the system is alive and what the last run did.
function writeRunStatus_(mode) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName('Status');
    if (!sh) sh = ss.insertSheet('Status');
    const confFails = (RNR_RUN_STATS_.confirmFailures || []);
    const oldestAge = ageText_(RNR_RUN_STATS_.oldestUnprocessedMs);

    // The AUDIT re-reads EVERY confirmation thread, so its failure count is the
    // TRUE current backlog. Persist that snapshot so the number stays visible on
    // every later (fast) run too — the backlog can't hide between audits.
    const props = PropertiesService.getScriptProperties();
    try {
      if (!RNR_SKIP_PROCESSED_) {   // this is an audit run
        props.setProperty('RNR_BACKLOG_COUNT', String(confFails.length));
        props.setProperty('RNR_BACKLOG_OLDEST', oldestAge || '');
        props.setProperty('RNR_BACKLOG_AT', Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm'));
      }
    } catch (e) { /* best-effort */ }
    const backlogCount = props.getProperty('RNR_BACKLOG_COUNT') || '0';
    const backlogOldest = props.getProperty('RNR_BACKLOG_OLDEST') || '';
    const backlogAt = props.getProperty('RNR_BACKLOG_AT') || '(no audit yet)';

    const rows = [
      ['Last run finished', Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm:ss')],
      ['Mode', mode],
      ['Duration (seconds)', Math.round((Date.now() - RNR_RUN_STARTED_AT_) / 1000)],
      ['Threads marked Processed this run', RNR_RUN_STATS_.processed],
      ['Booking rows written/updated this run', RNR_RUN_STATS_.upserts],
      ['Errors logged this run', RNR_RUN_STATS_.errors],
      // The one number that means "a booking may be missing right now". >0 => go to
      // the inbox: the offending confirmations are left UNREAD. Listed below too.
      ['Confirmations NOT registered this run', confFails.length],
      ['Oldest not-registered (age)', oldestAge || '—'],
      ['Which ones (left UNREAD in the inbox)', confFails.length ? confFails.join('  |  ') : '—'],
      // Trustworthy backlog: the last full audit's count, always shown so a stuck
      // booking is never hidden just because the latest run was a quick fast pass.
      ['Backlog at last audit', backlogCount + (Number(backlogCount) && backlogOldest ? '  (oldest ' + backlogOldest + ')' : '') + '  — as of ' + backlogAt],
      ['', ''],
      ['How to read this', 'This tab refreshes after every poll (daytime ~5 min, overnight up to 30 min) and audit. ' +
        'If "Last run finished" is more than ~35 minutes old, the trigger is not running: ' +
        'open Apps Script > Triggers and > Executions. ' +
        'If "Confirmations NOT registered" or "Backlog at last audit" is >0, those emails are ' +
        'UNREAD in the inbox and their bookings are NOT on the sheet — a parser needs fixing; the ' +
        'audit is auto-triggered to retry. Error details: Errors tab. Full diagnosis: run systemStatus().']
    ];
    sh.clear();
    // Column B as TEXT first: otherwise Sheets turns the timestamp into a Date
    // object and anything reading it back gets "Mon Jul 20 2026 11:57:44 GMT…"
    // instead of a parseable stamp (this is what made the health check read
    // "NaN min ago").
    sh.getRange(1, 2, rows.length, 1).setNumberFormat('@');
    sh.getRange(1, 1, rows.length, 2).setValues(rows);
    sh.getRange(1, 1, rows.length, 1).setFontWeight('bold');
    sh.setColumnWidth(1, 280);
    sh.setColumnWidth(2, 520);
  } catch (e) { console.log('writeRunStatus_: ' + e); }
}


// Create the Processed label once (if absent) so safeAddLabel_ can apply it.
function ensureProcessedLabel_() {
  try {
    if (!GmailApp.getUserLabelByName(RNR.LABELS.PROCESSED)) {
      GmailApp.createLabel(RNR.LABELS.PROCESSED);
    }
  } catch (e) { console.log('ensureProcessedLabel_: ' + e); }
}


// A log-safe view of website booking params. The Errors tab is a persistent store anyone with
// sheet access can read, so it must NOT hold raw personal data: keep enough to diagnose
// (date/time/language/guests/source) but mask name, email and phone and drop the free-text
// message. (GDPR data-minimisation; the full details still go to management's own inbox for the
// busy-system manual-entry case.)
function redactParams_(params) {
  const p = params || {};
  const maskEmail = e => { e = String(e || ''); const at = e.indexOf('@'); return at > 0 ? (e.charAt(0) + '***@' + e.slice(at + 1)) : (e ? '***' : ''); };
  const maskPhone = t => { t = String(t || '').replace(/\D/g, ''); return t ? ('***' + t.slice(-3)) : ''; };
  return JSON.stringify({
    date: p.date || p.tour_date || '', time: p.time || p.tour_time || '',
    language: p.language || '', guests: p.guests || '', source: p.source || 'website',
    name: p.name ? (String(p.name).trim().charAt(0) + '.') : '',
    email: maskEmail(p.email), phone: maskPhone(p.phone),
    message: p.message ? ('[' + String(p.message).length + ' chars redacted]') : ''
  });
}

// Website booking endpoint (the site POSTs a reservation here). Saves it to the sheet under a
// lock; if a booking run holds the lock, it emails management the raw details for manual entry
// so a reservation is never lost. Confirmation/alert emails are best-effort — a mail hiccup
// never fails a saved booking.
function doPost(e) {
  const lock = LockService.getScriptLock();

  if (!lock.tryLock(30000)) {
    // A long booking run holds the lock. NEVER lose the reservation: log it
    // and email the raw details to management for manual entry.
    try {
      logError_('Website booking arrived while system busy — NOT saved automatically', 'manual entry needed', redactParams_(e && e.parameter ? e.parameter : {}));
      MailApp.sendEmail({
        to: RNR.INTERNAL_ALERT_TO,
        subject: 'R&R: WEBSITE BOOKING NEEDS MANUAL ENTRY (system was busy)',
        body: 'Add this reservation to the BookingSheet by hand:\n\n' +
              JSON.stringify(e && e.parameter ? e.parameter : {}, null, 2)
      });
    } catch (err2) { /* nothing more we can do */ }
    return textResponse_('BUSY');
  }

  RNR_RUN_STARTED_AT_ = Date.now();
  resetRunCaches_();

  try {
    ensureSheets_();   // cheap; full setup/formatting belongs to the audit run

    const params = e && e.parameter ? e.parameter : {};
    const booking = websiteParamsToBooking_(params);

    if (!isValidBooking_(booking)) {
      throw new Error('Invalid website booking');
    }

    upsertActiveBooking_(booking);   // THE RESERVATION IS SAVED HERE.

    // The two emails are best-effort notifications, NOT part of saving the
    // booking. A Brevo/MailApp hiccup (quota, a transient API error) must never
    // turn a saved reservation into an "ERROR" — that maxim is "cannot miss a
    // booking". Failures are logged so they're visible, and the booking still
    // returns OK. (The confirmation-email sweep can also reconcile later.)
    try { sendWebsiteReservationAlert_(booking, params); }
    catch (mailErr) { logError_('Website internal alert failed — booking WAS saved', mailErr, 'id=' + booking.bookingId); }

    try { sendWebsiteConfirmationViaBrevo_(booking, params); }
    catch (mailErr) { logError_('Website confirmation email failed — booking WAS saved', mailErr, 'id=' + booking.bookingId); }

    return textResponse_('OK');

  } catch (err) {
    logError_(
      'Website booking error',
      err,
      redactParams_(e && e.parameter ? e.parameter : {})
    );
    return textResponse_('ERROR');

  } finally {
    lock.releaseLock();
  }
}


/******************************************************
 * 4. SHEET SETUP AND FORMATTING
 ******************************************************/

// The five active language Tours tabs.
function activeSheetNames_() {
  return [RNR.SHEETS.ENGLISH, RNR.SHEETS.GERMAN, RNR.SHEETS.SPANISH,
          RNR.SHEETS.ITALIAN, RNR.SHEETS.FRENCH];
}


// Create a tab with the given headers if missing, and fix its header row only when it's wrong.
function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  const isNew = !sh;
  if (isNew) sh = ss.insertSheet(name);

  // Only touch the header row when it is actually wrong. This runs for every active tab on
  // every run, and rewriting headers unconditionally is pure Spreadsheets load — which is what
  // trips "Service Spreadsheets timed out" under contention.
  if (!isNew) {
    const current = sh.getRange(1, 1, 1, headers.length).getValues()[0];
    if (headers.every((h, i) => String(current[i]) === String(h))) return;
  }
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  sh.setFrozenRows(1);
}


// Create every Gmail label the system uses if it's missing (~24 lookups; audit/manual only).
function ensureLabels_() {
  Object.values(RNR.LABELS).forEach(labelName => {
    try {
      if (!GmailApp.getUserLabelByName(labelName)) {
        GmailApp.createLabel(labelName);
      }
    } catch (e) {
      // Label creation can fail transiently; do not abort setup.
      console.log('ensureLabels_ skip ' + labelName + ': ' + e);
    }
  });
}


// Apply fonts, column widths and number formats to the active + Done tabs (audit/manual only).
function formatSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  activeSheetNames_().forEach(sheetName => {
    const sh = ss.getSheetByName(sheetName);
    if (!sh) return;

    sh.getRange('A:I').setFontFamily('Arial').setFontSize(10);
    sh.getRange('A1:I1')
      .setFontWeight('bold')
      .setWrap(true)
      .setVerticalAlignment('middle');

    sh.setRowHeight(1, 36);

    // Phone column must be text, otherwise +phone is read as a formula.
    sh.getRange('B:B').setNumberFormat('@');
    sh.getRange('C:C').setNumberFormat('0');
    sh.getRange('D:D').setNumberFormat('ddd, mmm d');
    sh.getRange('E:E').setNumberFormat('@');
    sh.getRange('G:G').setNumberFormat('0.##');
    sh.getRange('H:H').setNumberFormat('@');
    sh.getRange('I:I').setWrap(true);

    sh.setColumnWidth(1, 160);
    sh.setColumnWidth(2, 140);
    sh.setColumnWidth(3, 85);
    sh.setColumnWidth(4, 125);
    sh.setColumnWidth(5, 85);
    sh.setColumnWidth(6, 120);
    sh.setColumnWidth(7, 85);
    sh.setColumnWidth(8, 150);
    sh.setColumnWidth(9, 260);
  });

  const done = ss.getSheetByName(RNR.SHEETS.DONE);
  if (done) {
    done.getRange('A:H').setFontFamily('Arial').setFontSize(10);
    done.getRange('A1:H1')
      .setFontWeight('bold')
      .setWrap(true)
      .setVerticalAlignment('middle');

    done.setRowHeight(1, 36);

    done.getRange('A:A').setNumberFormat('ddd, mmm d');
    done.getRange('B:B').setNumberFormat('@');
    done.getRange('D:E').setNumberFormat('0');
    done.getRange('F:F').setNumberFormat('0.##');

    done.setColumnWidth(1, 125);
    done.setColumnWidth(2, 85);
    done.setColumnWidth(3, 95);
    done.setColumnWidth(4, 95);
    done.setColumnWidth(5, 95);
    done.setColumnWidth(6, 90);
    done.setColumnWidth(7, 130);
    done.setColumnWidth(8, 300);
  }

  const errors = ss.getSheetByName(RNR.SHEETS.ERRORS);
  if (errors) {
    errors.getRange('A:D').setFontFamily('Arial').setFontSize(10);
    errors.getRange('A1:D1')
      .setFontWeight('bold')
      .setWrap(true)
      .setVerticalAlignment('middle');

    errors.setFrozenRows(1);
    errors.setColumnWidth(1, 150);
    errors.setColumnWidth(2, 180);
    errors.setColumnWidth(3, 500);
    errors.setColumnWidth(4, 400);
  }
}


/******************************************************
 * 5. SAFE GMAIL WRAPPERS  (the "operation not allowed" fix)
 *
 * A single problem thread must never abort an entire run. Every Gmail
 * mutation and every batch read goes through these guards.
 ******************************************************/

// The quota-safe way to list the threads a run still needs to process. A FAST run
// does ONE Gmail search per label ("label:<x> -label:…processed"), so Gmail itself
// returns only the not-yet-processed threads and an idle 5-minute run costs ~15
// Gmail calls total; an AUDIT run reads the whole label directly, because it
// deliberately re-reads everything. Both the label object and the thread list are
// cached per run so nothing is fetched twice.
function getThreadsSafe_(labelName) {
  try {
    if (!RNR_THREADS_CACHE_) RNR_THREADS_CACHE_ = new Map();
    const key = (RNR_SKIP_PROCESSED_ ? 'F|' : 'A|') + labelName;
    if (RNR_THREADS_CACHE_.has(key)) return RNR_THREADS_CACHE_.get(key);

    let threads;
    if (RNR_SKIP_PROCESSED_) {
      const q = searchTokenForLabel_(labelName) + ' -' + searchTokenForLabel_(RNR.LABELS.PROCESSED);
      threads = GmailApp.search(q, 0, RNR.MAX_THREADS_FAST) || [];
      // RELIABILITY NET (confirmation labels only): Gmail SEARCH can lag for a
      // just-arrived email, but label MEMBERSHIP (getThreads) is always current.
      // For the cannot-miss confirmation labels, also read the newest few threads
      // straight from the label and add any not-yet-Processed one the search
      // missed. Bounded + confirmations-only, so it stays cheap. This removes the
      // fast run's dependence on search freshness — a new confirmation can never
      // sit unprocessed until the next audit just because search hadn't caught up.
      if (/\/Confirmations$/i.test(String(labelName))) {
        const label = getLabel_(labelName);
        const recent = label ? (label.getThreads(0, RNR.RECENT_RELIABLE_FAST) || []) : [];
        const seen = {};
        threads.forEach(t => { seen[t.getId()] = true; });
        recent.forEach(t => {
          if (!seen[t.getId()] && !threadHasProcessedLabel_(t)) { threads.push(t); seen[t.getId()] = true; }
        });
      }
      // NOTE: a SECOND cancellation/modification threaded into an already-Processed
      // conversation is handled by the AUDIT, not here. We deliberately do NOT add
      // a per-label membership read on the fast run for Cancellations/Modifications
      // (it was an extra label.getThreads() per label on EVERY 5-min pass — ~9
      // calls/run — which, on a high-volume day, helped exhaust the Gmail daily
      // quota and stall ALL processing). The audit reads the whole label
      // (MAX_THREADS_AUDIT), which includes multi-message Processed threads, so the
      // 2nd message is still caught — just on the next audit rather than within 5
      // minutes. Quota health > a few hours sooner on a rare re-cancellation.
    } else {
      const label = getLabel_(labelName);
      threads = label ? (label.getThreads(0, RNR.MAX_THREADS_AUDIT) || []) : [];
    }
    RNR_THREADS_CACHE_.set(key, threads);
    return threads;
  } catch (e) {
    console.log('getThreadsSafe_ ' + labelName + ': ' + e);
    return [];
  }
}

// Threads to consider for "tour finished -> archive + Done label". Because a
// processed booking stays in the inbox until its tour is over, the fast run's
// candidates are exactly "still in the inbox under this label" — one cheap search
// that keeps completion timely. The audit walks the whole label so a thread
// archived by hand is still caught. Cached per run.
function getThreadsForCompletionSweep_(labelName) {
  try {
    if (!RNR_THREADS_CACHE_) RNR_THREADS_CACHE_ = new Map();
    const key = (RNR_SKIP_PROCESSED_ ? 'CF|' : 'CA|') + labelName;
    if (RNR_THREADS_CACHE_.has(key)) return RNR_THREADS_CACHE_.get(key);

    let threads;
    if (RNR_SKIP_PROCESSED_) {
      threads = GmailApp.search(searchTokenForLabel_(labelName) + ' in:inbox', 0, RNR.MAX_THREADS_FAST) || [];
    } else {
      const label = getLabel_(labelName);
      threads = label ? (label.getThreads(0, RNR.MAX_THREADS_AUDIT) || []) : [];
    }
    RNR_THREADS_CACHE_.set(key, threads);
    return threads;
  } catch (e) {
    console.log('getThreadsForCompletionSweep_ ' + labelName + ': ' + e);
    return [];
  }
}

// Turn a label name into its Gmail search token: lower-cased with spaces and
// slashes collapsed to hyphens ("Publishing Pages/Viator/Confirmations" ->
// "label:publishing-pages-viator-confirmations").
function searchTokenForLabel_(labelName) {
  return 'label:' + String(labelName || '').toLowerCase().replace(/[\s/]+/g, '-');
}

// Cached label lookup, so each label name costs at most one Gmail call per run.
function getLabel_(labelName) {
  if (!RNR_LABEL_CACHE_) RNR_LABEL_CACHE_ = new Map();
  if (RNR_LABEL_CACHE_.has(labelName)) return RNR_LABEL_CACHE_.get(labelName);
  let label = null;
  try { label = GmailApp.getUserLabelByName(labelName); } catch (e) { /* ignore */ }
  RNR_LABEL_CACHE_.set(labelName, label);
  return label;
}

// Does this thread already carry the Processed label? (and the general form below).
function threadHasProcessedLabel_(thread) {
  try {
    const labels = thread.getLabels() || [];
    for (let i = 0; i < labels.length; i++) {
      if (labels[i].getName() === RNR.LABELS.PROCESSED) return true;
    }
  } catch (e) { /* ignore */ }
  return false;
}

function threadHasLabel_(thread, labelName) {
  try {
    const labels = thread.getLabels() || [];
    for (let i = 0; i < labels.length; i++) {
      if (labels[i].getName() === labelName) return true;
    }
  } catch (e) { /* ignore */ }
  return false;
}

// Read every thread under a label regardless of Processed, cached per run. Used
// only where full visibility matters, such as the GYG Done lookup.
function getThreadsForce_(labelName) {
  try {
    if (!RNR_THREADS_CACHE_) RNR_THREADS_CACHE_ = new Map();
    const key = 'X|' + labelName;
    if (RNR_THREADS_CACHE_.has(key)) return RNR_THREADS_CACHE_.get(key);
    const cap = RNR_SKIP_PROCESSED_ ? RNR.MAX_THREADS_FAST : RNR.MAX_THREADS_AUDIT;
    const label = getLabel_(labelName);
    const threads = label ? (label.getThreads(0, cap) || []) : [];
    RNR_THREADS_CACHE_.set(key, threads);
    return threads;
  } catch (e) {
    console.log('getThreadsForce_ ' + labelName + ': ' + e);
    return [];
  }
}

// Mark a thread read / unread, swallowing any Gmail error (used as best-effort).
function safeMarkRead_(thread) {
  try { if (thread) thread.markRead(); } catch (e) { /* ignore */ }
}

function safeMarkUnread_(thread) {
  try { if (thread) thread.markUnread(); } catch (e) { /* ignore */ }
}

// Reply to a thread with an error note, but ONLY ONCE per error kind. We stamp an
// invisible marker ("[rr-err:<key>]") into the body; on later runs, if any message
// on the thread already carries that marker we don't reply again (the thread is
// still kept unread + unprocessed by the caller, so the signal persists without
// the inbox filling with duplicate replies). Best-effort: a failed reply never
// breaks the run. Used by the "never default a language" guard so management gets
// one clear, plain-language heads-up that a booking was refused.
function replyOncePerError_(thread, errKey, body) {
  try {
    if (!thread) return false;
    const marker = '[rr-err:' + String(errKey || 'generic') + ']';
    const msgs = thread.getMessages() || [];
    for (let i = 0; i < msgs.length; i++) {
      let b = ''; try { b = msgs[i].getPlainBody() || ''; } catch (e) { /* skip unreadable */ }
      if (b.indexOf(marker) !== -1) return false;   // already told them this exact error
    }
    thread.reply(String(body || '') + '\n\n' + marker);
    return true;
  } catch (e) { return false; }   // a reply must never break the booking run
}

// NEVER DEFAULT A LANGUAGE — MODIFICATIONS. True when a modification STATED a new
// language we cannot map to a tour we run. The caller must then NOT apply the change
// (it would default to English and move the guest to the wrong-language tab): the
// existing booking is left exactly as it is, the thread gets ONE plain-language
// reply, is kept UNREAD, and is left UNprocessed so management sees it and fixes the
// parser. It is applied automatically on the next sync once the language is readable.
// A modification that does NOT restate the language (uncertain=false) is unaffected.
function modificationLanguageRefused_(thread, uncertain, context) {
  if (!uncertain) return false;
  let subj = '';
  try { subj = (thread && thread.getFirstMessageSubject()) || ''; } catch (e) { /* best-effort */ }
  logError_('Modification language could not be read — change NOT applied (never defaulted)',
    'Subject: ' + subj, context);
  replyOncePerError_(thread, 'lang-unreadable',
    'Automatic note from the booking system:\n\n'
    + 'This change was NOT applied because the new tour language could not be read, and the '
    + 'system never guesses a language (it will not move a guest to the wrong-language tour). '
    + 'The booking is unchanged for now. Please check the parser for this email format; once it '
    + 'can read the language, the change is applied automatically on the next sync — nothing else '
    + 'to do here.\n\nSubject: ' + subj);
  safeMarkUnread_(thread);
  return true;
}

function safeArchive_(thread) {
  try { if (thread) thread.moveToArchive(); } catch (e) { /* ignore */ }
}

function safeTrash_(thread) {
  try { if (thread) thread.moveToTrash(); } catch (e) { /* ignore */ }
}

function safeAddLabel_(thread, labelName) {
  try {
    const label = getLabel_(labelName);
    if (thread && label) thread.addLabel(label);
  } catch (e) { /* ignore */ }
}

function safeRemoveLabel_(thread, labelName) {
  try {
    const label = getLabel_(labelName);
    if (thread && label) thread.removeLabel(label);
  } catch (e) { /* ignore */ }
}

function moveThreadOutOfInbox_(thread) {
  safeMarkRead_(thread);
  safeArchive_(thread);
}

// Mark a thread as fully handled: add the Processed label and mark it read. It does NOT
// archive — a processed booking email stays in the inbox until its tour is over (the inbox is
// the live list of upcoming tours; the Processed label tells the algorithm, and you, that the
// booking is already in the sheet).
function finalizeThreadProcessed_(thread) {
  safeAddLabel_(thread, RNR.LABELS.PROCESSED);
  safeMarkRead_(thread);
  recordResolvedThread_(thread);
  if (RNR_RUN_STATS_) RNR_RUN_STATS_.processed++;
}

// Remember a thread's subject once it is successfully processed, so any stale Errors-tab row
// about it can be removed at the end of the run.
function recordResolvedThread_(thread) {
  try {
    if (!RNR_RESOLVED_SUBJECTS_) return;
    const s = thread && thread.getFirstMessageSubject ? String(thread.getFirstMessageSubject() || '').trim() : '';
    if (s) RNR_RESOLVED_SUBJECTS_.add(s);
  } catch (e) { /* best-effort */ }
}

// Remove Errors-tab rows whose Details reference a subject we SUCCESSFULLY processed this run
// (an error that has since resolved shouldn't keep showing). Runs once at the end of a run —
// one read + a few deletes, not a scan per thread.
function pruneResolvedErrors_() {
  try {
    if (!RNR_RESOLVED_SUBJECTS_ || !RNR_RESOLVED_SUBJECTS_.size) return;
    const subjects = Array.from(RNR_RESOLVED_SUBJECTS_).filter(Boolean);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(RNR.SHEETS.ERRORS);
    if (!sh || sh.getLastRow() < 2) return;
    const n = sh.getLastRow() - 1;
    const details = sh.getRange(2, 3, n, 1).getValues();   // column C = Details
    for (let i = details.length - 1; i >= 0; i--) {
      const d = String(details[i][0] || '');
      if (d && subjects.some(s => d.indexOf(s) !== -1)) sh.deleteRow(i + 2);
    }
  } catch (e) { /* best-effort; a leftover error row is harmless */ }
}

// Like finalizeThreadProcessed_, but for a thread whose booking is CANCELLED: that tour will
// never run, so it also leaves the inbox straight away (archived).
function finalizeThreadCancelled_(thread) {
  safeAddLabel_(thread, RNR.LABELS.PROCESSED);
  safeMarkRead_(thread);
  if (RNR.ARCHIVE_CANCELLED_IMMEDIATELY) safeArchive_(thread);
  recordResolvedThread_(thread);
  if (RNR_RUN_STATS_) RNR_RUN_STATS_.processed++;
}

// Strip every RNR-managed label this source uses from a thread except the ones in keep[]. Used
// when a booking is cancelled (keep = [cancel]) or completed (keep = [done] — strip everything,
// including Processed).
function stripSourceLabelsExcept_(thread, cfg, keep) {
  const all = [cfg.confirm, cfg.modify, cfg.cancel, RNR.LABELS.PROCESSED].filter(Boolean);
  all.forEach(labelName => {
    if (keep.indexOf(labelName) === -1) safeRemoveLabel_(thread, labelName);
  });
  keep.forEach(labelName => { if (labelName) safeAddLabel_(thread, labelName); });
}


/******************************************************
 * 6. WEBSITE BOOKINGS
 ******************************************************/

function websiteParamsToBooking_(p) {
  const date = normalizeDate_(p.tour_date);
  const time = normalizeTime_(p.tour_time);
  const language = normalizeLanguage_(p.language);

  return normalizeBooking_({
    name: p.name,
    phone: cleanPhone_(p.phone),
    guests: Number(p.guests || 1),
    date,
    time,
    language,
    source: RNR.SOURCE.WEBSITE,
    income: 0,
    bookingId: generateWebsiteBookingId_(date, p.name, p.phone, p.guests),
    notes: p.message,
    hasExplicitGuests: true,
    hasExplicitDate: true,
    hasExplicitTime: true,
    hasExplicitIncome: true
  });
}




// A unique website booking id: "RR" + a short MD5 hash of date|name|phone|guests + a timestamp.
function generateWebsiteBookingId_(date, name, phone, guests) {
  const d = dateKey_(date) || Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd');

  const base = [
    d,
    cleanText_(name),
    cleanPhoneKey_(phone),
    String(guests || 1),
    String(new Date().getTime())
  ].join('|');

  const hash = Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, base)
  ).replace(/[^A-Z0-9]/gi, '').slice(0, 9).toUpperCase();

  return 'RR' + hash;
}


// Deterministic fallback booking id (NO timestamp) for sources whose emails may lack a stable
// platform reference (e.g. some Free Tour notifications). Being stable, re-processing the same
// booking dedupes cleanly.
function generateFallbackBookingId_(prefix, date, name, phone, guests) {
  const base = [
    prefix,
    dateKey_(date),
    normalizeNameKey_(name),
    cleanPhoneKey_(phone),
    String(guests || 1)
  ].join('|');

  const hash = Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, base)
  ).replace(/[^A-Z0-9]/gi, '').slice(0, 10).toUpperCase();

  return prefix + hash;
}


// Send the guest their booking confirmation via Brevo's transactional email (a template +
// params). Throws on a missing email, missing Brevo config, or an API error.
function sendWebsiteConfirmationViaBrevo_(booking, params) {
  const email = cleanText_(params.email);
  if (!email) throw new Error('Missing website customer email');

  const props = PropertiesService.getScriptProperties();
  const apiKey = props.getProperty('BREVO_API_KEY');
  const templateId = Number(props.getProperty('BREVO_TEMPLATE_ID'));

  if (!apiKey || !templateId) throw new Error('Brevo API key or template ID missing');

  const payload = {
    to: [{ email: email, name: booking.name }],
    templateId: templateId,
    params: {
      NAME: booking.name || '',
      TOUR_DATE: booking.date
        ? Utilities.formatDate(booking.date, 'Europe/Madrid', 'EEE, d MMM yyyy')
        : '',
      TOUR_TIME: normalizeTime_(booking.time),
      BOOKING_ID: booking.bookingId || '',
      GUESTS: String(booking.guests || ''),
      MESSAGE: String(params.message || ''),
      RECEIPT_URL: String(params.receiptUrl || '')   // Stripe hosted receipt, for a "view receipt" button
    }
  };

  const res = UrlFetchApp.fetch('https://api.brevo.com/v3/smtp/email', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'api-key': apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  if (res.getResponseCode() >= 300) {
    throw new Error('Brevo error: ' + res.getContentText());
  }
}


// Email management a "NEW WEBSITE RESERVATION" alert. It carries machine-readable DateKey/Time24
// lines so the confirmation pass can reconstruct the booking and mark the thread Processed.
function sendWebsiteReservationAlert_(booking, params) {
  const subject = 'NEW WEBSITE RESERVATION - Roots & Roads';

  const body =
    'A new website reservation has been received.\n\n' +
    'Language: ' + safeString_(booking.language) + '\n' +
    'Name: ' + safeString_(booking.name) + '\n' +
    'Email: ' + safeString_(params.email) + '\n' +
    'Phone: ' + safeString_(booking.phone) + '\n' +
    'Guests: ' + safeString_(booking.guests) + '\n' +
    'Tour date: ' + (
      booking.date ? Utilities.formatDate(booking.date, 'Europe/Madrid', 'EEE, d MMM yyyy') : ''
    ) + '\n' +
    'Time: ' + safeString_(booking.time) + '\n' +
    'Source: ' + safeString_(booking.source) + '\n' +
    'Booking ID: ' + safeString_(booking.bookingId) + '\n' +
    // Machine-readable lines so the confirmation pass can reconstruct the
    // booking unambiguously (used to mark the thread Processed / self-heal).
    'DateKey: ' + (dateKey_(booking.date) || '') + '\n' +
    'Time24: ' + normalizeTime_(booking.time) + '\n\n' +
    'Message:\n' + safeString_(params.message);

  MailApp.sendEmail({ to: RNR.INTERNAL_ALERT_TO, subject, body });
}


/******************************************************
 * 7. CONFIRMATIONS
 ******************************************************/

// Process every Confirmations label (one per source) into booking rows, then the website
// alerts. Each source's label + source tag comes from the sourceConfigs_ registry.
function processConfirmations_() {
  processConfirmationLabel_(RNR.LABELS.VIATOR_CONFIRM, RNR.SOURCE.VIATOR);
  processConfirmationLabel_(RNR.LABELS.GURUWALK_CONFIRM, RNR.SOURCE.GURUWALK);
  processConfirmationLabel_(RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG);
  processConfirmationLabel_(RNR.LABELS.FREETOUR_CONFIRM, RNR.SOURCE.FREETOUR);

  // Airbnb forwarded emails may already be read, so process them separately
  // (harmless: this system never branches on read/unread anyway).
  processConfirmationLabel_(RNR.LABELS.AIRBNB_CONFIRM, RNR.SOURCE.AIRBNB);

  // Website reservations are authored by doPost (the webhook), not by an email.
  // Their alert email still needs to be marked Processed like every other
  // confirmation, and doubles as a backup source if the row was ever lost.
  processWebsiteConfirmations_();
}


// Parse our own "NEW WEBSITE RESERVATION" alert back into a booking. The alert is our email so
// the format is fixed; the machine "DateKey"/"Time24" lines make the date/time unambiguous.
// Returns null if it isn't a complete website alert.
function parseWebsiteAlert_(message) {
  const body = getBestMessageText_(message) || '';
  const get = re => { const m = body.match(re); return m ? String(m[1]).trim() : ''; };
  const bookingId = get(/Booking ID:\s*(\S+)/i);
  const dateKey = get(/DateKey:\s*(\d{4}-\d{2}-\d{2})/i);
  if (!bookingId || !dateKey) return null;   // not a parseable website alert

  // The paid amount the site put on an "Income:" line (e.g. "Income: 46.80 EUR").
  // Older alerts had no such line -> 0, exactly as before. Accept a comma decimal.
  const incomeStr = get(/Income:\s*([0-9]+(?:[.,][0-9]+)?)/i);
  const income = incomeStr ? Number(incomeStr.replace(',', '.')) : 0;

  // Partner discount code (optional): record it in Notes so the sheet shows which
  // booking used which code, and a ledger reconcile can match the two.
  const discountCode = get(/Discount code:\s*(\S+)/i);

  return normalizeBooking_({
    name: get(/Name:\s*(.+)/i),
    phone: cleanPhone_(get(/Phone:\s*(.+)/i)),
    guests: Number(get(/Guests:\s*(\d+)/i)) || 1,
    date: normalizeDate_(dateKey),
    time: normalizeTime_(get(/Time24:\s*([0-9: APM]+)/i) || get(/Time:\s*(.+)/i)),
    language: normalizeLanguage_(get(/Language:\s*(.+)/i)),
    languageUncertain: !languageRecognised_(get(/Language:\s*(.+)/i)),   // never default: stated-but-unknown is refused upstream
    source: RNR.SOURCE.WEBSITE,
    income: income,
    bookingId: bookingId,
    notes: discountCode ? ('Discount ' + discountCode) : '',
    hasExplicitGuests: true, hasExplicitDate: true, hasExplicitTime: true, hasExplicitIncome: true
  });
}


// Turn every website-alert thread into a booking row AND the guest's confirmation email, then
// mark it Processed (like OTA confirmations). The Stripe backend writes no sheet row and sends
// no guest email — it only emails this alert — so this pass is the SINGLE place a website
// booking becomes a row + a guest confirmation. upsert uses allowUpdate=false so it never
// disturbs an existing row or a manager's edits; the guest email is fire-once per Booking ID
// and best-effort, so it can never block the row or the thread being finalized.
function processWebsiteConfirmations_() {
  const threads = getThreadsSafe_(RNR.LABELS.WEB_CONFIRM);
  const props = PropertiesService.getScriptProperties();
  for (const thread of threads) {
    if (!runHasTimeLeft_()) break;
    try {
      thread.getMessages().forEach(m => {
        const b = parseWebsiteAlert_(m);
        if (!b || !isValidBooking_(b)) return;
        upsertActiveBooking_(b, false);                  // self-heal only if absent
        sendWebsiteGuestConfirmationOnce_(b, m, props);  // guest email: fire-once + best-effort
      });
      finalizeThreadProcessed_(thread);   // stop re-scanning this alert
    } catch (e) {
      logError_('processWebsiteConfirmations_', e, RNR.LABELS.WEB_CONFIRM);
    }
  }
}


// Pull the guest's email out of our own website alert body (the "Email: a@b.com" line).
// Returns '' when the line is absent so the caller can skip quietly.
function parseWebsiteAlertEmail_(message) {
  const body = getBestMessageText_(message) || '';
  const m = body.match(/Email:\s*([^\s<>]+@[^\s<>]+)/i);
  return m ? cleanText_(m[1]) : '';
}


// Pull the Stripe receipt link out of our own website alert body (the "Receipt: https://..."
// line). Returns '' when absent (older alerts, or a charge without a receipt) so the guest
// email simply omits the receipt button.
function parseWebsiteAlertReceipt_(message) {
  const body = getBestMessageText_(message) || '';
  const m = body.match(/Receipt:\s*(https?:\/\/\S+)/i);
  return m ? String(m[1]).trim() : '';
}


// Send the website guest their Brevo confirmation exactly once per Booking ID, reusing this
// project's working Brevo config. Fire-once via a Script Property so a thread with several
// messages, or a re-run before the thread is finalized, can't email the guest twice.
// Best-effort: a send failure is logged, never thrown, so it can never block the row upsert
// or the thread being marked Processed (the row is the record; the email is secondary).
function sendWebsiteGuestConfirmationOnce_(booking, message, props) {
  const bookingId = booking.bookingId || '';
  if (!bookingId) return;
  const key = 'webconf_' + bookingId;
  if (props.getProperty(key)) return;              // already handled this booking

  const email = parseWebsiteAlertEmail_(message);
  if (!email) { props.setProperty(key, 'no-email'); return; }   // nothing to send to

  const receiptUrl = parseWebsiteAlertReceipt_(message);   // Stripe receipt link (may be '')

  try {
    sendWebsiteConfirmationViaBrevo_(booking, { email: email, message: '', receiptUrl: receiptUrl });
    props.setProperty(key, '1');                   // sent -> never again
  } catch (e) {
    logError_('sendWebsiteGuestConfirmationOnce_', e, RNR.LABELS.WEB_CONFIRM);  // logged, not retried
  }
}


// True when a thread filed under Confirmations is really a modification or a
// cancellation. Gmail groups a booking's confirmation, modification and cancellation
// into one conversation, and OTA subjects overlap ("Booking detail change: … GYG…"
// also matches the broad "Booking -" confirmation filter). Classified from the text
// (the same wording the parsers route on), so it works even when the message alone
// can't produce a complete booking.
function threadIsModifyOrCancel_(thread) {
  try {
    return thread.getMessages().some(m => {
      const s = (m.getSubject() || '') + '\n' + getBestMessageText_(m);
      return /booking detail change|cambio en los datos|reprogramad|rebooked|ha vuelto a reservar|se ha modificado|modificad|amend|updated booking/i.test(s) ||
             /cancel(?:led|ed|lation)?|cancelad|cancelaci[oó]n|anulad/i.test(s);
    });
  } catch (e) {
    return false;   // unreadable thread -> fall back to the parse-based check
  }
}


// Process one source's Confirmations label into booking rows. A thread is only marked Processed
// once at least one valid booking was actually registered (inserted, or legitimately skipped as
// already-done/cancelled/superseded) — "Processed" must mean "in the sheet".
function processConfirmationLabel_(labelName, source) {
  const threads = getThreadsSafe_(labelName);

  for (const thread of threads) {
    if (!runHasTimeLeft_()) break;

    try {
      const bookings = uniqueBookings_(parseThread_(thread, source, 'confirm'));

      if (!bookings.length) {
        // A thread under Confirmations can legitimately contain NO
        // confirmation:
        //   - Gmail groups a booking's confirmation, modification and
        //     cancellation into ONE conversation, so the thread carries
        //     several of our labels at once;
        //   - OTA subjects overlap ("Booking detail change: - S779080 - GYG…"
        //     also matches the broad "Booking -" confirmation filter).
        // Those threads are owned by the modification / cancellation passes.
        // Skip them SILENTLY and, critically, do NOT mark them Processed here
        // — those passes run after this one and select threads with the same
        // "not yet Processed" search, so finalising now would make them skip
        // the thread entirely.
        // Ownership is decided by CLASSIFICATION as well as by a full parse: a "Booking detail
        // change" carries only the reference + the new date, so it can never yield a complete
        // booking on its own (the modification pass looks the original up by id), and must not
        // be logged as a bogus "Confirmation parse failed".
        const ownedElsewhere = parseThread_(thread, source, 'any').length > 0 ||
                               threadIsModifyOrCancel_(thread);
        if (ownedElsewhere) continue;

        // Nothing parsed in ANY mode -> a genuine parser/misfile problem (e.g. an OTA changed
        // its email template). Logged on EVERY run (logError_ dedupes by type+subject within
        // 24h, so it can't flood), which turns a silent multi-hour gap — an unparsed confirmation
        // nobody sees until the daily audit — into an immediate signal on the Status/Errors tabs.
        // Not marked Processed, so it keeps being retried and self-heals once the parser is fixed.
        logError_('Confirmation parse failed (no booking found)',
          'Subject: ' + (thread.getFirstMessageSubject() || ''), labelName);
        flagUnprocessedConfirmation_(thread, labelName);   // count + mark UNREAD (no email)
        continue;
      }

      // PROCESSED MUST MEAN REGISTERED. We only finalise the thread as
      // Processed when at least one valid booking was actually accounted for
      // (inserted, or legitimately skipped because it is already completed or
      // cancelled). A thread that parsed only INVALID bookings is NOT marked
      // Processed — otherwise the booking silently vanishes behind a green
      // label. It stays for the next run + reconcile to recover.
      // NEVER DEFAULT A LANGUAGE. A booking whose tour language we could not read
      // is REFUSED — we never guess a tour and risk putting a guest on the wrong
      // one. Such bookings are handled below (one reply + left UNREAD + UNprocessed);
      // skip them here so they never land defaulted and never count as registered.
      const uncertain = bookings.filter(b => b.languageUncertain);

      let registered = 0;
      for (const booking of bookings) {
        if (booking.languageUncertain) continue;                          // never default -> refused below
        if (!isValidBooking_(booking)) continue;
        if (isCompleted_(booking)) { registered++; continue; }            // already run -> handled
        if (isBookingCancelledByEmail_(booking)) { registered++; continue; } // cancelled -> handled
        // Superseded by a modification (Guruwalk issues a new code): handled, so
        // mark Processed but do NOT re-insert the stale code. Only the AUDIT
        // re-reads Processed confirmations, so only it can resurrect one — the
        // fast run never sees a superseded (already-Processed) confirmation.
        if (!RNR_SKIP_PROCESSED_ && getSupersededIds_()[normalizeId_(booking.bookingId)]) { registered++; continue; }
        // Confirmations INSERT only. Once the row exists, management edits
        // are authoritative; audits re-reading this email will not revert
        // them. Changes flow in through modification emails only.
        upsertActiveBooking_(booking, false);
        registered++;
      }

      // LANGUAGE — NEVER DEFAULTED. If ANY booking's language could not be read, we
      // refuse the whole thread: reply ONCE with a plain-language note, keep it
      // UNREAD and UNprocessed, and never apply the Processed label (a green label
      // would hide a booking we never placed). Management sees the unread email,
      // fixes the parser, and the booking is added automatically on the next sync.
      // This runs BEFORE finalising, so a partly-good thread is still held until
      // the language is readable — we never finish a thread that hid a guest.
      if (uncertain.length) {
        const subj = thread.getFirstMessageSubject() || '';
        logError_('Language could not be read — booking NOT added (never defaulted)',
          'Subject: ' + subj, labelName);
        replyOncePerError_(thread, 'lang-unreadable',
          'Automatic note from the booking system:\n\n'
          + 'This reservation was NOT added to the tour list because its language could not be '
          + 'read, and the system never guesses a language (it will not risk putting a guest on '
          + 'the wrong-language tour). Please check the parser for this email format. Once it can '
          + 'read the language, the booking is added automatically on the next sync — nothing else '
          + 'to do here.\n\nSubject: ' + subj);
        flagUnprocessedConfirmation_(thread, labelName);   // marks UNREAD + records the stuck stat
        continue;                                          // do NOT mark Processed
      }

      if (!registered) {
        // A thread that parsed only INVALID bookings (e.g. a missing time from a
        // template change) is left UNprocessed and logged on EVERY run — same
        // dedup as above — so a booking can never silently vanish behind a green
        // label for hours. Maxim: cannot miss a booking.
        logError_('Confirmation NOT registered (no valid booking) — left unprocessed',
          'Subject: ' + (thread.getFirstMessageSubject() || ''), labelName);
        flagUnprocessedConfirmation_(thread, labelName);   // count + mark UNREAD (no email)
        continue;   // do NOT mark Processed — the label would be a lie
      }

      // Registered -> Processed is now truthful. The confirm label stays in
      // place; it only changes on cancel or done.
      finalizeThreadProcessed_(thread);

    } catch (e) {
      // Log-and-continue: never let one thread kill the whole label pass.
      logError_('processConfirmationLabel_ ' + source, e, labelName);
    }
  }
}


// The normalised booking ids currently on the active language tabs.
function activeBookingIdSet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const set = {};
  activeSheetNames_().forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 8, sh.getLastRow() - 1, 1).getValues().forEach(r => {
      const id = normalizeId_(r[0]); if (id) set[id] = true;
    });
  });
  return set;
}

// The booking id in a confirmation / cancellation / modification SUBJECT, in the form the sheet
// stores it: GYG… (GetYourGuide), BR-… (Viator), BAR+number (Guruwalk, whose subjects show only
// the number). Empty when no id can be read; callers then fall back to a full parse, so a
// subject-format change can only cost speed, never a missed booking.
function confirmationIdFromSubject_(subject) {
  const s = String(subject || '');
  let m = s.match(/\b(GYG[A-Z0-9]{5,})\b/i);  if (m) return m[1].toUpperCase();
  m = s.match(/\b(BR-\d+)\b/i);               if (m) return m[1].toUpperCase();
  m = s.match(/\bbooking\s+(\d{5,})\b/i);      if (m) return 'BAR' + m[1];
  return '';
}

// Cheap pre-filter for the reconcile: a SINGLE-message confirmation whose id is already on the
// sheet is fully represented, so skip its body read. Anything with more than one message (it
// might also carry a modification for a different code) is always parsed — so the pre-filter can
// never miss a booking.
function reconcileThreadAlreadyCovered_(thread, activeIds) {
  try {
    if (thread.getMessageCount() !== 1) return false;
    const id = normalizeId_(confirmationIdFromSubject_(thread.getFirstMessageSubject()));
    return !!(id && activeIds[id]);
  } catch (e) { return false; }
}

// SAFETY NET — the booking list must always hold EVERY confirmed, upcoming, non-cancelled
// booking, so this reads the confirmations straight from Gmail and re-inserts any that are
// missing. Runs on every audit (and in recoverMissingBookings), so a booking that never landed
// OR was later removed is put back automatically — the list self-heals.
//
// It scans the WHOLE Confirmations label, not just the inbox, so it also catches a confirmation
// archived out of the inbox while its tour is still upcoming. With `includeDone` it ALSO scans
// the Done label — the last place a still-upcoming booking could hide if an earlier step wrongly
// archived it. Past tours are dropped by isCompleted_, cancelled/superseded by their own guards,
// so ONLY genuinely-missing upcoming bookings are recovered. It scans the whole label (not a
// newest-N cap, which would lose a booking made months ahead); a cheap pre-filter + per-thread
// time-gating keep it inside the run budget, and it parses in permissive 'any' mode so a
// confirmation sharing a thread with a modification isn't dropped.
function reconcileConfirmationsToBookingList_(includeDone) {
  const ctx = { activeIds: activeBookingIdSet_(), superseded: getSupersededIds_(), recovered: 0 };

  reconcileSourceConfigs_().forEach(cfg => {
    if (!cfg.confirm) return;
    const labelNames = [cfg.confirm];
    if (includeDone && cfg.done) labelNames.push(cfg.done);   // deep sweep: the Done label too
    labelNames.forEach(labelName => {
      if (!runHasTimeLeft_()) return;
      let threads = [];
      try { threads = GmailApp.search(searchTokenForLabel_(labelName), 0, RNR.MAX_RECONCILE_THREADS) || []; } catch (e) { return; }
      threads.forEach(thread => reconcileOneThread_(thread, cfg, ctx, labelName));
    });
  });

  if (ctx.recovered) console.log('Reconcile recovered ' + ctx.recovered + ' missing booking(s).');
  return ctx.recovered;
}

// Sources the reconcile safety-net sweeps: the OTA list PLUS the Website source.
// Website reservations are authored by the webhook (doPost), not an OTA email, so they
// never pass through the OTA confirmation passes — without this the reconcile could not
// recover a lost Website row. Website has no cancel/modify emails, so a confirm + done
// label is all reconcile needs. Kept separate from sourceConfigs_() so the OTA-only call
// sites (cancel, modify, completion sweeps) are untouched — only the safety-net gains it.
function reconcileSourceConfigs_() {
  return sourceConfigs_().concat([{
    source: RNR.SOURCE.WEBSITE,
    confirm: RNR.LABELS.WEB_CONFIRM,
    done: RNR.LABELS.WEB_DONE
  }]);
}

// Recover any missing, valid, UPCOMING booking from ONE confirmation/Done thread. Skips
// a thread whose booking is already present, cancelled, or already completed.
function reconcileOneThread_(thread, cfg, ctx, labelName) {
  if (!runHasTimeLeft_()) return;
  try {
    if (reconcileThreadAlreadyCovered_(thread, ctx.activeIds)) return;   // present single-message -> skip body read
    uniqueBookings_(parseThread_(thread, cfg.source, 'any')).forEach(bk => {
      const nb = normalizeBooking_(bk);
      if (!isValidBooking_(nb) || nb.isCancellation) return;   // not a full booking, or a cancellation line
      if (isCompleted_(nb)) return;                            // already ran -> Done, correctly absent
      if (isBookingCancelledByEmail_(nb)) return;              // legitimately cancelled -> don't resurrect
      const id = normalizeId_(nb.bookingId);
      if (!id || ctx.activeIds[id] || ctx.superseded[id]) return;   // already present, or a modification replaced this code
      upsertActiveBooking_(nb, false);
      ctx.activeIds[id] = true;
      ctx.recovered++;
      logError_('RECOVERED a confirmed booking that was missing from the list',
        nb.bookingId + '  ' + nb.name + '  ' + dateKey_(nb.date) + ' ' + normalizeTime_(nb.time), labelName);
    });
  } catch (e) {
    logError_('reconcileOneThread_ ' + cfg.source, e, labelName);
  }
}

// True at most once per ~20h (Script-Property throttle) — gates the heavier Done
// deep-sweep so the audit runs it about once a day, not every run.
function deepReconcileDue_() {
  try {
    const p = PropertiesService.getScriptProperties();
    const last = Number(p.getProperty('RNR_LAST_DEEP_RECONCILE') || 0);
    if (Date.now() - last < 20 * 3600000) return false;
    p.setProperty('RNR_LAST_DEEP_RECONCILE', String(Date.now()));
    return true;
  } catch (e) { return false; }
}

// Booking codes a MODIFICATION has SUPERSEDED. Guruwalk issues a NEW code when a walker
// moves their booking and references the OLD code as the "previous booking". That old
// confirmation email still sits in Gmail, so the reconcile would re-add the stale booking
// and UNDO the move. We collect the superseded (previous) codes from the modification
// emails so the reconcile skips them — bounded scans of the Guruwalk Modifications label
// AND recent Done (a Guruwalk move often threads into the original, now-completed
// conversation). GYG/Viator keep the SAME code on a modification, so they never appear here.
function supersededBookingIds_() {
  const superseded = {};
  const scan = (labelName, source, limit) => {
    if (!labelName) return;
    let label; try { label = GmailApp.getUserLabelByName(labelName); } catch (e) { return; }
    if (!label) return;
    let threads; try { threads = label.getThreads(0, limit) || []; } catch (e) { return; }
    threads.forEach(thread => {
      if (!runHasTimeLeft_()) return;
      thread.getMessages().forEach(msg => {
        let parsed; try { parsed = parseModificationMessage_(msg, source); } catch (e) { return; }
        const oldId = parsed && parsed.oldBooking ? normalizeId_(parsed.oldBooking.bookingId) : '';
        const newId = parsed && parsed.newBooking ? normalizeId_(parsed.newBooking.bookingId) : '';
        if (oldId && oldId !== newId) superseded[oldId] = true;
      });
    });
  };
  scan(RNR.LABELS.GURUWALK_MODIFY, RNR.SOURCE.GURUWALK, RNR.MAX_THREADS_AUDIT);
  scan(RNR.LABELS.GURUWALK_DONE, RNR.SOURCE.GURUWALK, 80);
  return superseded;
}

// Remove any ACTIVE row whose booking id a modification has superseded. The move itself
// removes the old code, but the still-in-Gmail old confirmation can re-add it. Idempotent,
// audit-only.
function removeSupersededActiveBookings_() {
  const superseded = getSupersededIds_();
  if (!Object.keys(superseded).length) return 0;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let removed = 0;
  activeSheetNames_().forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    const ids = sh.getRange(2, 8, sh.getLastRow() - 1, 1).getValues();
    const del = [];
    ids.forEach((r, i) => { if (superseded[normalizeId_(r[0])]) del.push(i + 2); });
    del.sort((a, b) => b - a).forEach(row => { withRetry_(() => sh.deleteRow(row)); removed++; });
  });
  if (removed) console.log('Removed ' + removed + ' superseded booking row(s).');
  return removed;
}

// Apply modifications that landed under the DONE label instead of Modifications. A
// Guruwalk/Free Tour move threads into the ORIGINAL booking's conversation; once that tour
// date passes the thread is archived to Done, so the normal modification pass (which reads
// only the Modifications label) never sees it and the move is lost (the booking keeps its
// old past date). Re-running the modification handler over Done fixes it.
// processModificationThread_ is a no-op on a thread with no modification and idempotent on
// one that has it, so this is safe every audit. Audit-only (bounded).
function processStrayModifications_() {
  [RNR.SOURCE.GURUWALK, RNR.SOURCE.FREETOUR].forEach(source => {
    const cfg = sourceConfigs_().find(c => c.source === source);
    if (!cfg || !cfg.modify || !cfg.done || !runHasTimeLeft_()) return;
    let label; try { label = GmailApp.getUserLabelByName(cfg.done); } catch (e) { return; }
    if (!label) return;
    let threads; try { threads = label.getThreads(0, 80) || []; } catch (e) { return; }
    threads.forEach(thread => {
      if (!runHasTimeLeft_()) return;
      try { processModificationThread_(thread, source); }
      catch (e) { logError_('processStrayModifications_ ' + source, e, cfg.done); }
    });
  });
}

// Manual entry point: clean up modification aftermath WITHOUT the heavy confirmation
// re-read (so it never runs out of time). Removes any active row a modification superseded
// (a resurrected old Guruwalk code) and applies any modification stuck under the Done label
// (a move that threaded into the original booking). Idempotent; safe to re-run.
function fixModificationsNow() {
  RNR_RUN_STARTED_AT_ = Date.now();
  resetRunCaches_();
  RNR_SKIP_PROCESSED_ = false;
  const removed = removeSupersededActiveBookings_();
  processStrayModifications_();
  const msg = 'Done. Removed ' + removed + ' superseded row(s) and applied any Done-stuck modifications.';
  console.log(msg);
  return msg;
}

// One-click full recovery. Run from the editor to bring the sheet back in line with Gmail:
// re-inserts EVERY upcoming confirmed booking in the inbox that is missing from the language
// tabs, then dedupes, sorts and rebuilds the Portal Feed so the portal reflects it at once.
// Uses the full time budget (only the reconcile runs, not the other audit phases), so a
// large backlog clears in one pass. Safe + idempotent: an already-present booking is skipped.
function recoverMissingBookings() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { const m = 'Another run is active — wait a moment and run again.'; console.log(m); return m; }
  RNR_RUN_STARTED_AT_ = Date.now();
  resetRunCaches_();
  RNR_SKIP_PROCESSED_ = false;
  try {
    ensureSheets_();
    const n = reconcileConfirmationsToBookingList_(true);   // deep: Confirmations AND Done labels
    dedupeActiveSheets_();
    sortActiveSheets_();
    safeRebuildPortalFeed_();
    const msg = n
      ? ('Recovered ' + n + ' missing booking(s). Every upcoming confirmed booking is now on the language tabs and the portal.')
      : 'No missing bookings — every confirmed upcoming booking is already on the list.';
    console.log(msg);
    return msg;
  } finally {
    lock.releaseLock();
  }
}

// DIAGNOSE one booking id: print how each of its emails parses, so a booking that won't land can
// be pinned to the exact field. Run from the editor:  diagnoseBooking('GYGN6BZYAAHH')  then read
// the Execution log.
function diagnoseBooking(idInput) {
  const id = normalizeId_(idInput || 'GYGN6BZYAAHH');
  console.log('Diagnosing booking id: ' + id);
  let found = false;
  sourceConfigs_().forEach(cfg => {
    ['confirm', 'modify', 'cancel', 'done'].forEach(k => {
      const labelName = cfg[k]; if (!labelName) return;
      let label; try { label = GmailApp.getUserLabelByName(labelName); } catch (e) { return; }
      if (!label) return;
      let threads = []; try { threads = label.getThreads(0, RNR.MAX_THREADS_AUDIT) || []; } catch (e) { return; }
      threads.forEach(thread => {
        const subj = thread.getFirstMessageSubject() || '';
        const hit = normalizeId_(subj).indexOf(id) !== -1 ||
          thread.getMessages().some(m => normalizeId_(getBestMessageText_(m)).indexOf(id) !== -1);
        if (!hit) return;
        found = true;
        console.log('--- under ' + labelName + ' | subject: ' + subj);
        thread.getMessages().forEach((m, mi) => {
          let b; try { b = parseThread_({ getMessages: () => [m] }, cfg.source, 'any')[0]; } catch (e) { b = null; }
          if (!b) { console.log('  msg#' + mi + ': parsed -> null (subject: ' + (m.getSubject() || '') + ')'); return; }
          console.log('  msg#' + mi +
            ': id=' + b.bookingId + ' name=' + JSON.stringify(b.name) +
            ' date=' + (b.date ? dateKey_(b.date) : '(NONE)') + ' time=' + b.time +
            ' lang=' + b.language + ' guests=' + b.guests +
            ' | valid=' + isValidBooking_(b) + ' completed=' + isCompleted_(b) +
            ' cancelledByEmail=' + isBookingCancelledByEmail_(b));
        });
      });
    });
  });
  if (!found) console.log('That id is under NO booking label in the scanned window (check the Gmail filter).');
}


/******************************************************
 * 8. CANCELLATIONS
 ******************************************************/

// Process every source's Cancellations label (remove the cancelled booking's row + finalise the
// cancellation thread).
function processCancellations_() {
  sourceConfigs_().forEach(cfg => {
    if (!cfg.cancel) return;
    if (!runHasTimeLeft_()) return;
    processCancellationLabel_(cfg.cancel, cfg.source);
  });
}


// Process one source's Cancellations label. A thread is only finalised once we've actually
// identified and removed the booking it cancels; a cancellation we can't pin to a booking is
// left unprocessed and logged, so it stays visible and retried.
function processCancellationLabel_(labelName, source) {
  // Fast runs skip Cancel threads already marked Processed (nothing left to
  // do for a cancellation that was already fully applied last run); the
  // audit re-reads all of them. New cancellation emails are never Processed
  // yet, so they are always seen on the very next run of either kind.
  const threads = getThreadsSafe_(labelName);

  for (const thread of threads) {
    if (!runHasTimeLeft_()) break;

    try {
      const cancellations = cancellationBookingsFromThread_(thread, source);

      // PROCESSED MUST MEAN PROCESSED: only finalise the cancellation once we
      // have actually identified the booking it cancels (by id or name) and
      // removed it. A cancellation email we cannot pin to a booking is left
      // unprocessed and logged, so it is visible and retried — never hidden
      // behind a green label.
      let acted = 0;
      for (const cancelled of cancellations) {
        if (!cancelled.bookingId && !cancelled.name) continue;

        // A booking rebooked THIS run (GYG "reprogramada" reuses the same
        // code) must survive a stale cancellation email for that code.
        if (isReinstated_(source, cancelled.bookingId)) { acted++; continue; }

        removeActiveBooking_(cancelled, true);   // lenient: a cancellation may lack a phone/id (Airbnb)
        acted++;
        if (cancelled.bookingId) {
          removeActiveBookingBySourceAndId_(source, cancelled.bookingId);
          // The tour will never run: pull its confirmation email out of the
          // inbox too (targeted search, so it works even if that confirmation
          // was already marked Processed). This runs the moment the
          // cancellation is first seen — no wait for the twice-daily audit.
          archiveConfirmationThreadsById_(source, cancelled.bookingId);
        }
      }

      if (!acted) {
        // The thread is in a CANCELLATIONS label — Gmail already classified it as
        // a cancellation, so trust that instead of leaving it to retry forever.
        // Cancellation emails vary wildly (Viator's subject can read "New
        // Booking …" with the id only in the threaded confirmation; GetYourGuide
        // sends "Se ha cancelado una reserva … Número de referencia: GYG…" in
        // Spanish), so the per-source parser sometimes yields nothing. Pull an id
        // straight from the whole thread and act on it. A cancellation for a
        // booking that is no longer active is a completed NO-OP, not an error —
        // and we ALWAYS finalise, which is what stops the endless retry/flood.
        const id = extractBookingIdFromThread_(thread, source);
        if (id) {
          removeActiveBookingBySourceAndId_(source, id);     // no-op if already gone
          archiveConfirmationThreadsById_(source, id);
          recordResolvedThread_(thread);                     // clear any earlier error for it
        } else if (!RNR_SKIP_PROCESSED_) {
          logError_('Cancellation finalised with no readable booking id (nothing to remove)',
            'Subject: ' + (thread.getFirstMessageSubject() || ''), labelName);
        }
        finalizeThreadCancelled_(thread);   // leave the inbox now -> never retried again
        continue;
      }

      // Cancelled => the thread leaves the inbox now (that tour will never run).
      // Relabelling the matching Confirm/Modify threads to Cancel happens later
      // in reconcileCancelledThreadLabels_, after modifications have run.
      finalizeThreadCancelled_(thread);

    } catch (e) {
      logError_('processCancellationLabel_ ' + source, e, labelName);
    }
  }
}


/******************************************************
 * 8B. AUTOMATIC CANCELLATION FAIL-SAFES
 *
 * No new tabs, no new labels, no unread dependency, no manual review queue.
 ******************************************************/



// The sources that have a cancellation label.
function cancellationConfigs_() {
  return sourceConfigs_().filter(cfg => cfg.cancel);
}


// Build (once per run) the list of every booking that appears under any cancellation label,
// reused by all the fail-safe checks below. Respects the same Processed-skip as everything else
// on fast runs — a fully-applied cancellation has nothing left to protect against, and the audit
// re-scans everything regardless.
function getCancellationCache_() {
  if (RNR_CANCEL_CACHE_) return RNR_CANCEL_CACHE_;

  const items = [];

  cancellationConfigs_().forEach(cfg => {
    const threads = getThreadsSafe_(cfg.cancel);

    threads.forEach(thread => {
      if (!runHasTimeLeft_()) return;
      try {
        cancellationBookingsFromThread_(thread, cfg.source).forEach(b => {
          items.push(normalizeBooking_({
            ...b,
            source: cfg.source,
            emailSubject: thread.getFirstMessageSubject()
          }));
        });
      } catch (e) {
        logError_('getCancellationCache_ ' + cfg.source, e, cfg.cancel);
      }
    });
  });

  RNR_CANCEL_CACHE_ = items;
  return RNR_CANCEL_CACHE_;
}


// Parse the bookings a cancellation thread cancels. Unlike confirmations it keeps a code-less
// cancellation (Airbnb sends no code) — a cancellation is actionable from a name alone and is
// matched to its booking downstream by id OR date+time+name.
function cancellationBookingsFromThread_(thread, source) {
  const out = [];

  // Parse WITHOUT uniqueBookings_: that runs isValidBooking_, which REQUIRES a
  // bookingId — and a codeless cancellation (Airbnb sends no confirmation code)
  // would be silently dropped, so the cancelled tour never left the list. A
  // cancellation is actionable from a name alone; it is matched to its booking
  // downstream by id OR date+time+name (cancellationMatchesBooking_). Dedupe the
  // same way so a thread carrying the same cancellation twice yields one entry.
  parseThread_(thread, source, 'cancel').forEach(b => {
    // KEEP the parser's source: it may be "GYG" (our 2nd GetYourGuide account,
    // detected by recipient) rather than the config source "GetYourGuide". A
    // cancellation must carry the same source as the booking it cancels, or
    // cancellationMatchesBooking_ (same-source required) can never match it.
    const n = normalizeBooking_({ ...b, source: b.source || source });
    if (!(n.bookingId || n.name)) return;
    if (!out.some(x => cancellationMatchesBooking_(x, n))) out.push(n);
  });

  if (out.length) return out;

  // Fallback for Gmail-threaded emails where the visible subject still says
  // "New Booking" but the thread carries a cancellation-labelled message.
  // Only trust the id if the thread actually contains cancellation language.
  if (threadHasCancellationSignal_(thread)) {
    const bookingId = extractBookingIdFromThread_(thread, source);

    if (bookingId) {
      out.push(normalizeBooking_({
        bookingId,
        source,
        name: '',
        phone: '',
        guests: 1,
        date: new Date(),
        time: RNR.DEFAULT_TIME,
        language: RNR.LANGUAGE.ENGLISH,
        hasExplicitGuests: false,
        hasExplicitDate: false,
        hasExplicitTime: false,
        hasExplicitIncome: false
      }));
    }
  }

  return out;
}


// True when a thread actually contains cancellation language (English + Spanish — GYG/Free Tour
// arrive in Spanish here).
function threadHasCancellationSignal_(thread) {
  const subject = thread.getFirstMessageSubject() || '';
  const body = thread.getMessages()
    .map(m => (m.getSubject() || '') + '\n' + getBestMessageText_(m))
    .join('\n');

  return /cancelled|canceled|cancellation|acknowledge this cancellation|has cancelled a booking|has canceled a booking|cancelad|cancelaci[oó]n|anulad|reserva anulada/i
    .test(subject + '\n' + body);
}


// True if a booking has a matching cancellation email (and wasn't rebooked this run). The core
// "is this cancelled?" check used before inserting or keeping a row.
function isBookingCancelledByEmail_(booking) {
  const b = normalizeBooking_(booking);
  if (!b.source) return false;

  // A rebooked (reinstated) booking is active again despite any old
  // cancellation email that reused the same booking code.
  if (isReinstated_(b.source, b.bookingId)) return false;

  return getCancellationCache_().some(c => cancellationMatchesBooking_(c, b));
}


// The GYG "family": one booking id, several listings that can bill it.
// GetYourGuide issues one globally-unique id per booking, shared across the main
// account ('GetYourGuide'), our second-account 3-in-1 listing ('GYG'), and the
// prepaid Sagrada-exterior product ('GYG-SF'). A cancel/modify email can carry a
// different listing tag than the confirmation did, so for id matching we treat all
// three as one source. (Viator's SF product stays out — its ids live in a separate
// id space and must never be read as GYG.)
function isGygFamilySource_(s) {
  return s === RNR.SOURCE.GYG || s === RNR.SOURCE.GYG2 || s === RNR.SOURCE.SF_EXT;
}
// Our two Freetour.com accounts ('Free Tour' and 'Free-Tour') ride the SAME Free
// Tour labels/parser and share Freetour's globally-unique booking id — so a
// cancellation/modification tagged with one account still matches the other's
// row by id, exactly like the GYG family.
function isFreetourFamilySource_(s) {
  return s === RNR.SOURCE.FREETOUR || s === RNR.SOURCE.FREETOUR2;
}
function sourcesMatchForId_(a, b) {
  if (!a || !b) return false;
  if (a === b) return true;
  return (isGygFamilySource_(a) && isGygFamilySource_(b)) ||
         (isFreetourFamilySource_(a) && isFreetourFamilySource_(b));
}

// Collapse a row's listing tag to the source its Gmail threads live under.
// A GYG-family row is tagged by listing ('GYG', 'GYG-SF'), but every thread,
// cache, config and reinstatement key for it is built under the main
// 'GetYourGuide' source (those emails ride the GetYourGuide labels + parser).
// So when a row source has to look itself up in any of those, canonicalise it;
// Freetour's two accounts collapse the same way. Every other source is returned
// unchanged.
function threadSourceFor_(source) {
  if (isGygFamilySource_(source)) return RNR.SOURCE.GYG;
  if (isFreetourFamilySource_(source)) return RNR.SOURCE.FREETOUR;
  return source;
}


// True when a parsed cancellation refers to the same booking as an active row.
// Tries the platform id first (family-aware), then falls back to date+time plus
// phone-or-name for sources that carry no id — and only within the same source.
function cancellationMatchesBooking_(cancelled, booking) {
  const C = normalizeBooking_(cancelled);
  const B = normalizeBooking_(booking);

  if (!C.source || !B.source) return false;

  const cId = normalizeId_(C.bookingId);
  const bId = normalizeId_(B.bookingId);

  // Strongest signal: same platform id. GYG-family listings share one id, so a
  // 'GetYourGuide'-tagged cancellation still removes a 'GYG' (3-in-1) row.
  if (cId && bId && cId === bId && sourcesMatchForId_(C.source, B.source)) return true;

  // Human-data fallback (only trustworthy when a source with no id to compare):
  // keep it STRICT on source so two platforms never cross-cancel.
  if (C.source !== B.source) return false;
  const sameDate = C.dateKey && B.dateKey && C.dateKey === B.dateKey;
  const sameTime = normalizeTime_(C.time) && normalizeTime_(B.time) &&
                   normalizeTime_(C.time) === normalizeTime_(B.time);
  const samePhone = C.phoneKey && B.phoneKey && C.phoneKey === B.phoneKey;
  const compatibleName = namesCompatible_(C.name, B.name);

  return sameDate && sameTime && (samePhone || compatibleName);
}


// Sweep every active sheet and delete any row that has a matching cancellation
// email. Collects the row numbers first, then deletes bottom-up so earlier
// deletions don't shift the indexes of rows still to go.
function removeActiveBookingsThatHaveCancellationEmails_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  activeSheetNames_().forEach(sheetName => {
    const sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) return;

    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
    const deleteRows = [];

    rows.forEach((row, i) => {
      const b = rowToBooking_(row, sheetName);
      if (isBookingCancelledByEmail_(b)) deleteRows.push(i + 2);
    });

    deleteRows.sort((a, b) => b - a).forEach(row => sh.deleteRow(row));
  });
}


// Re-file every thread whose booking turned out to be cancelled.
// For each source, walk its Confirm and Modify threads: if a thread's booking id
// is in the cancellation cache and was NOT reinstated this run, strip the
// Confirm/Modify labels, add Cancel, mark Processed and archive. Runs AFTER
// processModifications_ so a same-run reschedule (markReinstated_) is already
// known and correctly skipped.
function reconcileCancelledThreadLabels_() {
  cancellationConfigs_().forEach(cfg => {
    const seen = new Set();

    [cfg.confirm, cfg.modify].filter(Boolean).forEach(labelName => {
      const threads = getThreadsSafe_(labelName);

      threads.forEach(thread => {
        if (!runHasTimeLeft_()) return;

        try {
          const threadKey = thread.getId();
          if (seen.has(threadKey)) return; // a thread could carry both labels

          const bookings = uniqueBookings_(parseThread_(thread, cfg.source, 'any'));
          const ids = bookings.map(b => normalizeId_(b.bookingId)).filter(Boolean);

          const threadId = normalizeId_(extractBookingIdFromThread_(thread, cfg.source));
          if (threadId) ids.push(threadId);

          const cancelledId = ids.find(id =>
            !isReinstated_(cfg.source, id) &&
            getCancellationCache_().some(c => c.source === cfg.source && normalizeId_(c.bookingId) === id)
          );

          if (cancelledId) {
            seen.add(threadKey);
            stripSourceLabelsExcept_(thread, cfg, [cfg.cancel]);
            finalizeThreadCancelled_(thread);
          }
        } catch (e) {
          logError_('reconcileCancelledThreadLabels_ ' + cfg.source, e, labelName);
        }
      });
    });
  });
}


function removeActiveBookingBySourceAndId_(source, bookingId) {
  const id = normalizeId_(bookingId);
  if (!id) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  activeSheetNames_().forEach(sheetName => {
    const sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) return;

    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
    const deleteRows = [];

    rows.forEach((row, i) => {
      const b = rowToBooking_(row, sheetName);
      // Family-aware: a GYG-family cancellation removes the matching GYG-family
      // row even if the listing tag differs (see sourcesMatchForId_).
      if (sourcesMatchForId_(b.source, source) && normalizeId_(b.bookingId) === id) deleteRows.push(i + 2);
    });

    deleteRows.sort((a, b) => b - a).forEach(row => sh.deleteRow(row));
  });
}


// Move one booking's Confirm/Modify thread(s) straight to Cancel, on demand.
// Used when a modification pass discovers mid-run that the booking it just
// computed is actually cancelled — outside the main reconcile sweep.
function moveMatchingThreadsToCancellationById_(source, bookingId) {
  const src = threadSourceFor_(source);   // a 'GYG' row resolves to the GetYourGuide config/threads
  const cfg = sourceConfigs_().find(c => c.source === src);
  if (!cfg || !cfg.cancel) return;

  const id = normalizeId_(bookingId);
  if (!id) return;

  const key = src + '|' + id;
  const confirmThread = getConfirmationThreadIndex_().get(key);
  const modifyThread = cfg.modify ? getModificationThreadIndex_().get(key) : null;

  [confirmThread, modifyThread].forEach(thread => {
    if (!thread) return;
    stripSourceLabelsExcept_(thread, cfg, [cfg.cancel]);
    finalizeThreadCancelled_(thread);
  });
}


// Pull a cancelled booking's confirmation/modification email out of the inbox.
// Searches Gmail by id directly rather than reading the thread indexes, because a
// targeted search still finds a thread that is already marked Processed (the
// indexes and the frequent-run sweeps skip Processed threads). Relabels to Cancel,
// marks Processed and archives; returns how many threads it handled.
function archiveConfirmationThreadsById_(source, bookingId) {
  const src = threadSourceFor_(source);   // a 'GYG' row resolves to the GetYourGuide config/threads
  const cfg = sourceConfigs_().find(c => c.source === src);
  if (!cfg) return 0;
  const id = normalizeId_(bookingId);
  if (!id || isReinstated_(src, id)) return 0;

  let archived = 0;
  [cfg.confirm, cfg.modify].filter(Boolean).forEach(labelName => {
    let threads = [];
    try { threads = GmailApp.search(searchTokenForLabel_(labelName) + ' "' + bookingId + '"', 0, 5) || []; }
    catch (e) { return; }
    threads.forEach(thread => {
      try {
        const ids = new Set(parseThread_(thread, src, 'any')
          .map(b => normalizeId_(b.bookingId)).filter(Boolean));
        const tid = normalizeId_(extractBookingIdFromThread_(thread, src));
        if (tid) ids.add(tid);
        if (!ids.has(id)) return;                 // guard against a fuzzy search hit
        stripSourceLabelsExcept_(thread, cfg, [cfg.cancel]);
        finalizeThreadCancelled_(thread);
        archived++;
      } catch (e) { /* skip a bad thread */ }
    });
  });
  return archived;
}


// Manual-removal support for the guide portal: a manager cancelled a booking that
// never produced a cancellation email, so nothing stops the reconcile floor from
// re-adding the still-confirmed row. We TRASH its confirmation (and modification)
// email across every source's labels so no sweep can resurrect it. Trash, not
// archive: a relabelled thread keeps its Confirmations label and would be re-read.
// Source-agnostic (the portal sends none) but verified by id so a fuzzy search hit
// can't trash the wrong thread. Called only via the ADMIN_KEY-guarded endpoint.
function trashBookingConfirmationById_(bookingId) {
  const id = normalizeId_(bookingId);
  if (!id) return 0;

  const targets = [];
  sourceConfigs_().forEach(cfg => {
    [cfg.confirm, cfg.modify].forEach(l => { if (l) targets.push({ label: l, source: cfg.source }); });
  });
  if (RNR.LABELS.WEB_CONFIRM) targets.push({ label: RNR.LABELS.WEB_CONFIRM, source: RNR.SOURCE.WEBSITE });

  let trashed = 0;
  const seen = {};
  targets.forEach(t => {
    let threads = [];
    try { threads = GmailApp.search(searchTokenForLabel_(t.label) + ' "' + bookingId + '"', 0, 5) || []; }
    catch (e) { return; }
    threads.forEach(thread => {
      try {
        const gid = thread.getId();
        if (seen[gid]) return;
        // Verify the id really belongs to this thread (guard a fuzzy search hit).
        const ids = new Set(parseThread_(thread, t.source, 'any').map(b => normalizeId_(b.bookingId)).filter(Boolean));
        const tid = normalizeId_(extractBookingIdFromThread_(thread, t.source));
        if (tid) ids.add(tid);
        if (!ids.has(id)) return;
        seen[gid] = true;
        safeTrash_(thread);
        trashed++;
      } catch (e) { /* skip a bad thread */ }
    });
  });
  return trashed;
}


// Catch-up sweep: make sure every cancelled booking's confirmation has left the
// inbox. Scans all cancellation threads (Processed ones included) to build the set
// of cancelled ids, then archives each id's confirmation via the targeted search
// above. Runs on audits and can be invoked by hand (cleanupCancelledBookings).
function archiveAllCancelledConfirmations_() {
  let total = 0;
  cancellationConfigs_().forEach(cfg => {
    if (!runHasTimeLeft_()) return;
    let label; try { label = GmailApp.getUserLabelByName(cfg.cancel); } catch (e) { return; }
    if (!label) return;
    let threads = []; try { threads = label.getThreads(0, RNR.MAX_THREADS_AUDIT) || []; } catch (e) { return; }

    const ids = new Set();
    threads.forEach(thread => {
      try {
        cancellationBookingsFromThread_(thread, cfg.source).forEach(b => {
          const id = normalizeId_(b.bookingId); if (id) ids.add(id);
        });
        const tid = normalizeId_(extractBookingIdFromThread_(thread, cfg.source));
        if (tid) ids.add(tid);
      } catch (e) { /* skip */ }
    });

    ids.forEach(id => { if (runHasTimeLeft_()) total += archiveConfirmationThreadsById_(cfg.source, id); });
  });
  if (total) console.log('Archived ' + total + ' confirmation/modification email(s) for cancelled bookings.');
  return total;
}


// Manual entry point: run from the editor to pull every cancelled booking's
// confirmation out of the inbox now, without waiting for the twice-daily audit.
function cleanupCancelledBookings() {
  RNR_RUN_STARTED_AT_ = Date.now();
  resetRunCaches_();
  const n = archiveAllCancelledConfirmations_();
  const msg = n ? ('Archived ' + n + ' confirmation email(s) for cancelled bookings.')
                : 'Nothing to clean up — no cancelled booking still has its confirmation in the inbox.';
  console.log(msg);
  return msg;
}


// A booking was modified but is still active (not cancelled, not done), so its
// confirmation thread must stay in the inbox as an upcoming tour. We only mark it
// read + Processed here, never archive it.
function moveMatchingConfirmationOutOfInbox_(booking) {
  const b = normalizeBooking_(booking);
  const id = normalizeId_(b.bookingId);
  if (!b.source || !id) return;

  const thread = getConfirmationThreadIndex_().get(threadSourceFor_(b.source) + '|' + id);
  if (thread) finalizeThreadProcessed_(thread);
}


/******************************************************
 * 9. MODIFICATIONS
 ******************************************************/

function processModifications_() {
  // Viator: dedicated cumulative-delta handler (see function doc below).
  processViatorModificationsLabel_();

  // Guruwalk delivers a full "new state" + "previous booking" pair per
  // message, so the generic single-pass handler is enough.
  processModificationLabel_(RNR.LABELS.GURUWALK_MODIFY, RNR.SOURCE.GURUWALK);

  // GetYourGuide: dedicated handler (an activity can be rescheduled several
  // times, each email carrying both the NEW and the struck-through OLD
  // date; we must apply only the most recent change per booking).
  processGygModificationsLabel_();

  // Free Tour delivers a full "new state" message.
  processModificationLabel_(RNR.LABELS.FREETOUR_MODIFY, RNR.SOURCE.FREETOUR);
}


// Viator modification handler.
// Viator "Amended Booking:" emails are DELTAS ("1 traveler added" / "removed"),
// not a full restated booking. So the final guest count is the original
// confirmation's guests plus the sum of every delta in the thread (one message
// per amendment accumulates over the booking's life).
//
// The delta is always added to the ORIGINAL CONFIRMATION booking, never to the
// current active-sheet row. Anchoring to the row would re-add the whole delta on
// every re-run and drift the count upward forever; anchoring to the stable
// confirmation makes re-processing the same thread idempotent.
function processViatorModificationsLabel_() {
  const threads = getThreadsSafe_(RNR.LABELS.VIATOR_MODIFY);

  threads.forEach(thread => {
    if (!runHasTimeLeft_()) return;

    try {
      const messages = thread.getMessages();
      const byBookingId = new Map();

      messages.forEach(msg => {
        const parsed = parseViatorMessage_(msg, 'modify');
        if (!parsed || !parsed.bookingId) return;

        const id = normalizeId_(parsed.bookingId);
        if (!byBookingId.has(id)) {
          byBookingId.set(id, { bookingId: parsed.bookingId, totalDelta: 0, latestParsed: parsed });
        }

        const item = byBookingId.get(id);
        item.totalDelta += Number(parsed.guestDelta || 0);
        item.latestParsed = parsed; // last message wins for date/time/name/etc.
      });

      let refusedLang = false;
      byBookingId.forEach(item => {
        // Never default a language: refuse an amendment that states one we can't read.
        if (item.latestParsed && modificationLanguageRefused_(thread, item.latestParsed.languageUncertain, RNR.LABELS.VIATOR_MODIFY)) {
          refusedLang = true; return;
        }
        const anchor =
          findConfirmationBookingBySourceAndId_(RNR.SOURCE.VIATOR, item.bookingId) ||
          findActiveBookingById_(RNR.SOURCE.VIATOR, item.bookingId);

        if (!anchor) return;              // nothing to amend against
        if (isCompleted_(anchor)) return; // tour already ran

        const anchorGuests = Number(anchor.guests || 1);
        const newGuests = Math.max(1, anchorGuests + Number(item.totalDelta || 0));

        const anchorIncome = Number(anchor.income || 0);
        const newIncome = anchorGuests > 0
          ? Math.round((anchorIncome * newGuests / anchorGuests) * 100) / 100
          : anchorIncome;

        const p = normalizeBooking_(item.latestParsed);

        const finalBooking = normalizeBooking_({
          name: p.name || anchor.name,
          phone: p.phone || anchor.phone,
          guests: newGuests,
          date: p.hasExplicitDate ? p.date : anchor.date,
          time: p.hasExplicitTime ? p.time : anchor.time,
          language: p.language || anchor.language,
          source: RNR.SOURCE.VIATOR,
          income: newIncome,
          bookingId: item.bookingId,
          notes: anchor.notes || '',
          hasExplicitGuests: true,
          hasExplicitDate: true,
          hasExplicitTime: true,
          hasExplicitIncome: true
        });

        if (isBookingCancelledByEmail_(finalBooking)) {
          removeActiveBookingBySourceAndId_(RNR.SOURCE.VIATOR, item.bookingId);
          moveMatchingThreadsToCancellationById_(RNR.SOURCE.VIATOR, item.bookingId);
          return;
        }

        if (isValidBooking_(finalBooking) && !isCompleted_(finalBooking)) {
          upsertActiveBooking_(finalBooking, true, true);   // modification: lenient match
          moveMatchingConfirmationOutOfInbox_(finalBooking);
        }
      });

      // Whole thread considered: fast runs will not re-read it until a new
      // message arrives to a NEW thread, or the twice-daily audit re-scans it.
      // Exception: if a language was unreadable, leave it UNprocessed so it
      // self-heals (and stays unread) once the parser is fixed.
      if (!refusedLang) finalizeThreadProcessed_(thread);

    } catch (e) {
      logError_('processViatorModificationsLabel_', e, RNR.LABELS.VIATOR_MODIFY);
    }
  });
}


// GetYourGuide modification handler. A GYG activity can be rescheduled several
// times, each email carrying both the new and the struck-through old date, so we
// must apply only the most recent change per booking. For every GYG/Modifications
// thread it:
//   1. Groups messages by booking code (GYG…).
//   2. Keeps the latest message per code (by email date) for the new
//      date/time/guests/language, and the latest message that carries a price.
//   3. Fills missing fields (name, phone, …) from the active row or confirmation,
//      recomputes income = price * (1 - GYG commission), and writes the result.
//   4. Marks the code reinstated so a stale cancellation cannot delete it.
function processGygModificationsLabel_() {
  const threads = getThreadsSafe_(RNR.LABELS.GYG_MODIFY);

  // code -> { at:Date, text:String, price:Number|null, priceAt:Date|null }
  const latest = new Map();
  const threadsByCode = new Map(); // code -> Set(thread) so we can finalize them all

  threads.forEach(thread => {
    if (!runHasTimeLeft_()) return;
    try {
      thread.getMessages().forEach(msg => {
        const text = (msg.getSubject() || '') + '\n' + getBestMessageText_(msg);
        const id = normalizeId_(extractFirst_(text, [/\b(GYG[A-Z0-9]{5,})\b/i, /\b(S\d{5,})\b/i]));
        if (!id) return;

        const at = msg.getDate();
        const price = gygPrice_(text);

        let item = latest.get(id);
        if (!item) { item = { at: null, text: '', price: null, priceAt: null }; latest.set(id, item); }

        if (!item.at || at > item.at) { item.at = at; item.text = text; }
        if (price > 0 && (!item.priceAt || at > item.priceAt)) { item.price = price; item.priceAt = at; }

        if (!threadsByCode.has(id)) threadsByCode.set(id, new Set());
        threadsByCode.get(id).add(thread);
      });
    } catch (e) {
      logError_('processGygModificationsLabel_ read', e, RNR.LABELS.GYG_MODIFY);
    }
  });

  latest.forEach((item, id) => {
    let handled = false;   // Processed must mean the modification was applied
    try {
      const f = gygFields_(item.text);

      // NEVER DEFAULT A LANGUAGE: a GYG modification that states a new language we
      // can't read is refused — leave the booking unchanged, reply once, keep its
      // thread(s) unread. handled stays false, so the finally leaves it unprocessed.
      if (f.langRaw && !languageRecognised_(f.langRaw)) {
        const tsLang = threadsByCode.get(id);
        if (tsLang) tsLang.forEach(t => modificationLanguageRefused_(t, true, RNR.LABELS.GYG_MODIFY));
        return;
      }

      // A booking rescheduled from a past date to a future one may already have
      // its confirmation archived to the Done label. Look there too, so we can
      // still recover the customer name/phone the modification email omits.
      const base =
        findActiveBookingById_(RNR.SOURCE.GYG, id) ||
        findConfirmationBookingBySourceAndId_(RNR.SOURCE.GYG, id) ||
        findGygBookingInLabelById_(RNR.LABELS.GYG_DONE, id);

      // Choose the NEW date. Prefer the labelled tour date (same rule as the
      // confirmation parser, so a stray earlier date can't be mistaken for the
      // tour date). Otherwise the email holds both new and old (struck) dates —
      // take the one that differs from the booking's current date, else first.
      const labeledDateVal = valueAfterLabel_(item.text,
        [/^Fecha\b(?!\s+de\b)/i, /^Date\b(?!\s+of\b)/i, /^Tour date\b/i]);
      const labeledMod = gygDateTokens_(labeledDateVal)[0] || '';
      let dateTok = labeledMod || f.dateTokens[0] || '';
      if (!labeledMod && base && f.dateTokens.length > 1) {
        const changed = f.dateTokens.find(t => dateKey_(normalizeDate_(t)) !== base.dateKey);
        if (changed) dateTok = changed;
      }

      const date = normalizeDate_(dateTok) || (base ? base.date : null);
      // Token first, then the whole labelled Date line (survives a template change
      // that truncates the token), then the existing booking's time.
      const time = extractGygTime_(dateTok) || extractGygTime_(labeledDateVal) || (base ? base.time : '');
      const mpp = f.participants || null;
      const guests = (mpp && mpp.adults) ? mpp.adults : (f.guests || (base ? base.guests : 1));
      const children = (mpp && mpp.children) ? mpp.children : (base ? Number(base.children || 0) : 0);
      const infants = (mpp && mpp.infants) ? mpp.infants : (base ? Number(base.infants || 0) : 0);
      const language = f.langRaw ? normalizeLanguage_(f.langRaw) : (base ? base.language : RNR.LANGUAGE.ENGLISH);
      const name = (base && base.name) ? base.name : f.name;
      const phone = f.phone || (base ? base.phone : '');
      const income = (item.price != null && item.price > 0)
        ? gygNetIncome_(item.price)
        : (base ? base.income : 0);
      const notes = composeNotes_(f.isPrivate || /privat/i.test(String(base && base.notes || '')), children, infants, '');

      const finalBooking = normalizeBooking_({
        name, phone, guests, children, infants, date, time, language,
        source: (base && base.source) || RNR.SOURCE.GYG,   // keep the account of the booking being changed (GYG vs GetYourGuide)
        income,
        bookingId: id,
        notes,
        hasExplicitGuests: true,
        hasExplicitDate: true,
        hasExplicitTime: true,
        hasExplicitIncome: true
      });

      if (!isValidBooking_(finalBooking)) return;   // no existing row + no name -> NOT applied
      if (isCompleted_(finalBooking)) { handled = true; return; }  // tour already ran -> nothing to change

      // A rescheduled booking is active. Neutralise any stale cancellation for
      // this code for the rest of the run — under the SAME source as the booking
      // (GYG vs GetYourGuide), since the reinstatement cache is keyed by source.
      markReinstated_(finalBooking.source, id);

      upsertActiveBooking_(finalBooking, true, true);   // modification: lenient match
      moveMatchingConfirmationOutOfInbox_(finalBooking);
      handled = true;
    } catch (e) {
      logError_('processGygModificationsLabel_ apply', e, String(id));
    } finally {
      const ts = threadsByCode.get(id);
      if (ts && handled) {
        ts.forEach(t => finalizeThreadProcessed_(t));
      } else if (ts && !RNR_SKIP_PROCESSED_) {
        logError_('GYG modification NOT applied (booking ' + id + ' not resolved) — left unprocessed',
          'code ' + id, RNR.LABELS.GYG_MODIFY);
      }
    }
  });

  // Threads with NO recognisable booking code carry nothing a modification
  // could change -> honestly handled (mark Processed so junk is not re-read
  // forever). Threads that HAD a code were decided (applied or logged) above.
  const decided = new Set();
  threadsByCode.forEach(set => set.forEach(t => decided.add(t)));
  threads.forEach(thread => {
    if (decided.has(thread)) return;
    if (!threadHasProcessedLabel_(thread)) finalizeThreadProcessed_(thread);
  });
}


// Generic modification handler for sources whose email fully restates the
// booking (Guruwalk carries new + "previous booking"; Free Tour carries only the
// new state). "Processed" must mean "applied": a thread whose change we could not
// resolve is left unprocessed and logged so it stays visible and gets retried.
function processModificationLabel_(labelName, source) {
  const threads = getThreadsSafe_(labelName);

  for (const thread of threads) {
    if (!runHasTimeLeft_()) break;

    try {
      // PROCESSED MUST MEAN APPLIED: only finalise once the change actually
      // landed on a booking. A modification we cannot resolve stays unprocessed
      // and is logged, so it is visible and retried, not hidden.
      const applied = processModificationThread_(thread, source);
      if (applied) {
        finalizeThreadProcessed_(thread);
      } else if (!RNR_SKIP_PROCESSED_) {
        logError_('Modification NOT applied (booking not resolved) — left unprocessed',
          'Subject: ' + (thread.getFirstMessageSubject() || ''), labelName);
      }
    } catch (e) {
      logError_('processModificationLabel_ ' + source, e, labelName);
    }
  }
}


// Apply one thread's modification messages. Each message may remove the old
// booking and/or write the new one; a new state that turns out to be cancelled is
// deleted instead. Returns whether anything landed, so the caller knows whether to
// mark the thread Processed.
function processModificationThread_(thread, source) {
  const messages = thread.getMessages();
  let applied = false;

  for (const msg of messages) {
    const parsed = parseModificationMessage_(msg, source);

    // NEVER DEFAULT A LANGUAGE: if the modification states a new language we can't
    // read, refuse the whole thread BEFORE touching the old row — leave the booking
    // unchanged, reply once, keep it unread + unprocessed.
    if (parsed.newBooking && modificationLanguageRefused_(thread, parsed.newBooking.languageUncertain, source)) {
      return false;
    }

    if (parsed.oldBooking) {
      removeActiveBooking_(parsed.oldBooking);
      moveMatchingConfirmationOutOfInbox_(parsed.oldBooking);
      applied = true;
    }

    if (parsed.newBooking) {
      const completedBooking = completeModifiedBookingFromExisting_(parsed.newBooking);

      if (isValidBooking_(completedBooking)) {
        // DETECTION METHOD 1 (apply-time tripwire): a reschedule email lists the
        // OLD slot first and the NEW slot last. If what we are about to write
        // matches the PREVIOUS slot (and a different NEW slot exists), the parser
        // grabbed the wrong value — the exact Francesco/Karim bug. Alert, and
        // DO NOT apply or mark Processed, so the booking stays visible and retried.
        if (modificationKeptPreviousSlot_(completedBooking, msg, source)) {
          alertModificationSuspect_('kept the PREVIOUS date/time instead of the new one',
            completedBooking, source, msg);
          return false;   // leave the whole thread unprocessed — never finalise a wrong apply
        }
        if (!isBookingCancelledByEmail_(completedBooking)) {
          // Keep a SAME-DAY reschedule even if its start time already passed — today's tours show
          // on the portal all day (tourDayIsOver_ = evening cutoff), so a tour moved to earlier
          // today (or whose email arrives after start) must still land, not be dropped as "done".
          if (!tourDayIsOver_(completedBooking)) upsertActiveBooking_(completedBooking, true, true);   // modification: lenient match
          moveMatchingConfirmationOutOfInbox_(completedBooking);
        } else {
          removeActiveBookingBySourceAndId_(completedBooking.source, completedBooking.bookingId);
          moveMatchingThreadsToCancellationById_(completedBooking.source, completedBooking.bookingId);
        }
        applied = true;
      }
    }
  }
  return applied;
}


// Route one modification message to { oldBooking, newBooking } objects.
// Free Tour delivers a single "new state"; Guruwalk delivers new + previous in one
// message. Viator has its own handler and never reaches this router.
function parseModificationMessage_(msg, source) {
  if (source === RNR.SOURCE.FREETOUR) {
    return { oldBooking: null, newBooking: parseFreetourMessage_(msg, 'modify') };
  }

  if (source === RNR.SOURCE.GURUWALK) {
    const bookings = parseGuruwalkMessage_(msg, 'modify');
    return { newBooking: bookings[0] || null, oldBooking: bookings[1] || null };
  }

  return { oldBooking: null, newBooking: null };
}


// Modification emails often omit fields. Fill the gaps from the existing active
// row (or its confirmation) and recompute income: explicit income wins, free
// channels price from guest count, paid channels scale the payout proportionally.
function completeModifiedBookingFromExisting_(booking) {
  const b = normalizeBooking_(booking);
  const existing =
    findActiveBookingById_(b.source, b.bookingId) ||
    findConfirmationBookingBySourceAndId_(b.source, b.bookingId);

  if (!existing) return b;

  const oldGuests = Number(existing.guests || 1);
  let newGuests = oldGuests;

  if (b.hasExplicitGuests) {
    newGuests = Number(b.guests || oldGuests);
  } else if (b.guestDelta) {
    newGuests = Math.max(1, oldGuests + Number(b.guestDelta || 0));
  }

  const oldIncome = Number(existing.income || 0);
  let newIncome = oldIncome;

  if (b.hasExplicitIncome) {
    newIncome = Number(b.income || 0);
  } else if (RNR.MODEL[b.source] === 'free') {
    // Free channels price income purely from guest count.
    newIncome = incomeForFreeSource_(b.source, newGuests);
  } else if (oldGuests > 0 && newGuests !== oldGuests) {
    // Paid channels: scale the net payout proportionally.
    newIncome = Math.round((oldIncome * newGuests / oldGuests) * 100) / 100;
  }

  return normalizeBooking_({
    name: b.name || existing.name,
    phone: b.phone || existing.phone,
    guests: newGuests,
    date: b.hasExplicitDate ? b.date : existing.date,
    time: b.hasExplicitTime ? b.time : existing.time,
    language: b.language || existing.language,
    source: b.source || existing.source,
    income: newIncome,
    children: (b.children != null ? Number(b.children) : Number(existing.children || 0)),   // was dropped → a reschedule lost its children
    notes: b.notes || existing.notes || '',
    bookingId: b.bookingId || existing.bookingId,
    hasExplicitGuests: true,
    hasExplicitDate: true,
    hasExplicitTime: true,
    hasExplicitIncome: true
  });
}


/******************************************************
 * 9b. MODIFICATION SELF-CHECK (two independent detections)
 *
 * A modification can be marked Processed yet land the WRONG value (a reschedule
 * that kept the previous time, a language that stayed the old one). "Processed"
 * must be trustworthy, so two independent checks watch for exactly that:
 *   METHOD 1 (apply-time tripwire): at the moment of applying, refuse to write a
 *            booking that matches the email's PREVIOUS slot instead of the new.
 *   METHOD 2 (reconcile sweep): once a day during the audit, re-read every recent
 *            modification email, re-derive what the booking SHOULD be, and compare
 *            it to the live row. Any mismatch is emailed to management + logged.
 * Either one alone would have caught the Francesco Neri reschedule.
 ******************************************************/


// Pull every "ISO-date + clock" pair out of a modification email body, in order.
// A reschedule lists the PREVIOUS tour first and the NEW tour last; a detail-only
// change may carry just one. Language-independent — it reads the date+time pattern
// itself, never a localised "Previous/New" label.
function modificationDateTimePairs_(text) {
  const re = /(\d{4}-\d{2}-\d{2})\s+(\d{1,2}:\d{2}\s*(?:AM|PM)?)/ig;
  const out = [];
  let m;
  while ((m = re.exec(String(text || ''))) !== null) {
    out.push({ date: cleanText_(m[1]), time: cleanText_(m[2]) });
  }
  return out;
}

// Canonical compare keys so an ISO email value and a normalised sheet value match.
function sameDateKey_(a, b) { return dateKey_(normalizeDate_(a)) === dateKey_(normalizeDate_(b)); }
function sameTimeKey_(a, b) {
  const x = normalizeTime_(a), y = normalizeTime_(b);
  return Boolean(x) && x === y;
}

// METHOD 1 core: did we land on the email's PREVIOUS slot by mistake?
// True only when the email clearly lists two DIFFERENT slots (a real reschedule),
// the booking we built matches the FIRST (previous) one, and does NOT match the
// LAST (new) one. Scoped to Free Tour, whose single "new state" email is where
// this bug lives (Guruwalk/GYG/Viator carry an explicit old+new structure).
function modificationKeptPreviousSlot_(booking, msg, source) {
  try {
    if (source !== RNR.SOURCE.FREETOUR) return false;
    let text = '';
    try { text = (msg && msg.getPlainBody && msg.getPlainBody()) || ''; } catch (e) { return false; }
    const pairs = modificationDateTimePairs_(text);
    if (pairs.length < 2) return false;

    const prev = pairs[0];
    const next = pairs[pairs.length - 1];
    const prevEqualsNext = sameDateKey_(prev.date, next.date) && sameTimeKey_(prev.time, next.time);
    if (prevEqualsNext) return false;   // not a date/time reschedule — nothing to judge here

    const landedPrev = sameDateKey_(booking.date, prev.date) && sameTimeKey_(booking.time, prev.time);
    const landedNew  = sameDateKey_(booking.date, next.date) && sameTimeKey_(booking.time, next.time);
    return landedPrev && !landedNew;
  } catch (e) {
    return false;   // a detector must never block the pipeline by throwing
  }
}


// METHOD 2: once a day, re-read recent FreeTour/Guruwalk modification emails,
// re-derive the booking they SHOULD have produced, and compare to the live row.
// Alerts (email + Errors tab) on any mismatch: wrong date/time/language/guests/
// children, or a booking that should exist upcoming but is missing. Fire-once per
// problem signature so a standing issue does not email every audit; it re-arms
// when the problem set changes or clears.
function reconcileModifications_() {
  const sources = [
    { label: RNR.LABELS.FREETOUR_MODIFY, source: RNR.SOURCE.FREETOUR },
    { label: RNR.LABELS.GURUWALK_MODIFY, source: RNR.SOURCE.GURUWALK }
  ];

  const problems = [];

  sources.forEach(function (cfg) {
    let threads = [];
    try { threads = getThreadsForce_(cfg.label) || []; } catch (e) { threads = []; }

    threads.forEach(function (thread) {
      try {
        const msgs = thread.getMessages();
        if (!msgs || !msgs.length) return;
        // The LAST message is the final intended state of the booking.
        const msg = msgs[msgs.length - 1];
        const parsed = parseModificationMessage_(msg, cfg.source);
        if (!parsed.newBooking) return;
        // A modification whose new language we cannot read is REFUSED on purpose
        // (never defaulted), so the live row rightly still differs — don't flag it
        // here. The apply pass already left it unread + unprocessed for management.
        if (parsed.newBooking.languageUncertain) return;

        const expected = completeModifiedBookingFromExisting_(parsed.newBooking);
        if (!isValidBooking_(expected)) return;
        if (isBookingCancelledByEmail_(expected)) return;   // meant to be gone
        if (tourDayIsOver_(expected)) return;               // past — the portal won't show it anyway

        // Never flag a booking that was later CANCELLED (a separate cancellation email
        // legitimately removed it) as "missing" — that would be a false alarm. The
        // cancellation cache is warm here: the audit runs cancellations before this.
        const expId = normalizeId_(expected.bookingId);
        const cancelled = getCancellationCache_().some(function (c) {
          return sourcesMatchForId_(c.source, expected.source) && normalizeId_(c.bookingId) === expId;
        });
        if (cancelled) return;

        const active = findActiveBookingById_(expected.source, expected.bookingId);
        const detail = bookingMismatchDetail_(expected, active);
        if (detail) {
          problems.push({
            source: cfg.source,
            id: expected.bookingId,
            subject: (thread.getFirstMessageSubject && thread.getFirstMessageSubject()) || '',
            detail: detail
          });
        }
      } catch (e) { /* one bad thread never stops the sweep */ }
    });
  });

  handleReconcileProblems_(problems);
  return problems;
}

// Compare the booking an email implies with the live row. Returns a human string
// describing the first meaningful mismatch, or '' when they agree. A missing
// upcoming booking is the worst case and is reported explicitly.
function bookingMismatchDetail_(expected, active) {
  if (!active) return 'MISSING from the list (should be ' + bookingBrief_(expected) + ')';

  const diffs = [];
  if (!sameDateKey_(expected.date, active.date)) diffs.push('date ' + active.date + ' ≠ ' + expected.date);
  if (!sameTimeKey_(expected.time, active.time)) diffs.push('time ' + active.time + ' ≠ ' + expected.time);
  if (normalizeLanguage_(expected.language) !== normalizeLanguage_(active.language))
    diffs.push('language ' + active.language + ' ≠ ' + expected.language);
  if (Number(expected.guests || 0) !== Number(active.guests || 0))
    diffs.push('adults ' + active.guests + ' ≠ ' + expected.guests);
  if (Number(expected.children || 0) !== Number(active.children || 0))
    diffs.push('children ' + (active.children || 0) + ' ≠ ' + (expected.children || 0));

  return diffs.length ? diffs.join(', ') : '';
}

function bookingBrief_(b) {
  return [b.name, b.date, b.time, b.language,
          (b.guests || 0) + 'p' + (b.children ? '+' + b.children + 'ch' : '')].filter(Boolean).join(' / ');
}

// Email management + log on reconcile mismatches, fire-once per problem signature.
function handleReconcileProblems_(problems) {
  const PROP = 'RNR_MOD_RECONCILE_SIG';
  let sig = '';
  try {
    sig = (problems || []).map(function (p) { return p.source + ':' + p.id + ':' + p.detail; }).sort().join('|');
  } catch (e) { sig = String((problems || []).length); }

  let prevSig = '';
  try { prevSig = PropertiesService.getScriptProperties().getProperty(PROP) || ''; } catch (e) {}
  if (sig === prevSig) return;   // unchanged since last alert (incl. both empty) — stay quiet
  try { PropertiesService.getScriptProperties().setProperty(PROP, sig); } catch (e) {}

  if (!problems || !problems.length) return;   // problem set cleared — re-armed, no email

  const lines = problems.map(function (p) {
    return '• [' + p.source + ' ' + p.id + '] ' + p.detail + '  (email: ' + p.subject + ')';
  });
  const body =
    problems.length + ' booking(s) do NOT match their latest modification email.\n\n' +
    lines.join('\n') +
    '\n\nThese were flagged by the daily modification reconcile. Check the live sheet / portal.';

  try {
    MailApp.sendEmail({
      to: RNR.INTERNAL_ALERT_TO,
      subject: '⚠ Booking modification mismatch (' + problems.length + ')',
      body: body
    });
  } catch (e) { /* mail hiccup must never break the audit */ }

  logError_('Modification reconcile mismatch (' + problems.length + ')', body, 'reconcileModifications_');
}

// Immediate alert from METHOD 1 when a wrong apply is blocked at the source.
function alertModificationSuspect_(reason, booking, source, msg) {
  const subject = (msg && msg.getSubject && msg.getSubject()) || '';
  const body =
    'A ' + source + ' modification was BLOCKED before it could save wrong data.\n\n' +
    'Reason: ' + reason + '\n' +
    'Booking: ' + bookingBrief_(booking) + ' [' + booking.bookingId + ']\n' +
    'Email subject: ' + subject + '\n\n' +
    'The thread was left UNPROCESSED so it is retried and stays visible. ' +
    'If this is correct, fix the parser; the booking will not appear until it applies cleanly.';
  try {
    MailApp.sendEmail({
      to: RNR.INTERNAL_ALERT_TO,
      subject: '⚠ Modification blocked (wrong value) — ' + source,
      body: body
    });
  } catch (e) { /* best-effort */ }
  logError_('Modification blocked: ' + reason, body, 'alertModificationSuspect_');
}


// Convenience: just the booking object for a source+id, or null.
function findActiveBookingById_(source, bookingId) {
  const ref = findActiveBookingRowRef_(source, bookingId);
  return ref ? ref.booking : null;
}

// Locate a booking's row across all language tabs -> {sh, row, sheetName, booking}.
// Family-aware on source, so a GYG-family id matches whichever listing tag the row
// carries (see sourcesMatchForId_).
function findActiveBookingRowRef_(source, bookingId) {
  const id = normalizeId_(bookingId);
  if (!id) return null;

  const ss = SpreadsheetApp.getActiveSpreadsheet();

  for (const sheetName of activeSheetNames_()) {
    const sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) continue;

    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
    for (let i = 0; i < rows.length; i++) {
      const b = rowToBooking_(rows[i], sheetName);
      // Family-aware: a GYG-family modification finds its row (and preserves the
      // existing listing tag) even when the email is tagged with a different GYG
      // listing than the confirmation (see sourcesMatchForId_).
      if (sourcesMatchForId_(b.source, source) && normalizeId_(b.bookingId) === id) {
        return { sh, row: i + 2, sheetName, booking: b };
      }
    }
  }
  return null;
}


/******************************************************
 * 10. MOVE COMPLETED TO DONE
 ******************************************************/



// Move every tour whose day is over off the active tabs and into Done.
// Collects the finished rows (deleting bottom-up so indexes stay valid), logs
// them in full to the Completed Log, then merges aggregated rows into Done.
// Returns the completed bookings so the caller can archive their Gmail threads.
function moveCompletedBookingRowsToDone_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const completed = [];

  activeSheetNames_().forEach(sheetName => {
    const sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) return;

    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
    const rowsToDelete = [];

    for (let i = 0; i < rows.length; i++) {
      const booking = rowToBooking_(rows[i], sheetName);
      // A row moves to Done once its DAY is over. This must NOT require a
      // Booking ID — a manually-added row (no OTA reference) still has to
      // disappear. We only need enough to identify a real, dated tour; a stable
      // fallback id is synthesised so the Completed Log / Done dedupe still work.
      const isRealTour = Boolean(booking.name && booking.date && booking.time &&
                                 booking.language && booking.source);
      if (isRealTour && tourDayIsOver_(booking)) {
        if (!booking.bookingId) {
          booking.bookingId = generateFallbackBookingId_(
            'MAN', booking.date, booking.name, booking.phone, booking.guests);
        }
        completed.push(booking);
        rowsToDelete.push(i + 2);
      }
    }

    rowsToDelete.sort((a, b) => b - a).forEach(row => sh.deleteRow(row));
  });

  if (completed.length) {
    appendCompletedLog_(completed);   // full detail FIRST (Done Tours aggregates)
    mergeCompletedIntoDone_(completed);
  }
  return completed;                   // drives the targeted Gmail archive
}


// Append finished tours in full detail (booking id, children, income, notes) to
// the hidden Completed Log tab, which the guide portal's no-show queues read.
// Idempotent: keyed on bookingId|dateKey so an entry is never duplicated, and
// rows older than COMPLETED_LOG_KEEP_DAYS are pruned on the way through.
function appendCompletedLog_(completed) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(RNR.COMPLETED_LOG_TAB);
    const header = ['Date', 'Time', 'Language', 'Name', 'Phone', 'Adults',
                    'Children', 'Source', 'Income', 'Booking ID', 'Notes', 'Logged'];
    if (!sh) {
      sh = ss.insertSheet(RNR.COMPLETED_LOG_TAB);
      sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
      sh.setFrozenRows(1);
      try { sh.hideSheet(); } catch (e) { /* fine if it stays visible */ }
    }

    // Existing keys for dedupe + prune of old rows.
    const existing = new Set();
    const cutoff = new Date(Date.now() - RNR.COMPLETED_LOG_KEEP_DAYS * 86400000);
    if (sh.getLastRow() >= 2) {
      const v = sh.getRange(2, 1, sh.getLastRow() - 1, header.length).getValues();
      const del = [];
      v.forEach((r, i) => {
        const dk = dateKey_(r[0]);
        existing.add(String(r[9] || '') + '|' + dk);
        const d = normalizeDate_(r[0]);
        if (d && d < cutoff) del.push(i + 2);
      });
      del.sort((a, b) => b - a).forEach(row => sh.deleteRow(row));
    }

    const rows = [];
    completed.forEach(b => {
      const key = String(b.bookingId || '') + '|' + b.dateKey;
      if (!b.bookingId || existing.has(key)) return;
      existing.add(key);
      rows.push([
        stripTime_(b.date), normalizeTime_(b.time), b.language, b.name, b.phone,
        Number(b.guests || 0), Number(b.children || childrenFromNotes_(b.notes) || 0),
        b.source, Number(b.income || 0), b.bookingId, b.notes || '',
        Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd HH:mm')
      ]);
    });
    if (rows.length) {
      const start = sh.getLastRow() + 1;
      // Time as TEXT so Sheets cannot coerce "11:00 AM" into a Date (that
      // corruption broke shift matching for the Unassigned audit).
      sh.getRange(start, 2, rows.length, 1).setNumberFormat('@');
      sh.getRange(start, 1, rows.length, header.length).setValues(rows);
    }
  } catch (e) {
    logError_('appendCompletedLog_', e, '');
  }
}


// Fold completed bookings into the Done tab's per-slot aggregates (one row per
// date+time+language). Guests land in the free or paid bucket by the source's
// MODEL; income accumulates. The whole tab is then rewritten newest-first.
function mergeCompletedIntoDone_(completed) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const done = ss.getSheetByName(RNR.SHEETS.DONE);
  if (!done) return;

  const map = readDoneMap_();

  completed.forEach(booking => {
    const key = doneKey_(booking.date, booking.time, booking.language);

    if (!map.has(key)) {
      map.set(key, {
        date: stripTime_(booking.date),
        time: normalizeTime_(booking.time),
        language: booking.language,
        freeGuests: 0,
        paidGuests: 0,
        income: 0,
        guide: '',
        comments: ''
      });
    }

    const item = map.get(key);

    // Guest bucket is driven by the source's MODEL (paid vs free).
    if (RNR.MODEL[booking.source] === 'free') {
      item.freeGuests += Number(booking.guests || 0);
    } else {
      item.paidGuests += Number(booking.guests || 0);
    }

    item.income += Number(booking.income || 0);
  });

  const rows = Array.from(map.values())
    .sort((a, b) => combineDateTime_(b.date, b.time) - combineDateTime_(a.date, a.time))
    .map(x => [
      stripTime_(x.date),
      normalizeTime_(x.time),
      x.language,
      Number(x.freeGuests || 0),
      Number(x.paidGuests || 0),
      Number(x.income || 0),
      x.guide || '',
      x.comments || ''
    ]);

  if (done.getLastRow() > 1) {
    done.getRange(2, 1, done.getLastRow() - 1, 8).clearContent();
  }
  if (rows.length) {
    done.getRange(2, 1, rows.length, 8).setValues(rows);
  }
}


// Read the Done tab back into a slot-keyed map so a new merge adds to the existing
// totals instead of starting from zero each run.
function readDoneMap_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const done = ss.getSheetByName(RNR.SHEETS.DONE);
  const map = new Map();

  if (!done || done.getLastRow() < 2) return map;

  const rows = done.getRange(2, 1, done.getLastRow() - 1, 8).getValues();

  rows.forEach(row => {
    const date = normalizeDate_(row[0]);
    const time = normalizeTime_(row[1]);
    const language = normalizeLanguage_(row[2]);
    if (!date || !time || !language) return;

    map.set(doneKey_(date, time, language), {
      date,
      time,
      language,
      freeGuests: Number(row[3] || 0),
      paidGuests: Number(row[4] || 0),
      income: Number(row[5] || 0),
      guide: String(row[6] || ''),
      comments: String(row[7] || '')
    });
  });

  return map;
}


// Archive the Gmail threads of tours that are over. Quota-critical: we already
// know which bookings completed this run, so we look their threads up by id with a
// Gmail SEARCH (no body reads) and archive only those — a run with no completions
// costs zero Gmail calls. The exhaustive body-reading sweep still runs as a safety
// net for threads whose id could not be matched, but only on the audit (a few
// times a day), so the frequent fast runs never blow the daily Gmail read quota.
function moveCompletedGmailThreadsToDone_(completedBookings) {
  archiveCompletedThreadsByIds_(completedBookings || []);

  if (!RNR_SKIP_PROCESSED_) {          // audit only
    moveCompletedPlatformThreadsToDone_();
    moveCompletedWebsiteThreadsToDone_();
    moveCompletedViatorConversationThreads_();
  }
}

// Targeted archive: for each just-completed booking, find its thread(s) by id
// (Gmail search, no body reads), strip the working labels, apply <Source>/Done and
// archive. Idempotent — the search filter excludes a thread already marked Done.
function archiveCompletedThreadsByIds_(completedBookings) {
  if (!completedBookings.length) return;

  const byId = {};
  completedBookings.forEach(b => {
    const id = normalizeId_(b.bookingId);
    if (id && b.source) byId[b.source + '|' + id] = b;
  });

  Object.keys(byId).forEach(k => {
    if (!runHasTimeLeft_()) return;
    const parts = k.split('|');
    const source = parts[0], id = parts[1];
    const cfg = sourceConfigs_().find(c => c.source === source);
    if (!cfg || !cfg.done) return;

    try {
      // Search the working labels for this id; exclude anything already Done.
      const labels = [cfg.confirm, cfg.modify].filter(Boolean)
        .map(l => searchTokenForLabel_(l)).join(' OR ');
      const q = '(' + labels + ') -' + searchTokenForLabel_(cfg.done) + ' "' + id + '"';
      const threads = GmailApp.search(q, 0, 5) || [];
      threads.forEach(t => {
        stripSourceLabelsExcept_(t, cfg, [cfg.done]);
        moveThreadOutOfInbox_(t);
      });
    } catch (e) {
      logError_('archiveCompletedThreadsByIds_ ' + source, e, id);
    }
  });
}


// Manual cleanup — run from the editor whenever old tour emails pile up. Moves
// every Confirmation/Modification thread whose tour has already finished to its
// <Source>/Done label and out of the inbox, regardless of when the sheet row was
// completed (the normal per-run archive only touches threads that finished on the
// same run, so a backlog can build up). Once a booking is done, all its working
// labels are stripped and only Done remains. Idempotent and safe to re-run; not on
// a trigger. Gives itself a near-full Apps Script budget and stops gracefully if it
// runs low on time — re-run to finish a very deep backlog.
function archivePastTourEmails() {
  RNR_RUN_STARTED_AT_ = Date.now();
  RNR_SKIP_PROCESSED_ = false;         // read every labelled thread, not just inbox
  RNR_RUN_BUDGET_MS_ = 5.5 * 60000;    // the manual tool gets the full ~5.5-min budget (audit shares 3 min)
  resetRunCaches_();

  let moved = 0;
  sourceConfigs_().filter(cfg => cfg.done).forEach(cfg => {
    if (!runHasTimeLeft_()) return;
    moved += sweepCompletedThreadsForSource_(cfg, new Set());
  });

  const hitLimit = !runHasTimeLeft_();
  if (!hitLimit) {
    try { moveCompletedWebsiteThreadsToDone_(); } catch (e) { /* best effort */ }
    try { moveCompletedViatorConversationThreads_(); } catch (e) { /* best effort */ }
  }
  console.log('archivePastTourEmails: moved ' + moved + ' completed thread(s) to Done.' +
    (hitLimit ? ' Stopped early on time — run again to finish.' : ''));
  return moved;
}


// Audit-time sweep: for each source, move any Confirm/Modify thread whose tour is
// over to Done. The costly body-reading backstop for the per-run archive; runs only
// on the audit, never on the frequent fast runs.
function moveCompletedPlatformThreadsToDone_() {
  sourceConfigs_().filter(cfg => cfg.done).forEach(cfg => {
    if (!runHasTimeLeft_()) return;
    sweepCompletedThreadsForSource_(cfg, new Set());
  });
}


// Core sweep for ONE source, shared by the audit and the manual cleanup. Walks the
// source's Confirm/Modify labels OLDEST-thread-first and moves each thread whose
// tour has finished to <Source>/Done + out of the inbox. Oldest-first is the whole
// point: a tour that just finished was BOOKED a while ago, so its email is an OLD
// thread — the newest threads are far-future bookings that cannot be done yet, which
// is why a newest-first sweep let finished tours pile up. completedThreadShouldMoveToDone_
// re-checks the real tour date, so a far-future booking that happens to be old is left
// alone. Time-boxed via runHasTimeLeft_; returns how many threads it moved.
function sweepCompletedThreadsForSource_(cfg, seen) {
  if (!cfg.done || !GmailApp.getUserLabelByName(cfg.done)) return 0;
  let moved = 0;
  [cfg.confirm, cfg.modify].filter(Boolean).forEach(labelName => {
    if (!runHasTimeLeft_()) return;
    const label = getLabel_(labelName);
    if (!label) return;

    // getThreads caps at 500 per call, so PAGE through the whole label (stubs only;
    // bodies are read lazily in the completion check below). A single 500-thread
    // getThreads(0, 500) only ever sees the newest 500 by date — and the stuck
    // past-tour threads are the OLDEST, sitting behind months of newer upcoming
    // bookings, so that flat window never reached them and they piled up. Collecting
    // every page lets us process oldest-first and actually clear the backlog.
    const all = [];
    const PAGE = 500;
    for (let start = 0; start < RNR.MAX_THREADS_COMPLETION_SWEEP; start += PAGE) {
      if (!runHasTimeLeft_()) break;
      let batch = [];
      try { batch = label.getThreads(start, PAGE) || []; } catch (e) { break; }
      if (!batch.length) break;
      for (let j = 0; j < batch.length; j++) all.push(batch[j]);
      if (batch.length < PAGE) break;   // reached the oldest thread
    }

    // getThreads is newest-first; walk the collected list in REVERSE so the oldest
    // (most likely finished) threads are handled first and a time-boxed run always
    // makes progress on the backlog.
    for (let i = all.length - 1; i >= 0; i--) {
      if (!runHasTimeLeft_()) break;
      const thread = all[i];
      try {
        const id = thread.getId();
        if (seen.has(id)) continue;
        if (!completedThreadShouldMoveToDone_(thread, cfg.source)) continue;
        seen.add(id);
        stripSourceLabelsExcept_(thread, cfg, [cfg.done]);
        moveThreadOutOfInbox_(thread);
        moved++;
      } catch (e) {
        logError_('sweepCompletedThreadsForSource_ ' + cfg.source, e, labelName);
      }
    }
  });
  return moved;
}


// Decide whether a thread's tour has finished, trying three signals in order:
// a normal parse, the platform booking id matched against an active row, and
// finally a date pulled from the subject/body. Returns true only when every
// recoverable booking on the thread is already completed.
function completedThreadShouldMoveToDone_(thread, source) {
  // 1) Normal parse (ordinary confirmations).
  const bookings = uniqueBookings_(parseThread_(thread, source, 'any')).filter(isValidBooking_);
  if (bookings.length && bookings.every(isCompleted_)) return true;

  // 2) Platform booking id (modification threads lacking full fields).
  const bookingId = extractBookingIdFromThread_(thread, source);
  if (bookingId) {
    const active = findActiveBookingById_(source, bookingId);
    if (active && isCompleted_(active)) return true;
  }

  // 3) Subject/body date fallback (old modification threads after the tour date).
  const fallbackDate = extractTourDateFromThread_(thread);
  if (!fallbackDate) return false;

  const fallbackTime = extractTourTimeFromThread_(thread) || RNR.DEFAULT_TIME;

  return isCompleted_(normalizeBooking_({
    name: 'Thread fallback',
    phone: '',
    guests: 1,
    date: fallbackDate,
    time: fallbackTime,
    language: RNR.LANGUAGE.ENGLISH,
    source,
    income: 0,
    bookingId: bookingId || 'THREAD-FALLBACK',
    hasExplicitDate: true,
    hasExplicitTime: Boolean(fallbackTime),
    hasExplicitGuests: false,
    hasExplicitIncome: false
  }));
}




// Confirmation bookings indexed by "source|id", built once per run. Lets a
// modification anchor to the original confirmation and borrow any field its own
// email left out.
function getConfirmationCache_() {
  if (RNR_CONFIRMATION_CACHE_) return RNR_CONFIRMATION_CACHE_;

  const cache = new Map();

  sourceConfigs_().forEach(cfg => {
    if (!runHasTimeLeft_()) return;
    const threads = getThreadsSafe_(cfg.confirm);

    for (const thread of threads) {
      if (!runHasTimeLeft_()) break;
      try {
        parseThread_(thread, cfg.source, 'confirm').forEach(b => {
          const n = normalizeBooking_(b);
          const id = normalizeId_(n.bookingId);
          if (id) cache.set(cfg.source + '|' + id, n);
        });
      } catch (e) {
        logError_('getConfirmationCache_ ' + cfg.source, e, cfg.confirm);
      }
    }
  });

  RNR_CONFIRMATION_CACHE_ = cache;
  return RNR_CONFIRMATION_CACHE_;
}


// Confirmation THREADS indexed by "source|id", built once per run so a lookup is
// a map hit instead of a full-label rescan per booking (the rescan was a major
// source of Gmail read-quota pressure).
function getConfirmationThreadIndex_() {
  if (RNR_CONFIRM_THREAD_INDEX_) return RNR_CONFIRM_THREAD_INDEX_;
  RNR_CONFIRM_THREAD_INDEX_ = buildThreadIndex_(cfg => cfg.confirm, 'confirm');
  return RNR_CONFIRM_THREAD_INDEX_;
}

// Modification THREADS indexed by "source|id", built once per run. The
// cancellation reconcile step uses it to find and strip a Modify label without
// rescanning the whole label for every booking.
function getModificationThreadIndex_() {
  if (RNR_MODIFY_THREAD_INDEX_) return RNR_MODIFY_THREAD_INDEX_;
  RNR_MODIFY_THREAD_INDEX_ = buildThreadIndex_(cfg => cfg.modify, 'any');
  return RNR_MODIFY_THREAD_INDEX_;
}

// Shared builder for the two thread indexes above. Walks every source's chosen
// label once, collects each thread's booking ids (parsed plus the id pulled from
// the thread itself), and maps "source|id" -> thread, keeping the first thread
// seen for an id.
function buildThreadIndex_(labelPicker, parseMode) {
  const index = new Map();

  sourceConfigs_().forEach(cfg => {
    const labelName = labelPicker(cfg);
    if (!labelName) return;
    if (!runHasTimeLeft_()) return;

    const threads = getThreadsSafe_(labelName);

    for (const thread of threads) {
      if (!runHasTimeLeft_()) break;
      try {
        const ids = new Set();

        parseThread_(thread, cfg.source, parseMode).forEach(b => {
          const id = normalizeId_(b.bookingId);
          if (id) ids.add(id);
        });

        const threadId = normalizeId_(extractBookingIdFromThread_(thread, cfg.source));
        if (threadId) ids.add(threadId);

        ids.forEach(id => {
          const key = cfg.source + '|' + id;
          if (!index.has(key)) index.set(key, thread);
        });
      } catch (e) {
        logError_('buildThreadIndex_ ' + cfg.source, e, labelName);
      }
    }
  });

  return index;
}


// The original confirmation booking for a source+id (from the per-run cache), or
// null. This is the stable anchor a modification is applied against.
function findConfirmationBookingBySourceAndId_(source, bookingId) {
  const id = normalizeId_(bookingId);
  if (!id) return null;
  return getConfirmationCache_().get(source + '|' + id) || null;
}


// Last-resort tour date for a thread we could not parse into a booking: scan the
// subject + every message body for the first date that follows a known label
// (Amended/Cancelled/New Booking, Travel/Tour Date, Fecha, Date). Returns a
// normalized Date, or null when nothing matches.
function extractTourDateFromThread_(thread) {
  const subject = thread.getFirstMessageSubject() || '';
  const text = subject + '\n' + thread.getMessages()
    .map(m => (m.getSubject() || '') + '\n' + getBestMessageText_(m)).join('\n');

  const dateText = extractFirst_(text, [
    /Amended Booking:\s*([A-Za-z]{3},\s+[A-Za-z]{3}\s+\d{1,2},\s+\d{4})/i,
    /Cancelled Booking:\s*([A-Za-z]{3},\s+[A-Za-z]{3}\s+\d{1,2},\s+\d{4})/i,
    /New Booking for\s+([A-Za-z]{3},\s+[A-Za-z]{3}\s+\d{1,2},\s+\d{4})/i,
    /Travel Date:\s*([^\n\r]+)/i,
    /Tour Date:\s*([^\n\r]+)/i,
    /Fecha(?:\s+del?\s+tour)?:\s*([^\n\r]+)/i,   // ES (GYG / Free Tour)
    /Date:\s*([^\n\r]+)/i
  ]);

  return normalizeDate_(dateText);
}


// Last-resort tour time for the same unparsed threads: Viator threads (subject
// says Viator, or a BR- id appears) go through the Viator time extractor; every
// other source scans for a labelled Time/Hora/Start time or an HH:MM before a
// dash. Returns a normalized time, or '' when nothing matches.
function extractTourTimeFromThread_(thread) {
  const text = thread.getMessages()
    .map(m => (m.getSubject() || '') + '\n' + getBestMessageText_(m)).join('\n');

  if (/Viator/i.test(thread.getFirstMessageSubject() || '') || /\bBR-\d+\b/i.test(text)) {
    return normalizeTime_(extractViatorTime_(text));
  }

  const timeText = extractFirst_(text, [
    /Time:\s*(\d{1,2}:\d{2}\s*(?:AM|PM)?)/i,
    /Hora:\s*(\d{1,2}:\d{2}\s*(?:AM|PM)?)/i,   // ES
    /Start time:\s*(\d{1,2}:\d{2}\s*(?:AM|PM)?)/i,
    /(\d{1,2}:\d{2}\s*(?:AM|PM))\s*[–-]/i
  ]);

  return normalizeTime_(timeText);
}


// Website equivalent of the platform completion sweep: move a Website confirmation
// thread to Web/Done once every booking on it has finished. Website threads carry
// their own labels (not the <Source>/Done config), so the label swap is explicit.
function moveCompletedWebsiteThreadsToDone_() {
  const threads = getThreadsForCompletionSweep_(RNR.LABELS.WEB_CONFIRM);
  if (!GmailApp.getUserLabelByName(RNR.LABELS.WEB_DONE)) return;

  for (const thread of threads) {
    if (!runHasTimeLeft_()) break;

    try {
      const bookings = uniqueBookings_(parseThread_(thread, RNR.SOURCE.WEBSITE, 'any'))
        .filter(isValidBooking_);

      if (!bookings.length) continue;
      if (!bookings.every(isCompleted_)) continue;

      safeAddLabel_(thread, RNR.LABELS.WEB_DONE);
      safeRemoveLabel_(thread, RNR.LABELS.WEB_CONFIRM);
      safeRemoveLabel_(thread, RNR.LABELS.PROCESSED);
      moveThreadOutOfInbox_(thread);
    } catch (e) {
      logError_('moveCompletedWebsiteThreadsToDone_', e, RNR.LABELS.WEB_CONFIRM);
    }
  }
}


// Archive Viator/Conversations threads (traveller message chains, not bookings)
// once their booking has finished. Matches each thread to its booking by id and
// keeps the Conversations label — only the inbox placement changes.
function moveCompletedViatorConversationThreads_() {
  const threads = getThreadsForCompletionSweep_(RNR.LABELS.VIATOR_CONVERSATIONS);

  for (const thread of threads) {
    if (!runHasTimeLeft_()) break;

    try {
      const bookingId = extractBookingIdFromThread_(thread, RNR.SOURCE.VIATOR);
      if (!bookingId) continue;

      const base =
        findActiveBookingById_(RNR.SOURCE.VIATOR, bookingId) ||
        findConfirmationBookingBySourceAndId_(RNR.SOURCE.VIATOR, bookingId);

      if (!base || !isCompleted_(base)) continue;

      // Keep the Viator/Conversations label, but archive it.
      moveThreadOutOfInbox_(thread);
    } catch (e) {
      logError_('moveCompletedViatorConversationThreads_', e, RNR.LABELS.VIATOR_CONVERSATIONS);
    }
  }
}


// Pull a platform booking id straight from a thread's subject + bodies. Each
// source has its own reference shape, so the patterns are tried per source:
// Viator BR-#######, GetYourGuide GYG…/S######, Guruwalk BAR…, Free Tour codes.
function extractBookingIdFromThread_(thread, source) {
  const subject = thread.getFirstMessageSubject() || '';
  const body = thread.getMessages().map(m => getBestMessageText_(m)).join('\n');
  const text = subject + '\n' + body;

  if (source === RNR.SOURCE.GYG) {
    return extractFirst_(text, [
      /\b(GYG[A-Z0-9]{5,})\b/i,
      /\b(S\d{5,})\b/i,
      /Booking(?:\s*(?:code|reference|ID|number))?\s*[:#-]?\s*([A-Z0-9-]{6,})/i
    ]);
  }

  if (source === RNR.SOURCE.GURUWALK) {
    return extractFirst_(text, [
      /\b(BAR\d{5,})\b/i,                                            // "BAR12441706" (body + cancel subject)
      /Booking code\s*:?\s*\n*\s*([A-Z0-9-]{4,})/i
    ]);
  }

  if (source === RNR.SOURCE.FREETOUR) {
    return extractFirst_(text, [
      /Booking\s*(?:code|reference|ID|number)\s*[:#]?\s*([A-Z0-9-]{4,})/i,
      /Reference\s*[:#]?\s*([A-Z0-9-]{4,})/i,
      /Reserva\s*(?:n[ºo\.]*|c[oó]digo)?\s*[:#]?\s*([A-Z0-9-]{4,})/i
    ]);
  }

  // Default (Viator + generic).
  return extractFirst_(text, [
    /\b(BR-\d+)\b/i,
    /Viator booking\s*(BR-\d+)/i
  ]);
}


/******************************************************
 * 11. ACTIVE SHEET WRITE / DELETE
 ******************************************************/

// Rewrite only the Source cell of an existing row (text format, no re-sort), and
// mark the run dirty so the portal feed rebuilds.
function reconcileSourceCell_(sh, row, source) {
  const col = RNR.ACTIVE_HEADERS.indexOf('Source') + 1;
  if (col < 1) return;
  sh.getRange(row, col).setNumberFormat('@').setValue(source);
  if (RNR_RUN_STATS_) RNR_RUN_STATS_.upserts++;   // marks the run dirty -> feed rebuilds
}

// The one path that writes a booking to the active tabs: insert a new row or
// update the existing one. Guards a cancelled booking (delete, never restore),
// respects cross-tab authority (a manager's "move" to another language wins over
// an email), and respects manual-edit authority (insert-only re-reads never touch
// an existing row). New rows slide into sorted position so the tab needn't re-sort.
//   allowUpdate  - true for modification/cancellation emails; false for audits.
//   lenientMatch - match on id OR date+time+phone-or-name, so a tweaked field
//                  still updates the right row instead of duplicating it.
function upsertActiveBooking_(booking, allowUpdate, lenientMatch) {
  if (allowUpdate === undefined) allowUpdate = true;
  const b = normalizeBooking_(booking);

  // Final guard: no confirmation/modification can restore a cancelled booking.
  if (isBookingCancelledByEmail_(b)) {
    if (b.bookingId) {
      removeActiveBookingBySourceAndId_(b.source, b.bookingId);
      moveMatchingThreadsToCancellationById_(b.source, b.bookingId);
    }
    return;
  }

  // CROSS-TAB AUTHORITY: if this booking already lives on ANY language tab,
  // that tab wins — management may have moved the guest to another language
  // (portal "move"), and an email must never move it back or duplicate it
  // into the original language.
  if (b.bookingId) {
    const ref = findActiveBookingRowRef_(b.source, b.bookingId);
    if (ref) {
      if (allowUpdate) {
        if (RNR_RUN_STATS_) RNR_RUN_STATS_.upserts++;
        writeBookingRow_(ref.sh, ref.row, b);   // update fields, keep the tab
      } else if (ref.booking && ref.booking.source !== b.source &&
                 sourcesMatchForId_(ref.booking.source, b.source)) {
        // Insert-only re-read (confirmation/audit), but the product RE-TAG moved
        // within the GYG family — e.g. a row first saved as 'GetYourGuide' is
        // really the SF tour ('GYG-SF') now that the parser detects it. Touch
        // ONLY the Source cell so the portal routes it to the right card; every
        // other column (manager edits included) stays. Self-heals old rows that
        // predate a new GYG product tag, so no manual retag is needed.
        reconcileSourceCell_(ref.sh, ref.row, b.source);
      }
      return;
    }
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = languageToSheet_(b.language);
  const sh = ss.getSheetByName(sheetName);
  if (!sh) return;
  if (RNR_RUN_STATS_) RNR_RUN_STATS_.upserts++;

  // Protect/restore the header row; a booking must never overwrite row 1.
  sh.getRange(1, 1, 1, RNR.ACTIVE_HEADERS.length).setValues([RNR.ACTIVE_HEADERS]);
  sh.setFrozenRows(1);
  sh.getRange('B:B').setNumberFormat('@');

  const lastRow = sh.getLastRow();
  const newWhen = combineDateTime_(b.date, b.time);
  let insertAt = -1;   // first existing row that sorts AFTER the new booking
  let isNewRow = true;

  if (lastRow >= 2) {
    const rows = sh.getRange(2, 1, lastRow - 1, 9).getValues();
    for (let i = 0; i < rows.length; i++) {
      const existing = rowToBooking_(rows[i], sheetName);

      // Same booking already on the sheet. Modification emails match leniently
      // (id, or date+time+phone-or-name) so a tweaked name/dropped phone still
      // updates the right row instead of duplicating it.
      if (sameBooking_(existing, b, { lenient: !!lenientMatch })) {
        // MANUAL EDIT AUTHORITY: confirmation re-reads (audits) pass
        // allowUpdate=false — an existing row is never touched, so whatever a
        // manager typed in any column STAYS. Only modification/cancellation
        // emails (allowUpdate=true) or reparseActiveRowsFromEmail change it.
        if (allowUpdate) writeBookingRow_(sh, i + 2, b);
        return;
      }

      // Remember where a new row should slide in to keep the sheet sorted,
      // so we never have to re-sort the whole tab (fewer writes = quota-safe).
      if (insertAt === -1 && combineDateTime_(existing.date, existing.time) > newWhen) {
        insertAt = i + 2;
      }
    }
  }

  if (insertAt > -1) {
    sh.insertRowBefore(insertAt);
    writeBookingRow_(sh, insertAt, b);
  } else {
    writeBookingRow_(sh, Math.max(sh.getLastRow() + 1, 2), b);
  }
}


// Run fn once more after a short pause if it throws — covers Google's transient
// "Service Spreadsheets failed" errors on heavy write passes.
function withRetry_(fn) {
  try { return fn(); }
  catch (e) { Utilities.sleep(1500); return fn(); }
}

// Write many booking rows in ONE setValues call (plus one number-format pass per
// column), instead of cell-by-cell. Keeps dedupe/sort passes fast and clear of the
// write quota.
function writeBookingRowsBulk_(sh, startRow, bookings) {
  if (!bookings.length) return;
  const n = bookings.length;
  withRetry_(() => {
    sh.getRange(startRow, 2, n, 1).setNumberFormat('@');        // phone as text
    sh.getRange(startRow, 3, n, 1).setNumberFormat('0');
    sh.getRange(startRow, 4, n, 1).setNumberFormat('ddd, mmm d');
    sh.getRange(startRow, 5, n, 1).setNumberFormat('@');        // time as text
    sh.getRange(startRow, 7, n, 1).setNumberFormat('0.##');
    sh.getRange(startRow, 8, n, 1).setNumberFormat('@');        // booking id as text
  });
  const values = bookings.map(b => {
    const bb = normalizeBooking_(b);
    return [bb.name, cleanPhone_(bb.phone), Number(bb.guests || 0), stripTime_(bb.date),
            normalizeTime_(bb.time), bb.source, Number(bb.income || 0), bb.bookingId, bb.notes || ''];
  });
  withRetry_(() => sh.getRange(startRow, 1, n, 9).setValues(values));
}


// Per-column number formats of one active booking row (matches ACTIVE_HEADERS).
const RNR_ROW_FORMATS_ = [['@', '@', '0', 'ddd, mmm d', '@', '@', '0.##', '@', '@']];

// Write a single booking into one row with ONE format call + ONE value call
// (not ~24 per-cell calls — the per-cell writer was the biggest Spreadsheets cost
// on every run). The phone is stored with a leading apostrophe so Sheets keeps it
// as text and never drops a leading zero or "+".
function writeBookingRow_(sh, rowNumber, booking) {
  const b = normalizeBooking_(booking);
  const phone = cleanPhone_(b.phone);

  const r = sh.getRange(rowNumber, 1, 1, 9);
  withRetry_(() => r.setNumberFormats(RNR_ROW_FORMATS_));
  withRetry_(() => r.setValues([[
    b.name,
    phone ? "'" + phone : "",
    Number(b.guests || 0),
    stripTime_(b.date),
    normalizeTime_(b.time),
    b.source,
    Number(b.income || 0),
    b.bookingId,
    b.notes || ''
  ]]));
}


// Delete a booking from the active tabs. A cancellation passes lenient=true, which
// matches like cancellationMatchesBooking_ (same id, or same date+time with a
// compatible name OR phone) — strict sameBooking_ needs both name and phone and so
// never deletes a phone-less source like Airbnb, leaving the tour on the list.
function removeActiveBooking_(booking, lenient) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const target = normalizeBooking_(booking);

  activeSheetNames_().forEach(sheetName => {
    const sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) return;

    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
    const deleteRows = [];

    for (let i = 0; i < rows.length; i++) {
      const rb = rowToBooking_(rows[i], sheetName);
      const hit = lenient ? cancellationMatchesBooking_(target, rb) : sameBooking_(rb, target);
      if (hit) deleteRows.push(i + 2);
    }

    deleteRows.sort((a, b) => b - a).forEach(row => sh.deleteRow(row));
  });
}




// Turn a raw active-sheet row (9 columns A..I) back into a normalized booking,
// recovering language from the tab name and children/infants from the notes cell.
function rowToBooking_(row, sheetName) {
  return normalizeBooking_({
    name: row[0],
    phone: row[1],
    guests: row[2],
    date: row[3],
    time: row[4],
    language: sheetToLanguage_(sheetName),
    source: row[5],
    income: row[6],
    bookingId: row[7],
    notes: row[8],
    children: childrenFromNotes_(row[8]),
    infants: infantsFromNotes_(row[8]),
    hasExplicitGuests: true,
    hasExplicitDate: true,
    hasExplicitTime: true,
    hasExplicitIncome: true
  });
}


/******************************************************
 * 11B. PORTAL FEED  (read-optimised view for the guide portal)
 ******************************************************/

// One visible tab holding every upcoming reservation across all languages, so the
// portal reads a single tab instead of scanning six. Rebuilt every run from the
// active language tabs, but the columns the CONTROL project owns (check-in and
// assigned guide) are preserved by Booking ID — a rebuild never wipes a check-in.

// Wrapper that never lets a feed-rebuild failure abort the run — it only logs.
function safeRebuildPortalFeed_() {
  try { rebuildPortalFeed_(); }
  catch (e) { logError_('Portal feed rebuild failed', e, RNR.SHEETS.PORTAL_FEED); }
}

// Rebuild the portal feed tab. In order: snapshot what Control owns on the current
// rows (check-in M/N, guide O, and empty 'shift' placeholder rows) so it survives;
// archive rows now aging out into Past2Days for the manager History view; gather
// this window's reservations from every language tab; then rewrite the tab,
// re-attaching each preserved check-in/guide by Booking ID.
function rebuildPortalFeed_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const H = RNR.PORTAL_FEED_HEADERS;
  let sh = ss.getSheetByName(RNR.SHEETS.PORTAL_FEED);
  if (!sh) sh = ss.insertSheet(RNR.SHEETS.PORTAL_FEED);

  // 1. Preserve what the CONTROL project owns on existing feed rows, keyed by
  //    Booking ID: the check-in (M[13], N[14]) AND the assigned Guide (O[15]).
  //    Also carry over Control's 0-person SHIFT placeholder rows (P[16]='shift':
  //    empty assignable shifts) — they don't come from a booking tab, so without
  //    this the rebuild would wipe them every 5 minutes.
  const prev = {};
  const shiftRows = [];   // full 16-col Type='shift' rows to carry over
  let oldRows = [];       // the pre-rebuild feed rows — the ones now aging out feed the Past2Days snapshot
  const last = sh.getLastRow();
  if (last >= 2) {
    const cols = Math.min(Math.max(sh.getLastColumn(), 10), 16);
    const v = sh.getRange(2, 1, last - 1, cols).getValues();
    oldRows = v;
    v.forEach(r => {
      if (String(r[15] || '').trim().toLowerCase() === 'shift') {   // P = Type
        const row16 = r.slice(0, 16); while (row16.length < 16) row16.push('');
        shiftRows.push(row16);
        return;
      }
      const id = String(r[9] || '').trim();                  // J = Booking ID
      if (!id) return;
      const ci = r[12];                                      // M = Checked-in
      prev[id] = {
        checkedIn: (ci !== '' && ci != null) ? ci : '',
        at: r[13],                                           // N = Check-in time
        guide: String(r[14] || '').trim()                    // O = Guide (undefined on 14-col rows -> '')
      };
    });
  }

  // 1b. Snapshot the rows now aging out (dateKey before today) into the Past2Days
  //     tab, so the manager History view keeps each past tour's roster WITH its
  //     check-in (M/N) and assigned guide (O) — detail the Completed Log drops.
  updatePast2DaysFeed_(ss, oldRows);

  // 2. Gather in-window reservations from every active language tab. Read 10
  //    columns so the portal's per-booking Manager note (col J) rides along.
  const today = stripTime_(new Date());
  const minMs = today.getTime();
  const maxMs = minMs + RNR.PORTAL_FEED_DAYS * 86400000;
  const rows = [];
  activeSheetNames_().forEach(name => {
    const s = ss.getSheetByName(name);
    if (!s || s.getLastRow() < 2) return;
    const language = sheetToLanguage_(name);
    const vals = s.getRange(2, 1, s.getLastRow() - 1, 10).getValues();   // A..J
    vals.forEach(row => {
      const d = normalizeDate_(row[3]);
      if (!d) return;
      const ms = stripTime_(d).getTime();
      if (ms < minMs || ms > maxMs) return;                 // upcoming window only
      const id = String(row[7] || '').trim();
      const notes = String(row[8] || '');
      // The child count has its own column, so strip "N children" out of Notes to
      // drop the redundancy — but KEEP everything else ("Private", a guide tag
      // like "Aldo", "moved from X"), which is how those are recognised.
      const feedNotes = notes.replace(/\b\d+\s*child(?:ren)?\b/ig, '')
        .replace(/\s*[·;,]\s*[·;,]\s*/g, ' · ').replace(/^[\s·;,]+|[\s·;,]+$/g, '').trim();
      const managerNote = String(row[9] || '');             // col J
      const pc = (id && prev[id]) ? prev[id] : { checkedIn: '', at: '', guide: '' };
      rows.push([
        dateKey_(d), normalizeTime_(row[4]), language,
        String(row[0] || ''), String(row[1] || ''), Number(row[2] || 0),
        childrenFromNotes_(notes), String(row[5] || ''), Number(row[6] || 0),
        id, feedNotes, managerNote, pc.checkedIn, pc.at,
        pc.guide || '',      // O = Guide (Control keeps this current; preserved here)
        'booking'            // P = Type (a real reservation, vs a 'shift' placeholder)
      ]);
    });
  });

  // Carry over Control's shift placeholders, but ONLY for a shift that now has no
  // real booking (a booking supersedes the empty-shift placeholder) and is still
  // in the window. Keyed by date|time|language|private so a private and a regular
  // placeholder at one slot stay distinct.
  const shiftKeyOf = r => dateKey_(normalizeDate_(r[0])) + '|' + normalizeTime_(r[1]) + '|' +
    String(r[2] || '').toLowerCase() + '|' + (/privat/i.test(String(r[10] || '')) ? 'P' : 'R');
  const haveBooking = {};
  rows.forEach(r => { haveBooking[shiftKeyOf(r)] = true; });
  shiftRows.forEach(sr => {
    const d = normalizeDate_(sr[0]);
    if (!d) return;
    const ms = stripTime_(d).getTime();
    if (ms < minMs || ms > maxMs) return;              // aged out
    if (haveBooking[shiftKeyOf(sr)]) return;           // a real booking now covers this shift
    rows.push(sr);
  });

  // Keep a staffed tour alive after its LAST guest cancels.
  // A manager assigns a guide to a day/time/language whether or not there are
  // guests, so the assignment must outlive the bookings it was made alongside.
  // The grid is the authority; its guide is mirrored onto the feed's Guide column
  // (O), so the pre-rebuild rows we snapshotted at the top still carry it even
  // though the cancelled booking's language-tab row is already gone. For any
  // regular/SF shift that HAD a guide but now has NO booking and NO carried
  // placeholder, re-emit a 0-person 'shift' placeholder with that guide — exactly
  // how a bare (never-booked) assignment is shown — so the empty-but-staffed tour
  // survives. PRIVATE tours are intentionally excluded: a private card appears
  // only when a private booking exists. An unassigned (cleared) shift carries no
  // guide here, so it is left to disappear, which is correct.
  const assignedPlaceholder = {};                       // shiftKey -> a ready Type='shift' row
  oldRows.forEach(r => {
    if (/privat/i.test(String(r[10] || ''))) return;    // private shows only when booked
    const guide = String(r[14] || '').trim();           // O = the mirrored grid assignment
    if (!guide) return;                                 // unassigned/cleared -> let it vanish
    const d = normalizeDate_(r[0]); if (!d) return;
    const ms = stripTime_(d).getTime();
    if (ms < minMs || ms > maxMs) return;               // outside the feed window
    const isSf = bookingIsSfExtSource_(String(r[7] || ''));   // H = Source
    // Same 16-col shape Control uses for a bare-assignment placeholder: an SF
    // placeholder carries a GYG-SF source so the portal files it under SF; a
    // regular one carries none.
    assignedPlaceholder[shiftKeyOf(r)] = [
      dateKey_(d), normalizeTime_(r[1]), String(r[2] || ''),
      '', '', 0, 0, (isSf ? RNR.SOURCE.SF_EXT : ''), 0, '', '', '', '', '', guide, 'shift'
    ];
  });
  // Don't double a shift the real bookings (above) or a carried placeholder already show.
  const haveShiftRow = {};
  rows.forEach(r => { if (String(r[15] || '').trim().toLowerCase() === 'shift') haveShiftRow[shiftKeyOf(r)] = true; });
  Object.keys(assignedPlaceholder).forEach(k => {
    if (haveBooking[k] || haveShiftRow[k]) return;
    rows.push(assignedPlaceholder[k]);
  });

  rows.sort((a, b) => (a[0] + a[1]).localeCompare(b[0] + b[1]));

  // 3. Write header (once, or when it grew) + rows. Check both the first and the
  //    LAST header cell, so a feed that predates the Guide/Type columns gets them
  //    added on the next rebuild instead of leaving 16-col rows under a 14-col head.
  const head = sh.getRange(1, 1, 1, H.length).getValues()[0];
  if (String(head[0] || '') !== H[0] || String(head[H.length - 1] || '') !== H[H.length - 1]) {
    sh.getRange(1, 1, 1, H.length).setValues([H])
      .setFontWeight('bold').setBackground('#2563eb').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  const lastNow = sh.getLastRow();
  if (lastNow >= 2) sh.getRange(2, 1, lastNow - 1, H.length).clearContent();
  if (rows.length) {
    sh.getRange(2, 2, rows.length, 1).setNumberFormat('@');    // Time as text
    sh.getRange(2, 10, rows.length, 1).setNumberFormat('@');   // Booking ID as text
    sh.getRange(2, 14, rows.length, 1).setNumberFormat('@');   // Check-in time as text
    sh.getRange(2, 1, rows.length, H.length).setValues(rows);
  }
  // Cross-project signal to the PORTAL: write a tiny Drive "feed stamp" = a signature of WHICH
  // bookings are now in the feed, so the portal can tell (cheaply, without opening this sheet) that
  // a booking landed/left since it built its cached read-model file. Best-effort; never breaks the rebuild.
  try { writePortalFeedStamp_(portalFeedSig_(rows)); } catch (e) {}
  return rows.length;
}

// Signature of the booking SET now in the feed (count + hash of sorted Booking IDs). MUST match the
// portal's portalFeedSig_ (guidePortal.gs) exactly. Booking IDs are at col J (index 9); 'shift'
// placeholder rows have none and are skipped.
var PORTAL_FEED_STAMP_FNAME = 'portal-feed-stamp.json';
function portalFeedSig_(rows) {
  const ids = [];
  (rows || []).forEach(function (r) { const id = String(r[9] || '').trim(); if (id) ids.push(id); });
  ids.sort();
  const h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, ids.join('|')));
  return ids.length + ':' + h;
}
// The guide portal may run as a DIFFERENT Google account (the "B" account on a load split). A bare
// DriveApp.getFilesByName writes to THIS (booking) account's Drive, which that other account cannot
// see — so the portal's new-booking guard would never observe the stamp. Write it into a SHARED-DRIVE
// folder named by the STAMP_FOLDER_ID Script Property (the SAME id set on the portal project) so both
// accounts share one file. Unset (single-account / legacy) → the old by-name behaviour, unchanged.
function portalStampFolder_() {
  try {
    const id = PropertiesService.getScriptProperties().getProperty('STAMP_FOLDER_ID');
    return id ? DriveApp.getFolderById(id) : null;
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

// ONE-TAP (booking project): wire the SAME shared stamp folder the portal lanes read, then rebuild
// the feed once so the first stamp is written into that folder immediately. After this, every feed
// rebuild refreshes the stamp automatically (writePortalFeedStamp_ at the end of rebuildPortalFeed_).
// Pair it with armReadModelFastPath() on BOTH portal lanes (same folder id). SAFE: if the folder is
// wrong the portal simply stays on its correct Sheet path — nothing breaks, no stale data.
function armFeedStamp() {
  const props = PropertiesService.getScriptProperties();
  // Private R&R Drive folder shared by both accounts (owner rootsandroadstours@ = this account).
  const SHARED_STAMP_FOLDER_ID = '1j67tTXm_xvDoxPvfSa4r_7coHgT16Di8';
  props.setProperty('STAMP_FOLDER_ID', SHARED_STAMP_FOLDER_ID);
  safeRebuildPortalFeed_();                      // rebuild writes the current stamp into the folder
  let stamp = null;
  try {
    const folder = portalStampFolder_();
    const it = folder ? folder.getFilesByName(PORTAL_FEED_STAMP_FNAME) : null;
    if (it && it.hasNext()) stamp = JSON.parse(it.next().getBlob().getDataAsString());
  } catch (e) { stamp = null; }
  return { ok: !!stamp, STAMP_FOLDER_ID: SHARED_STAMP_FOLDER_ID, stamp: stamp,
    next: stamp ? 'Stamp written to the shared folder. Run armReadModelFastPath() on both portal lanes.'
                : 'Folder set but stamp not confirmed — check the folder is shared with this account.' };
}

// Maintain Past2Days — a rolling snapshot of Portal Feed rows for the last
// RNR.PAST_FEED_DAYS days, keeping each past tour's roster WITH its check-in (M/N)
// and assigned guide (O) after it has left the live feed. This is what powers the
// portal's manager History view (mark no-shows, undo a check-in). The rows the
// rebuild just read (`oldFeedRows`, the freshest M/N/O) are overlaid onto what is
// already here and pruned to the window, so a tour's detail survives exactly
// PAST_FEED_DAYS days. Best-effort: a failure here never breaks the live rebuild.
function updatePast2DaysFeed_(ss, oldFeedRows) {
  try {
    const H = RNR.PORTAL_FEED_HEADERS;
    const today = stripTime_(new Date());
    const hiMs = today.getTime();                          // strictly before today
    const loMs = hiMs - RNR.PAST_FEED_DAYS * 86400000;     // and no older than N days back
    const inWindow = ms => ms >= loMs && ms < hiMs;

    let sh = ss.getSheetByName(RNR.SHEETS.PAST_FEED);

    // One row per booking per shift; a later writer (the fresh feed) wins over a
    // stale snapshot copy, so M/N/O stay current right up to the moment of aging out.
    const byKey = {};
    const keyOf = r => String(r[9] || '').trim() + '|' +
      dateKey_(normalizeDate_(r[0])) + '|' + normalizeTime_(r[1]) + '|' +
      String(r[2] || '').toLowerCase() + '|' + (/privat/i.test(String(r[10] || '')) ? 'P' : 'R');
    const pad16 = r => { const x = r.slice(0, 16); while (x.length < 16) x.push(''); return x; };
    const consider = r => {
      const d = normalizeDate_(r[0]); if (!d) return;
      if (!inWindow(stripTime_(d).getTime())) return;                       // outside the 2-day window
      if (String(r[15] || '').trim().toLowerCase() === 'shift') return;     // empty placeholder: nothing to review
      if (!String(r[9] || '').trim()) return;                              // must have a Booking ID
      byKey[keyOf(r)] = pad16(r);
    };

    if (sh && sh.getLastRow() >= 2) {
      const cols = Math.min(Math.max(sh.getLastColumn(), 10), 16);
      sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues().forEach(consider);   // keep in-window rows
    }
    (oldFeedRows || []).forEach(consider);                                 // overlay the freshest aging rows

    if (!sh) { sh = ss.insertSheet(RNR.SHEETS.PAST_FEED); try { sh.hideSheet(); } catch (e) { /* fine visible */ } }
    const head = sh.getRange(1, 1, 1, H.length).getValues()[0];
    if (String(head[0] || '') !== H[0] || String(head[H.length - 1] || '') !== H[H.length - 1]) {
      sh.getRange(1, 1, 1, H.length).setValues([H])
        .setFontWeight('bold').setBackground('#64748b').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    const lastNow = sh.getLastRow();
    if (lastNow >= 2) sh.getRange(2, 1, lastNow - 1, H.length).clearContent();
    const rows = Object.keys(byKey).map(k => byKey[k])
      .sort((a, b) => (String(a[0]) + a[1]).localeCompare(String(b[0]) + b[1]));
    if (rows.length) {
      sh.getRange(2, 2, rows.length, 1).setNumberFormat('@');    // Time as text
      sh.getRange(2, 10, rows.length, 1).setNumberFormat('@');   // Booking ID as text
      sh.getRange(2, 14, rows.length, 1).setNumberFormat('@');   // Check-in time as text
      sh.getRange(2, 1, rows.length, H.length).setValues(rows);
    }
    return rows.length;
  } catch (e) {
    logError_('updatePast2DaysFeed_', e, RNR.SHEETS.PAST_FEED);
    return 0;
  }
}


/******************************************************
 * 11b. FULL-TOUR ALERTS  (reach the cap -> close it / add a 2nd guide)
 ******************************************************/

// True when the source is the Sagrada-exterior product (its own tour, either
// account: GYG-SF or Viator-SF).
function bookingIsSfExtSource_(source) {
  const s = String(source || '').trim().toLowerCase();
  return s === String(RNR.SOURCE.SF_EXT).toLowerCase() ||
         s === String(RNR.SOURCE.SF_EXT_VIATOR).toLowerCase();
}

// A compact, unambiguous day label from a yyyy-MM-dd key: "Fri 26 Sep".
function tourDayLabel_(dateKey) {
  const d = new Date(String(dateKey) + 'T12:00:00');
  if (isNaN(d.getTime())) return String(dateKey || '');
  return Utilities.formatDate(d, 'Europe/Madrid', 'EEE d MMM');
}

// Normalise a Portal Feed DATE cell to "yyyy-MM-dd". The column comes back as a
// real Date in production but as text in unit tests, so handle both — otherwise a
// value like "Thu Oct 15 2026 00:00:00 GMT+0200" would leak into an alert subject.
// Built from the Date's own components so there is no timezone surprise.
function feedYmd_(v) {
  const ymd = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  if (v instanceof Date && !isNaN(v.getTime())) return ymd(v);
  const s = String(v || '').trim();
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);           // already "yyyy-MM-dd[...]"
  if (m) return m[0];
  const d = new Date(s);                                  // last resort: a raw date string
  return isNaN(d.getTime()) ? s : ymd(d);
}

// Group every upcoming real booking in the Portal Feed into its tour card, keyed
// date|time|language|variant exactly like the portal (the regular "3h" tour and
// the Sagrada-exterior "SF" are different tours; private tours are excluded, each
// its own single group). Returns { key -> {people, …} } where people = adults +
// children (the head-count walking with the guide). Kept separate from
// capacityAlerts_ so it can be unit-tested without sending mail.
function readUpcomingTourGroups_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(RNR.SHEETS.PORTAL_FEED);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const H = RNR.PORTAL_FEED_HEADERS;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, H.length).getValues();
  v.forEach(r => {
    if (String(r[15] || '').trim().toLowerCase() === 'shift') return;   // 0-person placeholder
    const dateKey = feedYmd_(r[0]);                      // Sheets returns the date as a Date object in prod
    const time = normalizeTime_(r[1]);
    const language = String(r[2] || '').trim();
    if (!dateKey || !time) return;
    const source = String(r[7] || '').trim();
    const isSf = bookingIsSfExtSource_(source);
    const isPriv = !isSf && /privat/i.test(String(r[10] || ''));
    if (isPriv) return;                                  // private = its own single group; no cap
    const variant = isSf ? 'SF' : '3h';
    const key = dateKey + '|' + time + '|' + language.toLowerCase() + '|' + variant;
    const adults = Number(r[5] || 0) || 0;
    const children = Number(r[6] || 0) || 0;
    const guide = String(r[14] || '').trim();
    const g = out[key] || (out[key] = {
      key, dateKey, time, language, variant,
      adults: 0, children: 0, people: 0, guide: '', sources: {}, bookings: []
    });
    g.adults += adults; g.children += children; g.people = g.adults + g.children;
    if (!g.guide && guide) g.guide = guide;
    const sk = source || '(unknown)';
    g.sources[sk] = (g.sources[sk] || 0) + adults + children;
    g.bookings.push({ name: String(r[3] || '').trim(), people: adults + children, source: source });
  });
  return out;
}

// Read/write the "already alerted" set (key -> level) kept in a Script Property, so
// the once-per-tour rule survives across runs. A read failure yields {} (alert
// again rather than go silent); a write failure only logs.
function readCapacityState_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(RNR.CAPACITY_ALERT_PROP);
    const o = raw ? JSON.parse(raw) : {};
    return (o && typeof o === 'object') ? o : {};
  } catch (e) { return {}; }
}
function writeCapacityState_(obj) {
  try {
    PropertiesService.getScriptProperties().setProperty(RNR.CAPACITY_ALERT_PROP, JSON.stringify(obj || {}));
  } catch (e) { logError_('capacity state write failed', e, ''); }
}

// Effective head-count toward the full-tour cap. Adults always count; children are
// free up to 5, but once there are MORE than 5 children every child counts as half
// an adult (so 17+13 -> 17 + 13*0.5 = 23.5 >= 20 trips a child-heavy tour that
// adults alone would not). Must match the control project's fullTourCount_ so this
// email and the portal's red "Full" outline always agree.
function fullTourCount_(adults, children) {
  const a = Number(adults || 0), c = Number(children || 0);
  return a + (c > 5 ? c * 0.5 : 0);
}

// How many guides a GROUP tour wants for a given head-count: one up to the cap, then one
// more per full cap (20->2, 40->3, 60->4), capped at 4. Tier width = the full-tour cap,
// so this and the guide portal's red "Full" outline / assign rows agree. MUST match the
// control project's guidesWantedFor_ (duplicated across projects — edit both).
function guidesWantedFor_(count) {
  const cap = Number(RNR.TOUR_FULL_THRESHOLD) || 20;
  const n = Number(count || 0);
  if (n < cap) return 1;
  return Math.min(4, Math.floor(n / cap) + 1);
}

// Email management the moment an upcoming group tour reaches the people cap so they
// can close it (pause availability on the platforms/website) or add a second guide.
// Fires once per tour — alerted tours are remembered in a Script Property and only
// re-alert if a tour drops below the cap and later refills. State is persisted ONLY
// after a successful send, so a thrown email is retried next run: a rare duplicate
// alert is acceptable, a missed "tour is full" is not.
function capacityAlerts_() {
  const groups = readUpcomingTourGroups_();
  const THRESH = Number(RNR.TOUR_FULL_THRESHOLD) || 20;
  const prev = readCapacityState_();
  const next = {};
  const crossed = [];
  Object.keys(groups).forEach(key => {
    const g = groups[key];
    // Cap = adults + half each child once there are >5 children (fullTourCount_) —
    // SAME rule as the guide portal's red "Full" outline, so the email and the
    // portal always agree. The guide TIER (how many guides it wants) escalates: 20->2,
    // 40->3, 60->4. We alert each time a tour crosses into a HIGHER tier, so a 40-person
    // tour that already alerted at 20 gets a fresh "add a 3rd guide" email.
    const cnt = fullTourCount_(g.adults, g.children);
    const want = guidesWantedFor_(cnt);                        // 1..4
    if (want >= 2) {
      // Legacy state stored a raw head-count (>4); convert it to the tier it implies so
      // we don't spuriously re-alert after this change ships.
      let pv = Number(prev[key]) || 0;
      const prevTier = pv > 4 ? guidesWantedFor_(pv) : pv;
      if (want > prevTier) { g.guidesWanted = want; crossed.push(g); }   // crossed into a higher tier
      next[key] = want;                                        // remember the tier we've alerted at
    }
    // below the cap (want 1) -> not carried into `next`, so a later refill re-alerts
  });
  if (crossed.length) {
    crossed.sort((a, b) => (a.dateKey + a.time).localeCompare(b.dateKey + b.time));
    if (crossed.length === 1) sendCapacityAlertEmail_(crossed[0], THRESH);
    else sendCapacityDigestEmail_(crossed, THRESH);
  }
  // Persist only AFTER a successful send: if mail throws, the phase aborts before
  // this line, the old state is kept, and the alert is retried next run. A rare
  // duplicate alert is acceptable; a MISSED "tour is full" is not.
  writeCapacityState_(next);
  return crossed.length;
}

// Single-tour alert: everything actionable is in the subject line
// (🔴 {language}[ · SF] · {date} {time} · FULL {adults} adults[ +Nk] — close or add
// 2nd guide); the body carries the per-source and per-booking breakdown.
function sendCapacityAlertEmail_(g, thresh) {
  const sfTag = g.variant === 'SF' ? ' · SF' : '';
  const kids = g.children ? ' +' + g.children + 'k' : '';
  const want = Number(g.guidesWanted) || 2;                     // 2nd at 20, 3rd at 40, 4th at 60
  const subject = '🔴 ' + g.language + sfTag + ' · ' + tourDayLabel_(g.dateKey) + ' ' + g.time +
                  ' · FULL ' + g.adults + ' adults' + kids + ' — close or add ' + ordinal_(want) + ' guide';
  MailApp.sendEmail({ to: RNR.INTERNAL_ALERT_TO, subject: subject, body: capacityAlertBody_(g, thresh) });
}
// "2nd" / "3rd" / "4th" for the guide number in alerts.
function ordinal_(n) {
  const k = Number(n) || 0;
  return k === 2 ? '2nd' : k === 3 ? '3rd' : k === 4 ? '4th' : (k + 'th');
}

// Build the plain-text body of a single-tour alert: what to do, the tour line,
// adults/children, assigned guide, the per-source and per-booking breakdown, and
// the machine-readable removal marker cleanupExpiredCapacityAlerts_ reads back.
function capacityAlertBody_(g, thresh) {
  const want = Number(g.guidesWanted) || 2;
  const cnt = fullTourCount_(g.adults, g.children);
  const L = [];
  if (want <= 2) {
    L.push('This tour has reached the ' + thresh + '-person cap (children are free up to 5, then each counts as half an adult).');
    L.push('CLOSE it (pause its availability on the platforms / website) OR schedule a second guide.');
  } else {
    // 40 -> 3rd guide, 60 -> 4th: it already has lower-tier guides; now it wants one more.
    L.push('This tour has grown to ' + cnt + ' (cap ' + thresh + '; children free up to 5, then half each) — it now wants ' + want + ' guides.');
    L.push('CLOSE it (pause its availability on the platforms / website) OR schedule a ' + ordinal_(want) + ' guide.');
  }
  L.push('');
  L.push('Tour:    ' + tourDayLabel_(g.dateKey) + ' at ' + g.time +
         '  (' + g.language + (g.variant === 'SF' ? ' · Sagrada exterior' : '') + ')');
  L.push('Adults:  ' + g.adults + '  (plus ' + g.children + ' child' + (g.children === 1 ? '' : 'ren') +
         ' — ' + g.people + ' people total)');
  L.push('Guide:   ' + (g.guide || 'Not assigned yet'));
  L.push('');
  L.push('By source:');
  Object.keys(g.sources).sort((a, b) => g.sources[b] - g.sources[a])
    .forEach(s => L.push('  ' + s + ': ' + g.sources[s]));
  L.push('');
  L.push('Bookings (' + g.bookings.length + '):');
  g.bookings.slice().sort((a, b) => b.people - a.people)
    .forEach(b => L.push('  ' + (b.name || '(no name)') + ' — ' + b.people + ' (' + (b.source || '?') + ')'));
  L.push('');
  L.push('You will not be alerted again for this tour unless it grows enough to want ANOTHER guide (40 → 3rd, 60 → 4th), or it drops below ' + thresh + ' and fills up again.');
  L.push('');
  // Machine-readable (and human) marker: cleanupExpiredCapacityAlerts_ reads the
  // ISO date + time back from here and trashes this alert once the tour has run.
  L.push('This alert is removed automatically after the tour runs: ' + g.dateKey + ' ' + g.time + '.');
  return L.join('\n');
}

// When several tours cross the cap in one pass, send one digest instead of a burst
// of separate emails. Carries one removal marker per tour so the cleanup sweep can
// trash the digest once every tour it covers has run.
function sendCapacityDigestEmail_(list, thresh) {
  const subject = '🔴 ' + list.length + ' tours full (' + thresh + '+) — close or add a guide';
  const blocks = list.map(g => {
    const sfTag = g.variant === 'SF' ? ' · SF' : '';
    const want = Number(g.guidesWanted) || 2;
    return '• ' + g.language + sfTag + ' · ' + tourDayLabel_(g.dateKey) + ' ' + g.time +
           ' — ' + g.adults + ' adults (+' + g.children + ' children, ' + g.people + ' total)' +
           ' — add ' + ordinal_(want) + ' guide — guide: ' + (g.guide || 'none');
  });
  // One removal marker per tour (ISO date + time): cleanupExpiredCapacityAlerts_
  // reads these and trashes the digest once EVERY tour it covers has run.
  const markers = list.map(g =>
    'This alert is removed automatically after the tour runs: ' + g.dateKey + ' ' + g.time + '.');
  const body = list.length + ' upcoming tours have reached the ' + thresh + '-person cap (kids free up to 5, then half each). ' +
    'Close each on the platforms / website, or add a second guide:\n\n' + blocks.join('\n') +
    '\n\n(One alert per tour — they will not repeat unless they drop below ' + thresh + ' and refill.)' +
    '\n\n' + markers.join('\n');
  MailApp.sendEmail({ to: RNR.INTERNAL_ALERT_TO, subject: subject, body: body });
}

// Trash each full-tour alert once its tour is over, since you can no longer close
// it or add a guide. The start time is read back from the locale-independent ISO
// marker the sender wrote into the body ("…after the tour runs: 2026-10-16 10:30
// AM."); a digest carries one marker per tour and is trashed only when every tour
// it covers has passed. Matches only our own alerts (the 🔴 subject plus the marker
// phrase), so it can never touch a real booking email, and an alert whose date
// can't be read is left alone — never a guess-delete. Best-effort and bounded.
function cleanupExpiredCapacityAlerts_() {
  let threads;
  try {
    // One search covers BOTH full-tour and private alerts — they share the
    // "after the tour runs: <date> <time>" body marker. The subject check below
    // guarantees we only ever trash our own alerts.
    threads = GmailApp.search('"after the tour runs" newer_than:400d', 0, 80) || [];
  } catch (e) { return; }

  const now = Date.now();
  threads.forEach(thread => {
    try {
      const subject = thread.getFirstMessageSubject() || '';
      // our capacity alerts ("… close or add a 2nd guide") OR our private alerts
      // ("Close Private Tours, …") ONLY — never a real booking email.
      if (!/close or add (?:a )?2nd guide/i.test(subject) && !/close private tours/i.test(subject)) return;

      let bodyText = '';
      try { bodyText = thread.getMessages().map(m => getBestMessageText_(m)).join('\n'); } catch (e) { bodyText = ''; }

      const whens = [];
      const re = /after the tour runs:\s*(\d{4}-\d{2}-\d{2})\s+(\d{1,2}:\d{2}\s*(?:AM|PM))/gi;
      let m;
      while ((m = re.exec(bodyText)) !== null) {
        const when = combineDateTime_(m[1], m[2]);
        if (when && !isNaN(when.getTime())) whens.push(when.getTime());
      }
      if (!whens.length) return;                       // unreadable date -> leave it, never guess

      // Trash only once the LAST tour the alert covers is in the past.
      if (now >= Math.max.apply(null, whens)) safeTrash_(thread);
    } catch (e) { /* best-effort; a leftover alert is harmless */ }
  });
}


/******************************************************
 * 11c. PRIVATE-TOUR ALERTS  (a private is booked -> close the others at that slot)
 ******************************************************/

// Every upcoming PRIVATE booking in the Portal Feed as a flat list — one entry per
// private tour, so a private gets one email rather than a digest. Kept separate
// from readUpcomingTourGroups_ (which excludes private) so it is unit-testable
// without sending mail.
function readUpcomingPrivateBookings_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(RNR.SHEETS.PORTAL_FEED);
  const out = [];
  if (!sh || sh.getLastRow() < 2) return out;
  const H = RNR.PORTAL_FEED_HEADERS;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, H.length).getValues();
  v.forEach(r => {
    if (String(r[15] || '').trim().toLowerCase() === 'shift') return;   // 0-person placeholder
    const dateKey = feedYmd_(r[0]);                      // Sheets returns the date as a Date object in prod
    const time = normalizeTime_(r[1]);                   // -> "10:30 AM" (handles a Date cell too)
    const bookingId = String(r[9] || '').trim();
    if (!dateKey || !time || !bookingId) return;
    const source = String(r[7] || '').trim();
    const isSf = bookingIsSfExtSource_(source);
    const isPriv = !isSf && /privat/i.test(String(r[10] || ''));
    if (!isPriv) return;                                 // PRIVATE bookings only
    out.push({
      bookingId: bookingId,
      dateKey: dateKey,
      time: time,                                         // feed display time, e.g. "10:30 AM"
      source: source,
      language: String(r[2] || '').trim(),
      name: String(r[3] || '').trim(),
      people: (Number(r[5] || 0) || 0) + (Number(r[6] || 0) || 0),
      guide: String(r[14] || '').trim()
    });
  });
  return out;
}

// Read/write the "already alerted" set for privates (keyed by booking id) in a
// Script Property, so the once-per-booking rule survives across runs. Same failure
// policy as the capacity state: a bad read yields {}, a bad write only logs.
function readPrivateAlertState_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(RNR.PRIVATE_ALERT_PROP);
    const o = raw ? JSON.parse(raw) : {};
    return (o && typeof o === 'object') ? o : {};
  } catch (e) { return {}; }
}
function writePrivateAlertState_(obj) {
  try {
    PropertiesService.getScriptProperties().setProperty(RNR.PRIVATE_ALERT_PROP, JSON.stringify(obj || {}));
  } catch (e) { logError_('private alert state write failed', e, ''); }
}

// Short platform label for the alert subject: GYG_RR (main GYG), GYG_SS (2nd GYG
// account), Viator, else the raw source.
function privateSourceLabel_(source) {
  const s = String(source || '').trim();
  if (s === RNR.SOURCE.GYG) return 'GYG_RR';
  if (s === RNR.SOURCE.GYG2) return 'GYG_SS';
  if (s === RNR.SOURCE.VIATOR) return 'Viator';
  return s || '?';
}
// A date (yyyy-MM-dd, Date, or raw string) -> "10/21/2026" (US month/day/year).
function privateDateMDY_(dateKey) {
  const m = feedYmd_(dateKey).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? (Number(m[2]) + '/' + Number(m[3]) + '/' + m[1]) : feedYmd_(dateKey);
}
// "10:30 AM" / "3:30 PM" -> "10:30" / "15:30" (24h, for a compact subject line).
function time24FromLabel_(t) {
  const m = String(t || '').trim().match(/^(\d{1,2}):(\d{2})\s*(AM|PM)?$/i);
  if (!m) return String(t || '');
  let h = Number(m[1]); const ap = (m[3] || '').toUpperCase();
  if (ap === 'PM' && h !== 12) h += 12;
  if (ap === 'AM' && h === 12) h = 0;
  return String(h).padStart(2, '0') + ':' + m[2];
}

// Email one message per private tour once it is booked, so they can close the
// other private slots at that day+time (a private takes the whole slot). Fires once
// per booking (keyed by id); a cancelled private drops out of the state so a re-book
// re-alerts. Each send is marked only on success, so a mail hiccup retries just that
// one. MailApp send only — no Gmail read quota.
function privateBookingAlerts_() {
  const bookings = readUpcomingPrivateBookings_();
  const prev = readPrivateAlertState_();
  const next = {};
  let sentN = 0;
  bookings
    .slice()
    .sort((a, b) => (a.dateKey + a.time).localeCompare(b.dateKey + b.time))
    .forEach(b => {
      if (prev[b.bookingId] != null) { next[b.bookingId] = true; return; }   // already alerted
      try { sendPrivateAlertEmail_(b); next[b.bookingId] = true; sentN++; }
      catch (e) { /* not marked -> retried next pass, no duplicate for the others */ }
    });
  writePrivateAlertState_(next);   // bookings no longer present drop out -> re-arm on re-book
  return sentN;
}

// Send one private-tour alert. Everything is in the subject so it reads from a
// phone notification without opening ("🔴 Private GYG_RR 10:30 10/21/2026"); the
// body is one action line plus the hidden removal marker the cleanup sweep reads.
function sendPrivateAlertEmail_(b) {
  const subject = '🔴 Private ' + privateSourceLabel_(b.source) + ' ' +
                  time24FromLabel_(b.time) + ' ' + privateDateMDY_(b.dateKey);
  // Essential info is in the subject; the body is one action line + a hidden,
  // machine-readable marker (cleanupExpiredCapacityAlerts_ reads the ISO date +
  // time back from it and trashes the alert once the tour has run).
  const body =
    'Close the other private tours at this day + time — a private takes the whole slot.\n\n' +
    '(auto-removed after the tour runs: ' + b.dateKey + ' ' + b.time + ')';
  MailApp.sendEmail({ to: RNR.INTERNAL_ALERT_TO, subject: subject, body: body });
}


/******************************************************
 * 12. DEDUPLICATION
 ******************************************************/

// Remove duplicate rows from every active language tab, surgically.
// A row with no duplicate is left exactly as it is (so a manually typed name, note
// or odd source is never reconstructed and lost); among duplicates, the best data
// is merged into the first one and only the redundant copies are deleted. This
// avoids a whole-tab parse->rewrite, which could wipe a tab on a transient write
// failure and mangle hand-entered rows.
function dedupeActiveSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  activeSheetNames_().forEach(sheetName => {
    const sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 3) return;

    sh.getRange('B:B').setNumberFormat('@');

    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();

    const survivors = [];             // { rowIndex, booking, merged }
    const deleteRows = [];
    rows.forEach((row, i) => {
      const b = rowToBooking_(row, sheetName);
      const s = survivors.find(x => sameBooking_(x.booking, b));
      if (!s) { survivors.push({ rowIndex: i + 2, booking: b, merged: false }); return; }
      const better = chooseBetterBooking_(s.booking, b);
      if (JSON.stringify(better) !== JSON.stringify(s.booking)) { s.booking = better; s.merged = true; }
      deleteRows.push(i + 2);         // duplicates an earlier row -> remove this one
    });

    survivors.forEach(s => { if (s.merged) writeBookingRow_(sh, s.rowIndex, s.booking); });
    deleteRows.sort((a, b) => b - a).forEach(r => withRetry_(() => sh.deleteRow(r)));
  });
}


// Collapse a list of parsed bookings to the unique ones, keeping the richest copy
// of each (chooseBetterBooking_) and dropping anything that is not a valid booking.
function uniqueBookings_(bookings) {
  const out = [];

  bookings.map(normalizeBooking_).forEach(b => {
    if (!isValidBooking_(b)) return;
    const idx = out.findIndex(x => sameBooking_(x, b));
    if (idx === -1) out.push(b);
    else out[idx] = chooseBetterBooking_(out[idx], b);
  });

  return out;
}


// Of two copies of the same booking, return the one carrying more information. The
// score rewards a longer name/phone, a real income, and explicit time/guest fields,
// so a fuller confirmation beats a sparse re-parse.
function chooseBetterBooking_(a, b) {
  const A = normalizeBooking_(a);
  const B = normalizeBooking_(b);

  const score = x =>
    String(x.name || '').length +
    String(x.phone || '').length +
    (Number(x.income || 0) > 0 ? 30 : 0) +
    (x.hasExplicitTime ? 10 : 0) +
    (x.hasExplicitGuests ? 10 : 0);

  return score(B) > score(A) ? B : A;
}


/******************************************************
 * 13. MATCHING
 ******************************************************/

// Decide whether two bookings are the same reservation. Same platform id (within
// one source) is authoritative; two DIFFERENT ids always mean different bookings
// and are never merged. With no id to compare it falls back to a soft match:
// strict (name AND phone AND date AND time) for confirmations, or lenient (date +
// time + phone-OR-name) for modifications, which often drop the phone or tweak the
// name.
function sameBooking_(a, b, opts) {
  const A = normalizeBooking_(a);
  const B = normalizeBooking_(b);

  if (!A.source || !B.source || A.source !== B.source) return false;

  const sameId = A.bookingId && B.bookingId &&
                 normalizeId_(A.bookingId) === normalizeId_(B.bookingId);
  const compatibleName = namesCompatible_(A.name, B.name);

  if (sameId && compatibleName) return true;

  // Viator and GetYourGuide ids are globally unique per booking, so an id
  // match alone is authoritative even if the name text differs slightly.
  if (sameId && (A.source === RNR.SOURCE.VIATOR || A.source === RNR.SOURCE.GYG ||
                 A.source === RNR.SOURCE.GYG2 || A.source === RNR.SOURCE.SF_EXT ||
                 A.source === RNR.SOURCE.SF_EXT_VIATOR)) return true;

  // DIFFERENT ids => DIFFERENT bookings. Never merge two rows that both carry a
  // platform id when those ids differ, even if the name/phone/date/time line up
  // (the same guest can book the same slot twice, or two people share a phone).
  // Merging them would silently drop a real booking.
  const bothHaveIds = A.bookingId && B.bookingId;
  if (bothHaveIds && !sameId) return false;

  // Soft match only when at least one side has no id to compare.
  const samePhone = A.phoneKey && B.phoneKey && A.phoneKey === B.phoneKey;
  const sameDate = A.dateKey && B.dateKey && A.dateKey === B.dateKey;
  const sameTime = normalizeTime_(A.time) === normalizeTime_(B.time);

  // LENIENT (modifications only): match the way cancellations do — same
  // date + time and EITHER the phone OR a compatible name. A modification email
  // often drops the phone or tweaks the name, so requiring both would miss it
  // and create a duplicate row. Confirmations keep the STRICT rule below (both
  // phone AND name), so two genuinely different walk-up bookings never merge.
  if (opts && opts.lenient) return sameDate && sameTime && (samePhone || compatibleName);

  return compatibleName && samePhone && sameDate && sameTime;
}


// Loose name equality: equal after normalising, or one is a prefix word-boundary
// of the other (so "Maria" matches "Maria Garcia" when a platform drops the
// surname). Both sides must be non-empty.
function namesCompatible_(a, b) {
  const A = normalizeNameKey_(a);
  const B = normalizeNameKey_(b);

  if (!A || !B) return false;
  if (A === B) return true;
  if (A.length >= 4 && B.startsWith(A + ' ')) return true;
  if (B.length >= 4 && A.startsWith(B + ' ')) return true;
  return false;
}


/******************************************************
 * 14. SORTING
 ******************************************************/

// Sort every active language tab by date then time (earliest first), rewriting the
// rows in bulk. Run after dedupe so insert-in-place upserts can't leave a tab out
// of order.
function sortActiveSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  activeSheetNames_().forEach(sheetName => {
    const sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 3) return;

    sh.getRange('B:B').setNumberFormat('@');

    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
    // Drop blank / phantom rows before rewriting. A blank row maps to a DEFAULT
    // booking (normalizeBooking_ fills guests=1, income=0, no name/id/date), and
    // if it is written back it lands as a stray "1 / 0" row — blank date sorts to
    // the very bottom, so these pile up under the real list and never clear. (That
    // is exactly what left 6 of them at the foot of the English tab after an old
    // wipe-and-recover.) isValidBooking_ keeps only real rows: a genuine booking
    // always has name + id + date + time + language + source, so nothing real is
    // dropped — and this self-cleans any existing strays on the next sort.
    const bookings = rows.map(row => rowToBooking_(row, sheetName)).filter(isValidBooking_);

    bookings.sort((a, b) => combineDateTime_(a.date, a.time) - combineDateTime_(b.date, b.time));

    withRetry_(() => sh.getRange(2, 1, sh.getLastRow() - 1, 9).clearContent());
    writeBookingRowsBulk_(sh, 2, bookings);
  });
}


// Sort the Done tab newest-first (most recent finished tour on top). Done is an
// 8-column tab, so read/write exactly 8 — reading 9 would pad a ghost column.
function sortDoneSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(RNR.SHEETS.DONE);
  if (!sh || sh.getLastRow() < 3) return;

  // Done Tours is an 8-column tab — reading/writing 9 padded a ghost column.
  const range = sh.getRange(2, 1, sh.getLastRow() - 1, 8);
  const rows = range.getValues();
  rows.sort((a, b) => combineDateTime_(b[0], b[1]) - combineDateTime_(a[0], a[1]));
  range.setValues(rows);
}


/******************************************************
 * 15. PARSING ROUTER
 ******************************************************/

// Parse every message in a thread into booking objects, dispatching to the
// per-source parser. `mode` ('confirm' / 'modify' / 'any') tells each parser which
// email shapes to accept. The single entry point the rest of the file parses through.
function parseThread_(thread, source, mode) {
  const out = [];

  thread.getMessages().forEach(msg => {
    if (source === RNR.SOURCE.VIATOR) {
      const b = parseViatorMessage_(msg, mode);
      if (b) out.push(b);
    } else if (source === RNR.SOURCE.GURUWALK) {
      out.push(...parseGuruwalkMessage_(msg, mode));
    } else if (source === RNR.SOURCE.AIRBNB) {
      const b = parseAirbnbMessage_(msg, mode);
      if (b) out.push(b);
    } else if (source === RNR.SOURCE.GYG) {
      const b = parseGygMessage_(msg, mode);
      if (b) out.push(b);
    } else if (source === RNR.SOURCE.FREETOUR) {
      const b = parseFreetourMessage_(msg, mode);
      if (b) out.push(b);
    } else if (source === RNR.SOURCE.WEBSITE) {
      const b = parseWebsiteAlertMessage_(msg, mode);
      if (b) out.push(b);
    }
  });

  return out;
}


/******************************************************
 * 16. VIATOR PARSER
 ******************************************************/

// Parse one Viator email into a booking (or null if it doesn't match `mode`).
// Classifies the email as confirm / cancel / modify first, then pulls the booking
// reference (BR-…), lead traveller, participant mix, date, time, phone, language
// and net rate. Two Viator subtleties handled here: language comes from the Tour
// Grade, never the generic "Tour Language:" line; and the Sagrada-exterior product
// is tagged as its own source so the Ledger can pay its own rate.
function parseViatorMessage_(msg, mode) {
  const subject = msg.getSubject() || '';
  const text = subject + '\n' + getBestMessageText_(msg);

  const isCancel = /cancelled|canceled|cancellation|acknowledge this cancellation/i.test(text);
  const isModify = /amended|amendment|booking amended|has been amended|travell?er .* removed|travell?er .* added|passenger .* removed|passenger .* added/i.test(text);

  if (mode === 'confirm' && (isCancel || isModify)) return null;
  if (mode === 'cancel' && !isCancel) return null;
  if (mode === 'modify' && !isModify) return null;

  const bookingId = extractFirst_(text, [
    /Booking Reference:\s*#?(BR-\d+)/i,
    /Booking reference:\s*#?(BR-\d+)/i,
    /Booking ID:\s*#?(BR-\d+)/i,
    /#(BR-\d+)/i,
    /\b(BR-\d+)\b/i
  ]);

  const name = extractFirst_(text, [
    /Lead Traveler Name:\s*([^\n\r]+)/i,
    /Lead traveller name:\s*([^\n\r]+)/i,
    /Lead traveler name\s*([^\n\r]+)/i,
    /Lead traveller name\s*([^\n\r]+)/i,
    /Traveler Name:\s*([^\n\r]+)/i,
    /Traveller Name:\s*([^\n\r]+)/i
  ]);

  const vp = viatorParticipants_(text);
  const explicitGuests = vp.adults > 0 ? vp.adults : extractViatorGuestCount_(text);
  const guestDelta = extractViatorGuestDelta_(text);

  const dateText = extractFirst_(text, [
    /Travel Date:\s*([^\n\r]+)/i,
    /Tour Date:\s*([^\n\r]+)/i,
    /The following booking for[\s\S]{0,160}?on\s+([A-Za-z]{3},\s+[A-Za-z]{3}\s+\d{1,2},\s+\d{4})/i,
    /for\s+([A-Za-z]{3},\s+[A-Za-z]{3}\s+\d{1,2},\s+\d{4})\s+\(#/i
  ]);

  const rawTime = extractViatorTime_(text);
  const rawPhone = extractViatorPhone_(text);

  // LANGUAGE: the customer's chosen language is the TOUR GRADE (the product
  // variant they actually booked), e.g. "Tour Grade: Italian Tour 16:00" /
  // "Tour Grade Description: Italian-language tour". The separate "Tour Language:"
  // line is often a generic default ("English - Guide") even on a non-English
  // tour, so it must NEVER override the grade — that sent an Italian booking to
  // the English tour. Prefer the grade; fall back to "Tour Language:" only when
  // the grade names no language.
  const gradeText = extractFirst_(text, [
    /Tour Grade Description:\s*([^\n\r]+)/i,
    /Tour Grade:\s*([^\n\r]+)/i
  ]);
  const languageText = extractFirst_(text, [
    /Tour Language:\s*([^\n\r]+)/i,
    /Language:\s*([^\n\r]+)/i
  ]);
  const language = languageFromText_(gradeText) || normalizeLanguage_(languageText);

  const income = extractViatorNetRate_(text);
  const isPrivate = RNR.PRIVATE_TOUR_KEYWORDS.test(text);   // Viator private tours

  return normalizeBooking_({
    name,
    phone: cleanPhone_(rawPhone) || cleanPhone_(labeledPhoneFallback_(text)),   // fail-safe: a labelled phone anywhere
    guests: explicitGuests || 1,
    date: normalizeDate_(dateText),
    time: rawTime ? normalizeTime_(rawTime) : '',
    language: language,
    // Never default: uncertain only when the grade names no language AND the
    // "Tour Language:" line is stated but unknown (an empty line stays a safe default).
    languageUncertain: !languageFromText_(gradeText) && !languageRecognised_(languageText),
    // The Viator Sagrada-exterior product gets its own source so the Ledger pays
    // its own guide rate (Viator's net payout may differ from GYG's); it still
    // lands in the same date/time/language slot as everything else.
    source: viatorIsSfExt_(text) ? RNR.SOURCE.SF_EXT_VIATOR : RNR.SOURCE.VIATOR,
    income,
    bookingId,
    children: vp.children,
    infants: vp.infants,
    notes: composeNotes_(isPrivate, vp.children, vp.infants, viatorIsSfExt_(text) ? 'SF' : ''),
    isCancellation: isCancel,
    guestDelta,
    hasExplicitGuests: explicitGuests !== null,
    hasExplicitDate: Boolean(dateText),
    hasExplicitTime: Boolean(rawTime),
    hasExplicitIncome: Number(income || 0) > 0
  });
}


// Total traveller count from any of Viator's labelled count lines, or null when
// none is present (so the caller can fall back to the participant breakdown).
function extractViatorGuestCount_(text) {
  const s = String(text || '');
  const direct = extractFirst_(s, [
    /Travelers:\s*(\d+)/i,
    /Travellers:\s*(\d+)/i,
    /Passengers:\s*(\d+)/i,
    /Participants:\s*(\d+)/i,
    /Adults?:\s*(\d+)/i,
    /Number of Travelers:\s*(\d+)/i,
    /Number of Travellers:\s*(\d+)/i
  ]);
  return direct ? Number(direct) : null;
}


// Adults/children/infants from the Viator "Travelers:" line, e.g. "Travelers: 2
// Adults, 3 Children". A bare number ("Travelers: 4") is read as that many adults.
function viatorParticipants_(text) {
  const line = extractFirst_(text, [
    /Travelers?:\s*([^\n\r]+)/i,
    /Travellers?:\s*([^\n\r]+)/i,
    /Passengers?:\s*([^\n\r]+)/i
  ]);
  if (!line) return { adults: 0, children: 0, infants: 0 };
  const c = participantCounts_(line);
  if (!c.adults && !c.children && !c.infants) {
    const n = line.match(/(\d+)/);
    if (n) c.adults = Number(n[1]);
  }
  return c;
}


// Net traveller change from an amendment email: (count of "… added" phrases) minus
// (count of "… removed"). This is the delta the Viator modification handler adds to
// the original confirmation.
function extractViatorGuestDelta_(text) {
  const s = String(text || '');
  const removed = [...s.matchAll(/(?:travell?er|passenger|participant)[^.\n\r]*removed/gi)].length;
  const added = [...s.matchAll(/(?:travell?er|passenger|participant)[^.\n\r]*added/gi)].length;
  return added - removed;
}


// Pull the tour start time out of a Viator email. On an amendment the NEW time is
// on the "to" side of "changed from … to …", so those patterns come first — never
// keep the old "from" time. Falls through the tour-grade code, then the labelled
// Start/Departure/Time lines, and returns the first time-like match.
function extractViatorTime_(text) {
  const s = String(text || '');
  const candidates = [
    // AMENDMENT: the NEW time is on the "to" side of "changed from … to …".
    // Match it FIRST so an amendment never keeps the OLD time (the "from" side),
    // e.g. "Tour grade changed from English Tour 10:00 (TG4~10:00) to English
    // Tour 17:00 (TG4~17:00)" -> 17:00. These only match amendment bodies.
    /changed\s+from[\s\S]*?\bto\b[\s\S]*?TG\d+\s*~\s*(\d{1,2}:\d{2}\s*(?:AM|PM)?)/i,
    /changed\s+from[\s\S]*?\bto\b[\s\S]*?Tour\s+(\d{1,2}:\d{2}\s*(?:AM|PM)?)/i,
    /Tour Grade Code:\s*[A-Z0-9]+\s*~\s*(\d{1,2}:\d{2}\s*(?:AM|PM)?)/i,
    /TG\d+\s*~\s*(\d{1,2}:\d{2}\s*(?:AM|PM)?)/i,
    /Start Time:\s*(\d{1,2}:\d{2}\s*(?:AM|PM)?)/i,
    /Start time:\s*(\d{1,2}:\d{2}\s*(?:AM|PM)?)/i,
    /Departure Time:\s*(\d{1,2}:\d{2}\s*(?:AM|PM)?)/i,
    /Time:\s*(\d{1,2}:\d{2}\s*(?:AM|PM)?)/i
  ];
  for (const r of candidates) {
    const m = s.match(r);
    if (m && isTimeLike_(m[1])) return m[1].trim();
  }
  return '';
}


// True when x looks like a clock time (H:MM, optional AM/PM) — guards the matches
// above against grabbing a stray number.
function isTimeLike_(x) {
  return /^\d{1,2}:\d{2}\s*(AM|PM)?$/i.test(String(x || '').trim());
}


// Customer phone from any of Viator's labelled phone lines, with the trailing
// "Send the customer…" boilerplate and "(Alternate Phone)" tag stripped off.
function extractViatorPhone_(text) {
  const raw = extractFirst_(text, [
    /Phone:\s*([^\n\r]+)/i,
    /Phone\s*\(Alternate Phone\)\s*([^\n\r]+)/i,
    /Phone:\s*\(Alternate Phone\)\s*([^\n\r]+)/i,
    /Mobile:\s*([^\n\r]+)/i,
    /Telephone:\s*([^\n\r]+)/i
  ]);
  return String(raw || '')
    .replace(/Send the customer.*$/i, '')
    .replace(/\(Alternate Phone\)/i, '')
    .trim();
}


// Our net payout from a Viator booking — the money we actually receive. Reads the
// "Net Rate:" line and takes the LAST number on it (the line can show a per-person
// rate before the total), with a looser whole-text fallback. Returns 0 if absent.
function extractViatorNetRate_(text) {
  const lines = String(text || '').split(/\n/);
  for (const line of lines) {
    if (!/Net Rate/i.test(line)) continue;
    const afterLabel = line.replace(/^.*?Net Rate\s*:\s*/i, '');
    const matches = afterLabel.match(/[0-9]+(?:[.,][0-9]+)?/g);
    if (matches && matches.length) return parseMoney_(matches[matches.length - 1]);
  }
  const fallback = String(text || '').match(/Net Rate[\s\S]{0,80}?([0-9]+(?:[.,][0-9]+)?)/i);
  return fallback ? parseMoney_(fallback[1]) : 0;
}


/******************************************************
 * 17. GURUWALK PARSER
 ******************************************************/

// Last-resort phone: the first LABELLED phone value anywhere in the email, used
// only when a parser's primary (section-anchored) phone read comes back empty — a
// real number can sit in a shared header or under a localised label. Labelled lines
// only (Phone/Mobile/Telephone/Teléfono/Móvil/Cellulare/…), never a bare "+digits"
// scan, so it can't grab a support hotline from the footer.
function labeledPhoneFallback_(text) {
  return valueAfterLabel_(String(text || ''), [
    /^Phone\b/i, /^Mobile\b/i, /^Telephone\b/i, /^Cell(?:phone)?\b/i,
    /^Tel[eé]fono\b/i, /^M[oó]vil\b/i, /^Telefono\b/i, /^Cellulare\b/i, /^T[eé]l[eé]phone\b/i
  ]);
}

// Parse one Guruwalk email into bookings (array — a modification carries two).
// Classifies confirm/cancel/modify against `mode`, splits the email into per-code
// blocks, then tags each booking with the Guruwalk source and its free-tour income.
function parseGuruwalkMessage_(msg, mode) {
  const subject = msg.getSubject() || '';
  const text = subject + '\n' + getBestMessageText_(msg);

  const isCancel = /cancelled|canceled|cancellation|has cancelled a booking/i.test(text);
  const isModify = /modification|modified a booking|previous booking/i.test(text);

  if (mode === 'confirm' && (isCancel || isModify)) return [];
  if (mode === 'cancel' && !isCancel) return [];
  if (mode === 'modify' && !isModify) return [];

  const bookings = parseGuruwalkBlocks_(text);

  return uniqueBookings_(bookings.map(b => {
    b.source = RNR.SOURCE.GURUWALK;
    b.income = guruwalkIncome_(b.guests);
    b.isCancellation = isCancel;   // so cancellations are unambiguous downstream
    return normalizeBooking_(b);
  }));
}


// Split a Guruwalk email into one booking per "Booking code" and parse each.
// The format varies: a confirmation has one block; a modification has one shared
// Walker/Phone header plus two codes (new + previous) under "Details of the …"
// headers. Each code block is anchored to its own header so the two don't collapse
// into one, and the shared name/phone are read once and used as per-block fallbacks.
function parseGuruwalkBlocks_(text) {
  const s = String(text || '')
    .replace(/ /g, ' ')
    .replace(/\r/g, '\n')
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n');

  const out = [];
  // Split into one block per booking at each "Booking code" label. The COLON is
  // optional: confirmations render "Booking code: BAR123", cancellations render
  // "Booking code\n\nBAR123" — the parser must handle BOTH, or a cancellation
  // never removes its booking.
  const codeRe = /Booking code\s*:?/gi;
  const starts = []; let m;
  while ((m = codeRe.exec(s))) starts.push(m.index);
  const blocks = starts.length
    ? starts.map((start, i) => {
        // A modification email has ONE "Walker:" line but TWO booking codes, each
        // under its own "Details of the new/previous booking" header. Anchor each
        // block to that header so the new and previous codes don't both resolve to
        // the first code (which would leave the previous booking un-removed and
        // duplicate it). Confirmations/cancellations have no such header, so fall
        // back to the nearest Walker/Name.
        const header = s.lastIndexOf('Details of the', start);
        let from;
        if (header >= 0 && (i === 0 || header > starts[i - 1])) {
          from = header;
        } else {
          const w = Math.max(s.lastIndexOf('Walker', start), s.lastIndexOf('Name', start));
          from = w >= 0 ? w : start;
        }
        return s.slice(from, i + 1 < starts.length ? starts[i + 1] : s.length);
      })
    : [s];   // no "Booking code" label at all -> treat the whole email as one block

  // A modification email carries ONE "Walker:" line (above the new/previous
  // blocks), so a per-block name lookup misses it. Read it once from the whole
  // email and use it as the fallback for every block, or the previous-booking
  // block would be nameless -> dropped as invalid -> the old code never removed.
  const globalName = valueAfterLabel_(s, [/^Walker\b/i, /^Name\b/i, /^Traveler\b/i, /^Traveller\b/i]);
  // The Phone line ALSO sits in the shared header of a MODIFICATION email (above the
  // new/previous blocks), so a per-block read misses it and the phone was lost on
  // every Guruwalk modification. Read it globally and use it as the block fallback,
  // exactly like the name.
  const globalPhone = valueAfterLabel_(s, [/^Phone\b/i, /^Mobile\b/i, /^Telephone\b/i]);

  for (const block of blocks) {
    // valueAfterLabel_ reads a value whether it is on the same line ("X: v") or
    // the next line ("X\n\nv"), so every field survives both email formats.
    const idVal = valueAfterLabel_(block, [/^Booking code\b/i, /^Booking ID\b/i, /^Reservation ID\b/i]);
    const bookingId = (idVal.match(/[A-Z0-9-]{4,}/i) || block.match(/\b(BAR\d{5,})\b/i) || [])[0] || '';
    if (!bookingId) continue;

    const name = valueAfterLabel_(block, [/^Walker\b/i, /^Name\b/i, /^Traveler\b/i, /^Traveller\b/i]) || globalName;
    const rawPhone = valueAfterLabel_(block, [/^Phone\b/i, /^Mobile\b/i, /^Telephone\b/i]) || globalPhone;

    // Attendees can break the party down — "1 adult, 1 child" — so parse each
    // group, not just the first number (that dropped the children entirely).
    const attLine = valueAfterLabel_(block, [/^Attendees\b/i, /^People\b/i, /^Guests\b/i, /^Participants\b/i]);
    const gwAdultsM = attLine.match(/(\d+)\s*adults?/i);
    const gwChildM  = attLine.match(/(\d+)\s*(?:child(?:ren)?|kids?|ni[ñn]os?)/i);
    const gwInfM    = attLine.match(/(\d+)\s*(?:infants?|beb[eé]s?)/i);
    const gwChildren = gwChildM ? Number(gwChildM[1]) : 0;
    const gwInfants  = gwInfM ? Number(gwInfM[1]) : 0;
    let gwAdults = gwAdultsM ? Number(gwAdultsM[1]) : 0;
    if (!gwAdults) { const t = attLine.match(/(\d+)/); gwAdults = t ? Number(t[1]) : 0; }  // "Attendees: 3" / "Attendees\n1"
    const guestsText = attLine ? String(gwAdults || '') : '';

    const languageText = valueAfterLabel_(block, [/^Language\b/i]);
    // Confirmations label it "Date:"; cancellations "Date and time" and append
    // the time ("Tuesday, July 28, 2026, 11:00h"). Pull the time out first, then
    // strip it so the date actually parses (an unparsed date would make the whole
    // booking "invalid" and a cancellation would then be silently dropped).
    const dateRaw = valueAfterLabel_(block, [/^Date and time\b/i, /^Date\b/i, /^Tour date\b/i]);
    const timeText = (extractFirst_(block, [/Time\s*:?\s*(\d{1,2}:\d{2})/i, /Start time\s*:?\s*(\d{1,2}:\d{2})/i])
                      || extractFirst_(dateRaw, [/(\d{1,2}:\d{2})/]));
    const dateText = dateRaw.replace(/[,·]?\s*\d{1,2}:\d{2}\s*h?\.?\s*$/i, '').trim();

    out.push({
      bookingId,
      name: cleanText_(name),
      phone: cleanPhone_(rawPhone),
      guests: (gwAdults || (guestsText ? Number(guestsText) : 0)) || 1,   // ADULTS (paying)
      children: gwChildren,
      infants: gwInfants,
      date: normalizeDate_(dateText),
      time: normalizeTime_(timeText || RNR.DEFAULT_TIME),
      language: normalizeLanguage_(languageText),
      languageUncertain: !languageRecognised_(languageText),
      notes: composeNotes_(false, gwChildren, gwInfants, ''),
      hasExplicitGuests: Boolean(guestsText),
      hasExplicitDate: Boolean(dateText),
      hasExplicitTime: Boolean(timeText),
      hasExplicitIncome: true
    });
  }

  return out;
}


/******************************************************
 * 18. AIRBNB PARSER
 ******************************************************/

// Parse one Airbnb email into a booking (or null if it doesn't match `mode`).
// Airbnb is the awkward source: a cancellation carries no confirmation code, so it
// must still be matchable by name + date + time, and the date on a cancellation has
// no year (normalizeAirbnbDate_ supplies it from the email date). Airbnb never gives
// a phone, so matching leans on date+time+name. English-only, so the language is fixed.
function parseAirbnbMessage_(msg, mode) {
  const subject = msg.getSubject() || '';
  const text = subject + '\n' + getBestMessageText_(msg);

  // Airbnb confirmations contain a "Cancellations" policy section; don't misread it.
  const isCancel =
    /cancelled your experience/i.test(subject) ||
    /canceled your experience/i.test(subject) ||
    // Guest-initiated cancellations read "<Name> canceled their reservation"
    // (subject AND body) with a "Canceled reservation" heading — the word order
    // is reversed from "reservation canceled", so it needs its own patterns or
    // the whole cancellation is missed and the booking never leaves the list.
    /cancell?ed (?:their|the) reservation/i.test(text) ||
    /cancell?ed reservation/i.test(text) ||
    /reservation (was )?cancelled/i.test(text) ||
    /reservation (was )?canceled/i.test(text) ||
    /guest (has )?cancelled/i.test(text) ||
    /guest (has )?canceled/i.test(text);

  const isConfirm =
    /booked your experience/i.test(subject) ||
    /booked your experience/i.test(text) ||
    /Confirmed:/i.test(subject);

  if (mode === 'confirm' && (!isConfirm || isCancel)) return null;
  if (mode === 'cancel' && !isCancel) return null;

  const bookingId = extractFirst_(text, [
    /Confirmation code\s*[:\n\r ]+\s*([A-Z0-9]{6,})/i,
    /\bConfirmation code\b[\s\S]{0,120}?\b([A-Z0-9]{6,})\b/i
  ]);

  const name = extractFirst_(text, [
    /Confirmed:\s*([A-Za-zÀ-ÿ' -]+?)\s+booked your experience/i,
    /Fwd:\s*Confirmed:\s*([A-Za-zÀ-ÿ' -]+?)\s+booked your experience/i,
    /^([A-Za-zÀ-ÿ' -]+?)\s+booked your experience/im,
    // Cancellation: "<Name> canceled their reservation". Needed so a cancellation
    // (which carries NO confirmation code) can still be matched to its booking by
    // name + date + time.
    /([A-Za-zÀ-ÿ' -]+?)\s+cancell?ed (?:their|the) reservation/i,
    /\n([A-Za-zÀ-ÿ' -]+)\n\s*Identity verified/i
  ]);

  const guestsText = extractFirst_(text, [
    /Guests\s*\n\s*(\d+)\s+adults?/i,
    /Guests\s+(\d+)\s+adults?/i,
    /Guests\s*\n\s*(\d+)\s+guests?/i,
    /Guests\s+(\d+)\s+guests?/i,
    /(\d+)\s+adults?/i,
    /·\s*(\d+)\s+guests?/i,                             // cancellation: "… 11:00 AM · 2 guests"
    /(\d+)\s+guests?/i
  ]);

  const dateText = extractFirst_(text, [
    /Date and time[\s\S]{0,220}?([A-Za-z]{3},\s+[A-Za-z]+\s+\d{1,2},\s+\d{4})/i,
    /Date and time[\s\S]{0,220}?([A-Za-z]+\s+\d{1,2},\s+\d{4})/i,
    /booked your experience for\s+([A-Za-z]+\s+\d{1,2})/i,
    // Cancellation body: "Friday, August 28  11:00 AM · 2 guests" (no year, no
    // "Date and time" label). The full weekday name ("Friday", not "Fri") anchors
    // it to the TOUR line, never the forwarded "Date: Fri, Aug 21" header. Date
    // and time are read independently — HTML→text can split them onto separate
    // lines — so no adjacency is required. normalizeAirbnbDate_ fills the year.
    /[A-Za-z]+day,?\s+([A-Za-z]+\s+\d{1,2})\b/i
  ]);

  const timeText = extractFirst_(text, [
    /Date and time[\s\S]{0,260}?(\d{1,2}:\d{2}\s*(?:AM|PM))/i,
    /(\d{1,2}:\d{2}\s*(?:AM|PM))\s*[–-]\s*\d{1,2}:\d{2}/i,
    // Cancellation: the tour time near the weekday-date line. Anchored on the full
    // weekday so it takes "11:00 AM" from "Friday, August 28 … 11:00 AM" and never
    // the forwarded email header's "Fri, Aug 21 … 11:27 AM". Tolerates a line break.
    /[A-Za-z]+day,?\s+[A-Za-z]+\s+\d{1,2}[\s\S]{0,25}?(\d{1,2}:\d{2}\s*(?:AM|PM))/i
  ]);

  const incomeText = extractFirst_(text, [
    /Total\s*\(EUR\)\s*€\s*([0-9]+(?:[.,][0-9]+)?)/i,
    /Total\s*\(EUR\)[\s\S]{0,60}?([0-9]+(?:[.,][0-9]+)?)/i,
    /Total\s*€\s*([0-9]+(?:[.,][0-9]+)?)/i
  ]);

  // msg.getDate() can throw a transient "Could not locate target object" when the
  // Gmail object goes stale mid-run (seen once on an Airbnb cancellation re-read).
  // It only supplies the YEAR for a month/day Airbnb date, so fall back to now —
  // never let one stale message abort the whole parse pass.
  let msgDate; try { msgDate = msg.getDate(); } catch (e) { msgDate = new Date(); }
  const date = normalizeAirbnbDate_(dateText, msgDate);
  const kidsM = text.match(/(\d+)\s+child(?:ren)?/i);
  const infM = text.match(/(\d+)\s+infants?/i);
  const abChildren = kidsM ? Number(kidsM[1]) : 0;
  const abInfants = infM ? Number(infM[1]) : 0;

  return normalizeBooking_({
    name,
    phone: '',
    guests: guestsText ? Number(guestsText) : 1,   // "N adults" pattern = adults only
    children: abChildren,
    infants: abInfants,
    date,
    time: normalizeTime_(timeText),
    language: RNR.LANGUAGE.ENGLISH,
    source: RNR.SOURCE.AIRBNB,
    income: parseMoney_(incomeText),
    bookingId,
    notes: composeNotes_(false, abChildren, abInfants, ''),   // no 'Airbnb' tag — the Source column already says Airbnb
    isCancellation: isCancel,
    hasExplicitGuests: Boolean(guestsText),
    hasExplicitDate: Boolean(date),
    hasExplicitTime: Boolean(timeText),
    hasExplicitIncome: Boolean(incomeText)
  });
}


// Normalise an Airbnb date, supplying the year a cancellation omits. A year-less
// "Month Day" takes its year from the email date (and rolls to next year if that
// would land in the past) — otherwise normalizeDate_ would default it to 2001 and
// the cancellation would never match the real booking. A dated string parses normally.
function normalizeAirbnbDate_(dateText, fallbackMsgDate) {
  const s = cleanText_(dateText);

  // A YEAR-LESS "Month Day" (e.g. "August 28" from a cancellation) MUST take its
  // year from the email date. This case is handled FIRST: normalizeDate_ would
  // otherwise parse "August 28" with JavaScript's default year (2001), and the
  // cancellation's 2001-dateKey would never match the booking's real-year one, so
  // the cancelled tour would never be removed from the list.
  const m = s.match(/^([A-Za-z]+)\s+(\d{1,2})$/);
  if (m) {
    const base = fallbackMsgDate instanceof Date ? fallbackMsgDate : new Date();
    let d = new Date(`${m[1]} ${m[2]}, ${base.getFullYear()}`);
    if (!isNaN(d)) {
      // A tour is on/after the booking email; if a year-less date lands before
      // it, it belongs to next year (year-boundary safety) — never behind it.
      if (stripTime_(d) < stripTime_(base)) d = new Date(`${m[1]} ${m[2]}, ${base.getFullYear() + 1}`);
      if (!isNaN(d)) return stripTime_(d);
    }
  }
  return normalizeDate_(s) || null;   // strings that already carry a year
}


/******************************************************
 * 19. GETYOURGUIDE PARSER
 *
 * Booking id: the GYG reference (GYG........) is used as the stable id, with
 * the short "S######" number as fallback.
 * Income: GYG is a PAID channel, so we read the supplier payout / net amount.
 ******************************************************/

// Parse one GetYourGuide email into a booking (or null if it doesn't match `mode`).
// GYG is multilingual and multi-product: classification keys off the subject (the
// body contains stray words like "cancelada" even in a reschedule), the tour date
// is the labelled "Fecha"/"Date" (not the booking date), and the source tag picks
// the most specific product — Sagrada-exterior, the 3-in-1 listing, or the account.
function parseGygMessage_(msg, mode) {
  const subject = msg.getSubject() || '';
  const text = subject + '\n' + getBestMessageText_(msg);

  // Classification: the SUBJECT is authoritative — Gmail filters route on it,
  // and GYG bodies contain harmless words like "actualizaciones" (footer) that
  // would misclassify a confirmation as a modification. Body keywords are only
  // a fallback for unknown subjects. A rebooking/modification still wins over
  // a cancellation ("reprogramada" emails contain the word "cancelada").
  let isModify, isCancel;
  if (/cancelad|cancelaci[oó]n|cancelled|canceled|anulad/i.test(subject)) {
    isModify = false; isCancel = true;
  } else if (/booking detail change|cambio en los datos|reprogramad|rebooked/i.test(subject)) {
    isModify = true; isCancel = false;
  } else if (/nueva reserva recibida|new booking received|^\s*(?:re:\s*|fwd?:\s*)?booking\s*-/i.test(subject)) {
    isModify = false; isCancel = false;
  } else {
    isModify = /reprogramad|ha vuelto a reservar|se ha modificado|modificad|amend|updated booking|rebooked|actualizad/i.test(text);
    isCancel = !isModify &&
      /cancel(?:led|ed|lation)?|cancelad|cancelaci[oó]n|anulad|reserva anulada/i.test(text);
  }

  if (mode === 'confirm' && (isCancel || isModify)) return null;
  if (mode === 'cancel' && !isCancel) return null;
  if (mode === 'modify' && !isModify) return null;

  const f = gygFields_(text);

  // The TOUR date is the one labelled "Fecha" / "Date" (NOT "Fecha de la
  // reserva" = when the booking was made). A GYG email contains several dates;
  // taking the first one in the text could pick an earlier date and make an
  // upcoming tour look already completed — so it gets Processed but never lands
  // on the list. Prefer the labelled tour date; fall back to the first token.
  const labeledDate = valueAfterLabel_(text, [/^Fecha\b(?!\s+de\b)/i, /^Date\b(?!\s+of\b)/i, /^Tour date\b/i]);
  const dateTok = gygDateTokens_(labeledDate)[0] || f.dateTokens[0] ||
                  valueAfterLabel_(text, [/^Fecha\b/i, /^Date\b/i]);
  // Read the time from the token first, but fall back to the WHOLE labelled Date
  // line: the token can be truncated by a template change (the Sept-2026 comma),
  // whereas the line always carries the time. This keeps the time even if the
  // date-token regex ever misses it again.
  const time = extractGygTime_(dateTok) || extractGygTime_(labeledDate);
  const income = gygNetIncome_(f.price);
  const pp = f.participants || { adults: f.guests || 1, children: 0, infants: 0 };

  return normalizeBooking_({
    name: f.name,
    phone: cleanPhone_(f.phone) || cleanPhone_(labeledPhoneFallback_(text)),   // fail-safe: a labelled phone anywhere
    guests: pp.adults || 1,               // ADULTS only; children live in Notes
    children: pp.children,
    infants: pp.infants,
    date: normalizeDate_(dateTok),
    time,
    language: f.langRaw ? normalizeLanguage_(f.langRaw) : RNR.LANGUAGE.ENGLISH,
    languageUncertain: !languageRecognised_(f.langRaw),   // flag if it didn't match a language we run
    // Source tag, most specific product first:
    //  • Sagrada exterior product   -> SF_EXT ('GYG-SF'), its own guide rate.
    //  • Barcelona 3-in-1 Tour       -> GYG2 ('GYG'), so management tells it apart
    //    from the Ultimate Tour on the sheet/ledger. Same paid model + rate, and it
    //    still lands in the SAME date/time/language tab, so it MERGES into the same
    //    tour card as the Ultimate bookings (the portal groups by slot, not source).
    //  • otherwise the account tag (GetYourGuide, or GYG for the 2nd account).
    source: gygIsSfExt_(text) ? RNR.SOURCE.SF_EXT
          : gygIs3in1_(text) ? RNR.SOURCE.GYG2
          : gygSourceFor_(msg),
    income,
    // Tag the Sagrada-exterior product with a visible "SF" in Notes so the
    // BookingSheet shows the tour name at a glance (the full 3h tour is left
    // implicit). Source ('GYG-SF') already carries it too, for cross-reference.
    notes: composeNotes_(f.isPrivate, pp.children, pp.infants, gygIsSfExt_(text) ? 'SF' : ''),
    isCancellation: isCancel,
    hasExplicitGuests: Boolean(pp.adults || f.guests),
    hasExplicitDate: Boolean(dateTok),
    hasExplicitTime: Boolean(time),
    hasExplicitIncome: income > 0,
    bookingId: f.bookingId
  });
}

// Is this GetYourGuide email the Sagrada-exterior product (the prepaid first-hour
// tour)? Detected by its distinctive title fragment — "… Exterior Unlocked" or
// "Sagrada Família Exterior" — so its bookings can be tagged SF_EXT and paid at
// their own guide rate while still landing in the normal date/time/language tab.
// Our 3h product is the "Ultimate Tour", so never key off "Ultimate"/"Unlocked"
// alone: only the EXTERIOR option is SF.
function gygIsSfExt_(text) {
  const s = String(text || '');
  return /exterior\s+unlocked|sagrad[ae]?\s+fam[ií]l\w*\s+exterior/i.test(s);
}

// Is this GetYourGuide email our SECOND listing, the "Barcelona 3-in-1 Tour"? It is
// the SAME physical walking tour as the Ultimate Tour, just a separate GYG listing,
// so its bookings are tagged source GYG2 to tell them apart on the sheet/ledger
// while still merging into the same tour card. Detected by the "3-in-1" fragment,
// which the Ultimate title never carries.
function gygIs3in1_(text) {
  const s = String(text || '');
  return /3\s*-?\s*in\s*-?\s*1/i.test(s);
}

// Is this Viator email the Sagrada-exterior product? Matches on the product-name
// concept ("Ultimate Exterior" / "Sagrada … exterior"). If a dedicated Viator
// listing is ever created, pin this to its real Product Code.
function viatorIsSfExt_(text) {
  const s = String(text || '');
  return /ultimate\s+exterior|sagrad[ae]?\s+fam[ií]lia[^\n]*exterior/i.test(s);
}

// Which of our two GetYourGuide accounts a message belongs to. Our second account
// (RNR.GYG_SECOND_EMAIL) forwards its emails here keeping the original recipient,
// so a message addressed to it is tagged GYG2, otherwise the main GYG. Falls back
// to GYG if the recipient can't be read.
function gygSourceFor_(msg) {
  try {
    if (!RNR.GYG_SECOND_EMAIL || !msg) return RNR.SOURCE.GYG;
    const to = (String((msg.getTo && msg.getTo()) || '') + ' ' +
                String((msg.getCc && msg.getCc()) || '')).toLowerCase();
    return to.indexOf(RNR.GYG_SECOND_EMAIL.toLowerCase()) !== -1 ? RNR.SOURCE.GYG2 : RNR.SOURCE.GYG;
  } catch (e) { return RNR.SOURCE.GYG; }
}

// Which of our two Freetour.com accounts a booking came through. The second account
// forwards its emails into this mailbox, so its address can appear in the From/To/Cc
// OR in the forwarded "To:" header inside the body — all four are checked so both a
// manual and an auto-forward are caught. Defaults to the main account when absent.
function freetourSourceFor_(msg) {
  try {
    if (!RNR.FREETOUR_SECOND_EMAIL || !msg) return RNR.SOURCE.FREETOUR;
    const marker = RNR.FREETOUR_SECOND_EMAIL.toLowerCase();
    const hay = [
      (msg.getFrom && msg.getFrom()) || '',
      (msg.getTo && msg.getTo()) || '',
      (msg.getCc && msg.getCc()) || '',
      getBestMessageText_(msg) || ''
    ].join(' ').toLowerCase();
    return hay.indexOf(marker) !== -1 ? RNR.SOURCE.FREETOUR2 : RNR.SOURCE.FREETOUR;
  } catch (e) { return RNR.SOURCE.FREETOUR; }
}


// Find a GYG booking (with a real name) by id inside a given label's threads, using
// a bounded targeted search so the whole Done label is never scanned. Used to
// recover a rescheduled booking whose confirmation was already archived to Done.
function findGygBookingInLabelById_(labelName, bookingId) {
  const id = normalizeId_(bookingId);
  if (!id) return null;

  // Targeted search (bounded): never scan the whole Done label.
  let threads = [];
  try {
    threads = GmailApp.search(searchTokenForLabel_(labelName) + ' "' + id + '"', 0, 3) || [];
  } catch (e) { return null; }

  for (const thread of threads) {
    try {
      const bookings = parseThread_(thread, RNR.SOURCE.GYG, 'any');
      for (const b of bookings) {
        if (normalizeId_(b.bookingId) === id && b.name) return normalizeBooking_(b);
      }
    } catch (e) { /* skip bad thread */ }
  }
  return null;
}


// Debug helper: run from the editor to find which Gmail label a booking id lives
// under. Edit the id below, run, then read the Execution log — if nothing prints,
// the id is under no label and the Gmail filter needs fixing.
function debugWhereIsBooking() {
  const id = 'GYG996ZWGNXL';   // <-- change to the booking id you're chasing

  const labels = Object.values(RNR.LABELS);
  labels.forEach(labelName => {
    const label = GmailApp.getUserLabelByName(labelName);
    if (!label) return;
    label.getThreads(0, RNR.MAX_THREADS_AUDIT).forEach(thread => {
      const subj = thread.getFirstMessageSubject() || '';
      if (subj.indexOf(id) !== -1 ||
          thread.getMessages().some(m => getBestMessageText_(m).indexOf(id) !== -1)) {
        console.log('FOUND under label: ' + labelName + '  | subject: ' + subj +
                    '  | unread: ' + thread.isUnread());
      }
    });
  });
  console.log('If nothing printed, that id is under NO Publishing label -> fix the Gmail filter.');
}


// GYG booking reference, tolerant to a code-format change. First by SHAPE (the
// GYG… code), then whatever the "Reference number" label points at (so even a new
// code prefix still resolves), and only as a last resort the shared S-order number
// — which is NOT unique per booking, so it is used solely to avoid an empty id.
function gygBookingId_(text) {
  const byShape = extractFirst_(text, [/\b(GYG[A-Z0-9]{5,})\b/i]);
  if (byShape) return byShape;
  const labeled = valueAfterLabel_(text, [
    /^N[uú]mero de referencia\b/i, /^Reference number\b/i, /^Booking reference\b/i,
    /^Referenznummer\b/i, /^Numero di riferimento\b/i, /^Num[eé]ro de r[eé]f[eé]rence\b/i,
    /^Referencia\b/i, /^Reference\b/i
  ]);
  const fromLabel = extractFirst_(labeled, [/\b([A-Z]{2,}[A-Z0-9]{3,})\b/, /\b([A-Z0-9][A-Z0-9-]{4,})\b/i]);
  if (fromLabel) return fromLabel;
  return extractFirst_(text, [/\b(S\d{5,})\b/i]);
}

// Extract every GYG field from the (subject + body) text in one place, so the
// confirmation parser and the modification handler read bookings the same way.
function gygFields_(text) {
  return {
    bookingId: gygBookingId_(text),
    name: cleanPersonName_(valueAfterLabel_(text, [
      // "Main customer" across the languages GYG may send in, plus safe generic
      // variants. Order matters only for readability — valueAfterLabel_ takes the
      // first that matches. A relabel in one language still resolves via another.
      /^Cliente principal\b/i, /^Cliente principale\b/i, /^Client principal\b/i,
      /^Lead customer\b/i, /^Main customer\b/i, /^Primary customer\b/i,
      /^Hauptkunde\b/i, /^Hauptbucher\b/i, /^Hauptbucher:in\b/i,
      /^Nombre del cliente\b/i, /^Customer name\b/i, /^Name des Kunden\b/i,
      /^Nome del cliente\b/i, /^Nom du client\b/i
    ])),
    phone: extractFirst_(text, [
      /Tel[eé]fono:\s*([+\d][+\d\s().-]*)/i,
      /Phone(?:\s*number)?:\s*([+\d][+\d\s().-]*)/i,
      /M[oó]vil:\s*([+\d][+\d\s().-]*)/i
    ]),
    dateTokens: gygDateTokens_(text),
    guests: gygGuests_(text),          // legacy total (fallback)
    participants: gygParticipants_(text),
    isPrivate: RNR.PRIVATE_TOUR_KEYWORDS.test(text),
    langRaw: gygLanguageRaw_(text),
    price: gygPrice_(text)
  };
}


// Keep only the human name from a value an OTA gave us. Some templates render an
// email address and/or field labels on the SAME line as the name (e.g. GYG
// anonymises the customer as customer-xxxx@reply.getyourguide.com, followed by
// "Teléfono:" / "Idioma:"). Everything from the email or a trailing field label
// onward is dropped; a clean name is returned unchanged. Applied centrally in
// normalizeBooking_, so every source is protected against this contamination.
function cleanPersonName_(raw) {
  let s = String(raw || '').replace(/\s+/g, ' ').trim();
  s = s.replace(/\s*\S*@\S+.*$/i, '');                               // email + anything after it
  s = s.replace(/\s*(?:Tel[eé]fono|Phone|M[oó]vil|Idioma|Language|Lengua)\s*:.*$/i, ''); // trailing labels
  return s.replace(/[\s,;:_-]+$/, '').trim();
}


// All date tokens in order of appearance. Confirmations use an English date
// ("July 14, 2026 11:00 AM"); modifications use a Spanish one ("14 de julio de 2026
// a las 17:00") and list both the new and the old date.
function gygDateTokens_(text) {
  const s = String(text || '');
  // The separators are kept optional on purpose so a minor template tweak can't drop
  // the time: the day/year separator may be ", " or a bare space, and the time may
  // follow the year after a space OR a comma — so "September 10, 2026 5:00 PM",
  // "September 10, 2026, 5:00 PM" and "September 10 2026 5:00 PM" all match. If the
  // token ever lost its time the booking would have none, isValidBooking_ would
  // reject it, and a fast run would silently skip it.
  const re = /([A-Z][a-z]+ \d{1,2},?\s+\d{4}(?:,?\s*\d{1,2}:\d{2}\s*(?:AM|PM))?)|(\d{1,2}\s+de\s+[a-zà-ÿ]+\s+de\s+\d{4}(?:\s+a\s+las\s+\d{1,2}:\d{2})?)/gi;
  const out = [];
  let m;
  while ((m = re.exec(s))) out.push((m[1] || m[2]).trim());
  return out;
}


// Time from a GYG date token, in any of its three shapes: "11:00 AM", "a las 17:00"
// (24h), or a bare "17:00".
function extractGygTime_(token) {
  const s = String(token || '');
  let m = s.match(/(\d{1,2}:\d{2})\s*(AM|PM)/i);
  if (m) return normalizeTime_(m[1] + ' ' + m[2].toUpperCase());
  m = s.match(/a\s+las\s+(\d{1,2}:\d{2})/i);
  if (m) return normalizeTime_(m[1]);
  m = s.match(/(\d{1,2}:\d{2})/);
  if (m) return normalizeTime_(m[1]);
  return '';
}


// Total guest count for a GYG email. A private tour shows "1 x Group up to 10
// (6 Personas)" -> take the "(N Personas)" figure; otherwise sum every "N x" ticket
// line under the participants label.
function gygGuests_(text) {
  // "Group up to 10 ( 2 Personas)" — GYG wraps the count in <strong>, which
  // htmlToText turns into a space after "(", so allow whitespace inside the parens.
  const priv = String(text || '').match(/\([\s*_]*(\d+)[\s*_]*(?:personas?|personen|people|guests?|pax)[\s*_]*\)/i);
  if (priv) return Number(priv[1]);

  const val = valueAfterLabel_(text, [
    /^N[uú]mero de participantes\b/i,
    /^Participantes\b/i,
    /^Participants?\b/i,
    /^Number of participants\b/i
  ]);
  const xs = [...String(val).matchAll(/(\d+)\s*x\b/gi)];
  if (xs.length) return xs.reduce((sum, mm) => sum + Number(mm[1]), 0);

  const g = extractFirst_(val, [/(\d+)/]);
  return g ? Number(g) : 1;
}


// Adults/children/infants for a GYG email. The participants block is a label line
// followed by one line per ticket type ("3 x Adults (Edad 14 - 99)", "1 x Child …").
// A private tour shows "1 x Group up to 10 (5 Personas)" -> 5 adults, children
// unknown (GYG doesn't break a private group down). Falls back to the total guest
// count, and never returns a 0-adult tour.
function gygParticipants_(text) {
  const s = String(text || '');

  // Private tour, "Group up to" product: GYG writes
  //   "Number of participants  1 x Group up to 7 (3 Persons)"
  // where "7" is the option's MAX capacity and "(3 Persons)" is the REAL party size —
  // the head-count management needs (e.g. how many metro tickets to buy). Read the
  // parenthetical count right after "Group up to N (", language-agnostic (any word inside
  // the parens), so "(3 Persons)"/"(3 Personas)" both give 3. (Was showing 1: the old
  // parenthetical regex below knew "personas/people/pax" but not English "Persons", so it
  // missed, and the per-line fallback then read the leading "1 x".)
  const grp = s.match(/group up to\s+\d+\s*\(\s*(\d+)\s*[^)\d]*\)/i);
  if (grp) return { adults: Number(grp[1]), children: 0, infants: 0 };

  // Private (other phrasings): a bare "(N <person-word>)" figure is the whole group. The
  // word may be in any of the languages we run, so match them all (incl. English person/s).
  const priv = s.match(/\([\s*_]*(\d+)[\s*_]*(?:persons?|personas?|personnes?|persone|personen|pessoas?|people|gente|guests?|pax)[\s*_]*\)/i);
  if (priv) return { adults: Number(priv[1]), children: 0, infants: 0 };

  // Window of lines after the participants label (label + up to 5 lines).
  const lines = s.split('\n').map(l => l.trim());
  let win = '';
  for (let i = 0; i < lines.length; i++) {
    if (/^(N[uú]mero de participantes|Participantes|Participants?|Number of participants)\b/i.test(lines[i])) {
      win = lines.slice(i, i + 6).join('\n');
      break;
    }
  }

  const c = participantCounts_(win || s);
  if (!c.adults && !c.children && !c.infants) {
    const total = gygGuests_(s);
    return { adults: total || 1, children: 0, infants: 0 };
  }
  if (!c.adults) c.adults = 1;   // never write a 0-guest tour row
  return c;
}


// Tour language: prefer the "Idioma del tour" line (confirmations) and fall back to
// plain "Idioma" (modifications), so the customer's own contact-language line is
// never mistaken for the tour language when a tour-language line exists.
function gygLanguageRaw_(text) {
  const tour = valueAfterLabel_(text, [/^Idioma del tour\b/i, /^Tour language\b/i, /^Language of the tour\b/i]);
  if (tour) return tour;
  return valueAfterLabel_(text, [/^Idioma\b/i, /^Language\b/i]);
}


// The price shown in a GYG email ("24,00 €", "Precio abonado 36,00 €"): a €-amount
// if one is present, else the value after a Precio/Price label.
function gygPrice_(text) {
  const m = String(text || '').match(/([0-9]+[.,][0-9]{2})\s*€/);
  if (m) return parseMoney_(m[1]);
  const v = valueAfterLabel_(text, [/^Precio abonado\b/i, /^Precio\b/i, /^Price\b/i]);
  return parseMoney_(extractFirst_(v, [/([0-9]+[.,]?[0-9]*)/]));
}


// The income we keep from a GYG price after their commission:
// income = price * (1 - GYG_COMMISSION).
function gygNetIncome_(price) {
  const p = Number(price || 0);
  if (!p) return 0;
  return Math.round(p * (1 - Number(RNR.GYG_COMMISSION || 0)) * 100) / 100;
}


// Table-layout helper: find a label line and return its value. GYG / Free Tour
// render each field as two table cells, so after htmlToText_ the value usually sits
// on the line AFTER the label (also handles inline "Label: value"). A "Nuevo/New"
// change badge is skipped so a modification reads the real value beneath it.
function valueAfterLabel_(text, labelRegexes) {
  const lines = String(text || '').split('\n').map(l => l.trim());
  for (let i = 0; i < lines.length; i++) {
    for (const lab of labelRegexes) {
      if (!lab.test(lines[i])) continue;
      const sameLine = lines[i].replace(lab, '').replace(/^[:\s\-–]+/, '').trim();
      // A "Fecha Nuevo" / "Date New" change badge is NOT the value — skip it and
      // read the real value from the following line (GYG modification emails).
      if (sameLine && !/^(nuevo|nueva|new|updated|actualizad[oa])$/i.test(sameLine)) return sameLine;
      for (let j = i + 1; j <= i + 4 && j < lines.length; j++) {
        if (lines[j]) return lines[j];
      }
    }
  }
  return '';
}


/******************************************************
 * 20. FREE TOUR PARSER
 *
 * Free Tour is treated as a FREE channel (tips-based). If no booking
 * reference is present, a stable id is generated so re-runs dedupe.
 ******************************************************/

// Parse one Freetour.com email into a booking (or null if it doesn't match `mode`).
// Freetour is the hardest source: it sends in the guest's own language (EN/ES/DE/
// FR/IT/PT) and its HTML often collapses every field onto one line. So type is read
// from the subject only, and every value is pulled by language-independent PATTERN
// — Freetour always renders the date in English and the id as digits-digits-digits,
// the name is bounded at the next known label, and guests come from the number
// before a "person" word in any language.
function parseFreetourMessage_(msg, mode) {
  const subject = msg.getSubject() || '';
  const text = subject + '\n' + getBestMessageText_(msg);

  // TYPE (confirm / cancel / modify) is read from the SUBJECT LINE ONLY, never
  // the body: a Freetour confirmation's body boilerplate literally mentions
  // cancellation in some languages (German: "…über die Stornierung zu
  // informieren…"), which would falsely flag a confirmation as a cancellation and
  // drop the booking. Keywords cover EN/ES/DE/FR/IT/PT.
  const isCancel = /cancel\w*|cancelaci[oó]n|cancelad\w*|anul\w*|storn\w*|abgesagt|annul\w*|annullat\w*|cancellat\w*|cancelamento/i.test(subject);
  const isModify = /modif\w*|modificaci[oó]n|\bcambio\b|updated|reprogramad\w*|reschedul\w*|ge[aä]ndert|[aä]nderung|umgebucht|aktualisiert|modificat\w*/i.test(subject);

  if (mode === 'confirm' && (isCancel || isModify)) return null;
  if (mode === 'cancel' && !isCancel) return null;
  if (mode === 'modify' && !isModify) return null;

  // Freetour.com sends the SAME booking in the guest's language (EN/ES/DE/FR/IT…)
  // and its HTML often collapses every field onto ONE line, e.g.
  //   "Datum der Tour: 3:30 PM, Tuesday, 22 September 2026 Sprache: Deutsch
  //    Erwachsene: 2 Personen Buchungsname: Caroline Schöne E-Mail-Adresse …".
  // So extract the language-INDEPENDENT values by PATTERN (Freetour always renders
  // the date in English and the id as 112713-2026…-781), read guests from the
  // number before a "person" word in any language, take the tour language as the
  // single word after a Language label, and bound the NAME at the next known label
  // so a run-together line cannot swallow the e-mail/phone that follow it.
  const FT_MONTHS = 'January|February|March|April|May|June|July|August|September|October|November|December';
  // Labels (any language) that can appear AFTER the guest name — the name stops here.
  const FT_NEXT = 'E-?\\s?Mail|Email|Correo|Courriel|Telefon\\w*|Tel[eé]fono|T[eé]l[eé]phone|Telefone|Phone|Buchungs-?\\w+|Booking\\s*\\w+|Referencia|N[uú]mero|Num[eé]ro|Numero|Reference|Localizador|Sprache|Idioma|Language|Langue|Lingua|Erwachsene|Adult\\w*|Adulto?s?|Adultes|Adulti|Kinder|Ni[ñn]os?|Child\\w*|Enfants?|Bambini';

  // Booking id: the Freetour reference (digits-digits-digits) is language-neutral.
  let bookingId = extractFirst_(text, [
    /\b(\d{4,8}-\d{10,18}-\d{2,6})\b/,
    /Booking\s*(?:code|reference|ID|number)\s*[:#-]?\s*([A-Z0-9-]{6,})/i,
    /Buchungs-?(?:nummer|ID)\s*[:#-]?\s*([A-Z0-9-]{6,})/i,
    /Referencia\s*(?:de\s*Reserva)?\s*[:#-]?\s*([A-Z0-9-]{6,})/i,
    /Reference\s*[:#-]?\s*([A-Z0-9-]{6,})/i
  ]);

  // Name: multilingual label, captured up to the next known label OR line end.
  const name = extractFirst_(text, [
    // Italian uses "Nome prenotazione:" (short) — FreeTour does NOT send the long
    // "Nome della prenotazione:" the old pattern expected, so Italian names never
    // parsed and the whole booking was dropped as invalid (name is required).
    new RegExp('(?:Buchungsname|Booking\\s*name|Reserva a nombre|Nome(?:\\s+della)?\\s+prenotazione|Nome da reserva|Nom de la r[ée]servation|R[ée]servation au nom de)\\s*:\\s*([^\\n\\r:]+?)\\s+(?:' + FT_NEXT + ')\\b', 'i'),
    new RegExp('(?:Buchungsname|Booking\\s*name|Reserva a nombre|Nom|Nome|Nombre|Name|Cliente|Customer)\\s*:\\s*([^\\n\\r:]+?)(?:\\s+(?:' + FT_NEXT + ')\\b|[\\n\\r]|$)', 'i')
  ]);

  // Phone: a real number (starts with + or digits). "N/A" simply yields nothing.
  const rawPhone = extractFirst_(text, [
    /(?:Telefonnummer der Buchung|Tel[eé]fono(?:\s+de\s+reserva)?|T[eé]l[eé]phone|Telefone|Phone|Mobile|M[oó]vil)\s*:\s*(\+?\d[\d\s().-]{5,})/i,
    /(\+\d[\d\s().-]{6,}\d)/
  ]);

  // Guests: the number before a "person" word in any language, else an adults label.
  // A MODIFICATION email lists "Previous Guests: 3 … New Guests: 1" — read the NEW
  // count FIRST so a change applies the new headcount, not the old one.
  const guestsText = extractFirst_(text, [
    /New Guests\s*:?\s*(\d+)/i,
    /(\d+)\s*(?:persons?|personas?|personnes?|persone|personen|pessoas?|people|g[aä]ste)/i,
    /(?:Adult\w*|Adulto?s?|Adultes|Adulti|Erwachsene)\s*:?\s*(\d+)/i,
    /(?:Guests?|Participants?|Pax|Asistentes?|Plazas?)\s*:?\s*(\d+)/i
  ]);

  // MODIFICATION, ANY LANGUAGE: FreeTour lists "Previous … <ISO> <time>" then
  // "New … <ISO> <time>". The NEW date AND time are the LAST "ISO-date h:mm AM/PM"
  // pair in the email, so read BOTH from that pair. This does NOT rely on the English
  // "New Date of the Tour" label (which can be localised), so a reschedule applies the
  // new date + new time in every guest language — not the old time of the previous slot.
  let modNewDate = '', modNewTime = '';
  if (isModify) {
    const pairRe = /(\d{4}-\d{2}-\d{2})\s+(\d{1,2}:\d{2}\s*(?:AM|PM))/ig;
    let mm, last = null;
    while ((mm = pairRe.exec(text)) !== null) last = mm;
    if (last) { modNewDate = last[1]; modNewTime = last[2]; }
  }

  // Date + time: Freetour renders them in English regardless of the email language
  // ("3:30 PM, Tuesday, 22 September 2026"), so match the VALUES, not the label.
  const dateText = modNewDate || extractFirst_(text, [
    new RegExp('(\\d{1,2}\\s+(?:' + FT_MONTHS + ')\\s+\\d{4})', 'i'),
    // Freetour CONFIRMATION emails render the date as "9 October 2026" (above), but
    // MODIFICATION emails render it ISO — "Date of the Tour: 2026-10-09", and the
    // "Previous Date … / New Date of the Tour: 2026-10-09" pair. Prefer the NEW date,
    // then any ISO date, so a date-change modification actually moves the booking
    // instead of silently keeping the old (confirmation) date.
    /New Date of the Tour\s*:?\s*(\d{4}-\d{2}-\d{2})/i,
    /\b(\d{4}-\d{2}-\d{2})\b/,
    /Date:\s*([^\n\r]+)/i,
    /Fecha(?:\s+(?:del?\s+tour|de\s+la\s+reserva))?:\s*([^\n\r]+)/i
  ]);

  // A MODIFICATION email lists "Previous Date of the Tour: … 10:30 AM" BEFORE
  // "New Date of the Tour: … 3:30 PM". The plain first-time match grabbed the OLD
  // (previous) time, so a reschedule moved the booking to the right DATE but kept the
  // OLD TIME. Prefer the time on the "New Date of the Tour" line FIRST (mirrors the
  // date rule above), so a time-change reschedule actually applies the new time.
  const timeText = modNewTime || extractFirst_(text, [
    /New Date of the Tour\s*:?\s*\d{4}-\d{2}-\d{2}\s+(\d{1,2}:\d{2}\s*(?:AM|PM))/i,
    /(\d{1,2}:\d{2}\s*(?:AM|PM))/i,
    /(?:Time|Hora|Start time)\s*:\s*(\d{1,2}:\d{2}\s*(?:AM|PM)?)/i
  ]);

  // Tour language: the single word after a Language label (Deutsch, Español, …).
  // A MODIFICATION may change the language too: "Previous Language: French New Language:
  // English". The plain label grabbed the FIRST one ("Previous Language: French"), so a
  // language-change reschedule stayed on the OLD tab. Prefer "New Language" first.
  const languageText = extractFirst_(text, [
    /New Language\s*:?\s*([A-Za-zÀ-ÿ]+)/i,
    /(?:Sprache|Idioma|Language|Langue|Lingua)\s*:?\s*([A-Za-zÀ-ÿ]+)/i
  ]);

  const guests = guestsText ? Number(guestsText) : 1;
  const ftKidsText = extractFirst_(text, [
    /(\d+)\s*(?:child\w*|children|ni[ñn]os?|kinder|enfants?|bambini?|crian[çc]as?)/i,
    /(?:Child(?:ren)?|Ni[ñn]os?|Kinder|Enfants?|Bambini)\s*:?\s*(\d+)/i
  ]);
  const ftChildren = ftKidsText ? Number(ftKidsText) : 0;
  const date = normalizeDate_(dateText);

  // Our TWO Freetour.com accounts ride the same labels/parser; tag the source by
  // the account the booking came through (see freetourSourceFor_) so the sheet
  // and the Ledger tell them apart and pay each its own commission.
  const source = freetourSourceFor_(msg);

  // Stable fallback id so re-processing dedupes cleanly.
  if (!bookingId) bookingId = generateFallbackBookingId_('FT', date, name, rawPhone, guests);

  return normalizeBooking_({
    name,
    phone: cleanPhone_(rawPhone) || cleanPhone_(labeledPhoneFallback_(text)),   // fail-safe: a labelled phone anywhere
    guests,
    children: ftChildren,
    date,
    time: timeText ? normalizeTime_(timeText) : '',
    language: normalizeLanguage_(languageText),
    languageUncertain: !languageRecognised_(languageText),   // never default: stated-but-unknown is refused upstream
    source: source,
    income: incomeForFreeSource_(source, guests),
    bookingId,
    notes: composeNotes_(false, ftChildren, 0, ''),   // no 'Free Tour' tag — the Source column already says Free Tour
    isCancellation: isCancel,
    hasExplicitGuests: Boolean(guestsText),
    hasExplicitDate: Boolean(dateText),
    hasExplicitTime: Boolean(timeText),
    hasExplicitIncome: true
  });
}


/******************************************************
 * 21. WEBSITE ALERT PARSER
 ******************************************************/

// Parse one website reservation alert into a booking. The easiest source: our own
// site sends a fixed "NEW WEBSITE RESERVATION" email with one clean "Label: value"
// line per field, so each is read directly. Income is 0 (the website doesn't charge).
function parseWebsiteAlertMessage_(msg, mode) {
  const subject = msg.getSubject() || '';
  const text = subject + '\n' + getBestMessageText_(msg);

  if (!/NEW WEBSITE RESERVATION/i.test(text)) return null;

  const name = extractFirst_(text, [/Name:\s*([^\n\r]+)/i]);
  const phone = extractFirst_(text, [/Phone:\s*([^\n\r]+)/i]);
  const guests = extractFirst_(text, [/Guests:\s*(\d+)/i]);
  const dateText = extractFirst_(text, [/Tour date:\s*([^\n\r]+)/i]);
  const timeText = extractFirst_(text, [/Time:\s*([^\n\r]+)/i]);
  const languageText = extractFirst_(text, [/Language:\s*([^\n\r]+)/i]);
  const bookingId = extractFirst_(text, [/Booking ID:\s*([A-Z0-9-]+)/i]);
  const message = extractFirst_(text, [/Message:\s*([\s\S]*)/i]);
  // Partner discount code (optional): record it in Notes so the sheet shows which
  // booking used which code, and a ledger reconcile can match the two.
  const discountCode = extractFirst_(text, [/Discount code:\s*(\S+)/i]);

  return normalizeBooking_({
    name,
    phone: cleanPhone_(phone),
    guests: guests ? Number(guests) : 1,
    date: normalizeDate_(dateText),
    time: normalizeTime_(timeText),
    language: normalizeLanguage_(languageText),
    languageUncertain: !languageRecognised_(languageText),   // never default: stated-but-unknown is refused upstream
    source: RNR.SOURCE.WEBSITE,
    income: 0,
    bookingId,
    notes: [message, discountCode ? ('Discount ' + discountCode) : ''].filter(Boolean).join(' · '),
    hasExplicitGuests: Boolean(guests),
    hasExplicitDate: Boolean(dateText),
    hasExplicitTime: Boolean(timeText),
    hasExplicitIncome: true
  });
}


/******************************************************
 * 21B. PARTICIPANTS (adults / children / infants)
 *
 * Children never count toward "Number of Guests" (adults only), never change
 * income, and are recorded in Notes ("3 children") so the guide portal can
 * show "2+3". Infants are kept separately when the source supplies them.
 ******************************************************/

// Count adults/children/infants in a participant text fragment, across the ticket
// shapes and languages the OTAs use ("3 x Adults (Edad 14 - 99)", "2 adults",
// "1 Niño", "1 Infant", "2 Erwachsene"). Bold markers and stray punctuation between
// the number and the word are tolerated.
function participantCounts_(text) {
  const s = String(text || '');
  let adults = 0, children = 0, infants = 0;
  // [\s*_·-]* between the parts so bold markers / stray punctuation from any
  // body flavour ("*3 x* Adults", "3 x  Adults") still match.
  const re = /(\d+)[\s*_·-]*(?:x[\s*_·-]*)?(adult[oe]?s?|adults?|child(?:ren)?|ni[ñn][oa]s?|kids?|infants?|beb[eé]s?|kinder|erwachsene[rn]?)\b/gi;
  let m;
  while ((m = re.exec(s))) {
    const n = Number(m[1]);
    const w = m[2].toLowerCase();
    if (/^(child|ni[ñn]|kid)/.test(w)) children += n;
    else if (/^(infant|beb)/.test(w)) infants += n;
    else adults += n;
  }
  return { adults, children, infants };
}


// Compose the Notes cell in a fixed order — Private flag, children, infants, extra
// tag — joined by " · ". The guide portal parses "Private" and "N children" back
// out of this string, so the shape matters.
function composeNotes_(isPrivate, children, infants, extra) {
  const parts = [];
  if (isPrivate) parts.push(RNR.PRIVATE_TOUR_NOTE);
  if (Number(children) > 0) parts.push(children + (Number(children) === 1 ? ' child' : ' children'));
  if (Number(infants) > 0) parts.push(infants + (Number(infants) === 1 ? ' infant' : ' infants'));
  if (extra) parts.push(String(extra));
  return parts.join(' · ');
}


// Recover the child / infant count back out of a Notes cell ("Private · 3 children").
function childrenFromNotes_(notes) {
  const m = String(notes || '').match(/(\d+)\s*child/i);
  return m ? Number(m[1]) : 0;
}

function infantsFromNotes_(notes) {
  const m = String(notes || '').match(/(\d+)\s*infant/i);
  return m ? Number(m[1]) : 0;
}


/******************************************************
 * 22. NORMALIZATION HELPERS
 ******************************************************/

// Coerce a raw booking object into the canonical shape every other function relies
// on: dates/times/language/phone/name cleaned through their own normalisers,
// numbers forced to numbers, flags forced to booleans. Idempotent, so it is safe to
// call on an already-normalised booking (which much of the file does defensively).
function normalizeBooking_(x) {
  const date = normalizeDate_(x && x.date);
  const time = normalizeTime_(x && x.time);
  const language = normalizeLanguage_(x && x.language);
  const phone = cleanPhone_(x && x.phone);
  const name = cleanPersonName_(x && x.name);

  return {
    name,
    phone,
    guests: Number((x && x.guests) || 1),
    date,
    time,
    language,
    source: cleanText_(x && x.source),
    income: Number((x && x.income) || 0),
    bookingId: cleanText_(x && x.bookingId),
    notes: cleanText_(x && x.notes),
    isCancellation: Boolean(x && x.isCancellation),
    children: Number((x && x.children) || 0),
    infants: Number((x && x.infants) || 0),
    guestDelta: Number((x && x.guestDelta) || 0),
    hasExplicitGuests: Boolean(x && x.hasExplicitGuests),
    hasExplicitDate: Boolean(x && x.hasExplicitDate),
    hasExplicitTime: Boolean(x && x.hasExplicitTime),
    hasExplicitIncome: Boolean(x && x.hasExplicitIncome),
    languageUncertain: Boolean(x && x.languageUncertain),  // raw language didn't match any we run
    nameKey: normalizeNameKey_(name),
    phoneKey: cleanPhoneKey_(phone),
    dateKey: dateKey_(date)
  };
}


// A booking is only written if it has all six essentials: name, id, date, time,
// language and source. Anything missing one is incomplete and must not reach a tab
// (an invalid row would also make a cancellation unable to match it).
function isValidBooking_(x) {
  const b = normalizeBooking_(x);
  return Boolean(b.name && b.bookingId && b.date && b.time && b.language && b.source);
}


// Collapse runs of whitespace to single spaces and trim — the baseline tidy applied
// to almost every parsed string.
function cleanText_(x) {
  return String(x || '').replace(/\s+/g, ' ').trim();
}


// Normalise a phone number to "+<digits>": strip spreadsheet armour (leading =, '),
// labels and boilerplate, keep only digits and a single leading +.
function cleanPhone_(x) {
  let s = String(x || '').trim();
  s = s
    .replace(/^=/, '')
    .replace(/^"|"$/g, '')
    .replace(/^'/, '')
    .replace(/Phone.*?:/i, '')
    .replace(/Mobile.*?:/i, '')
    .replace(/Telephone.*?:/i, '')
    .replace(/Tel[eé]fono.*?:/i, '')
    .replace(/M[oó]vil.*?:/i, '')
    .replace(/\(Alternate Phone\)/i, '')
    .replace(/Send the customer.*$/i, '')
    .trim();

  s = s.replace(/[^\d+]/g, '');
  if (!s) return '';

  if (s.includes('+')) s = '+' + s.replace(/\+/g, '');
  else s = '+' + s;

  return s;
}


// Digits-only form of a phone, used as the match key so "+34 600…" and "0034600…"
// compare equal.
function cleanPhoneKey_(x) {
  return String(x || '').replace(/[^\d]/g, '');
}


// Fold a name to a comparison key: lower-case, strip accents and punctuation,
// collapse spaces — so "José García" and "jose garcia" match.
function normalizeNameKey_(x) {
  return String(x || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/[^\p{L}\p{N}\s]/gu, '')
    .replace(/\s+/g, ' ')
    .trim();
}


// Canonical booking-id form for comparison: upper-case, no spaces, no leading '#'.
function normalizeId_(x) {
  return String(x || '').toUpperCase().replace(/\s+/g, '').replace(/^#/, '').trim();
}


// Map any language wording (across the languages the OTAs send in) to one of the
// five we run. An unrecognised value defaults to English — see languageFromText_
// for the stricter variant that returns '' instead.
function normalizeLanguage_(x) {
  const s = String(x || '').toLowerCase();

  if (s.includes('spanish') || s.includes('español') || s.includes('espanol') ||
      s.includes('castellano') || s.includes('spanisch') || s.includes('espagnol')) {
    return RNR.LANGUAGE.SPANISH;
  }
  if (s.includes('german') || s.includes('deutsch') || s.includes('alemán') ||
      s.includes('aleman') || s.includes('alemao') || s.includes('allemand')) {
    return RNR.LANGUAGE.GERMAN;
  }
  if (s.includes('italian') || s.includes('italiano') || s.includes('italiana') ||
      s.includes('italien') || s.includes('italienisch')) {
    return RNR.LANGUAGE.ITALIAN;
  }
  if (s.includes('french') || s.includes('français') || s.includes('francais') ||
      s.includes('francese') || s.includes('francés') || s.includes('frances') ||
      s.includes('französisch') || s.includes('franzosisch')) {
    return RNR.LANGUAGE.FRENCH;
  }
  // Includes GYG Spanish wording: "Inglés (Live tour guide)".
  if (s.includes('english') || s.includes('inglés') || s.includes('ingles') ||
      s.includes('anglais') || s.includes('englisch')) {
    return RNR.LANGUAGE.ENGLISH;
  }
  // Genuinely unknown languages default to English (unchanged legacy behaviour).
  return RNR.LANGUAGE.ENGLISH;
}

// Like normalizeLanguage_ but returns '' when the text names no language we run,
// instead of defaulting to English, so the caller can fall back to another field.
// Used to read the customer's chosen language from a Viator "Tour Grade" without it
// silently becoming English.
function languageFromText_(x) {
  const s = String(x || '').toLowerCase();
  if (/spanish|español|espanol|castellano|spanisch|espagnol/.test(s)) return RNR.LANGUAGE.SPANISH;
  if (/german|deutsch|alem[aá]n|alemao|allemand/.test(s)) return RNR.LANGUAGE.GERMAN;
  if (/italian|italiano|italiana|italien|italienisch/.test(s)) return RNR.LANGUAGE.ITALIAN;
  if (/french|français|francais|francese|franc[eé]s|französisch|franzosisch/.test(s)) return RNR.LANGUAGE.FRENCH;
  if (/english|inglés|ingles|anglais|englisch/.test(s)) return RNR.LANGUAGE.ENGLISH;
  return '';
}

// True when the raw language string actually matched a language we run. An empty
// string counts as recognised (mono-language platforms just omit it). A non-empty
// string that matches nothing is the danger case — it would default to English and
// could send the booking to the wrong tour — so callers flag it as uncertain.
function languageRecognised_(raw) {
  const s = String(raw || '').trim();
  if (!s) return true;                    // no language stated -> platform default, fine
  const l = s.toLowerCase();
  return /spanish|español|espanol|castellano|spanisch|espagnol|german|deutsch|alem[aá]n|alemao|allemand|italian|italiano|italiana|italien|italienisch|french|fran[çc]ais|francese|franc[eé]s|franz[oö]sisch|english|ingl[eé]s|anglais|englisch/.test(l);
}


// Map a language to the active tab that holds it, and back. The two are inverses:
// languageToSheet_ decides which tab a booking is written to, sheetToLanguage_
// recovers the language when reading a row.
function languageToSheet_(language) {
  const lang = normalizeLanguage_(language);
  if (lang === RNR.LANGUAGE.SPANISH) return RNR.SHEETS.SPANISH;
  if (lang === RNR.LANGUAGE.GERMAN) return RNR.SHEETS.GERMAN;
  if (lang === RNR.LANGUAGE.ITALIAN) return RNR.SHEETS.ITALIAN;
  if (lang === RNR.LANGUAGE.FRENCH) return RNR.SHEETS.FRENCH;
  return RNR.SHEETS.ENGLISH;
}


function sheetToLanguage_(sheetName) {
  if (sheetName === RNR.SHEETS.SPANISH) return RNR.LANGUAGE.SPANISH;
  if (sheetName === RNR.SHEETS.GERMAN) return RNR.LANGUAGE.GERMAN;
  if (sheetName === RNR.SHEETS.ITALIAN) return RNR.LANGUAGE.ITALIAN;
  if (sheetName === RNR.SHEETS.FRENCH) return RNR.LANGUAGE.FRENCH;
  return RNR.LANGUAGE.ENGLISH;
}


// Parse a money string to a number, tolerant of currency symbols and either decimal
// separator ("36,00 €" and "36.00" both -> 36). Returns 0 when there is no number.
function parseMoney_(x) {
  const s = String(x || '').replace(/[^\d.,]/g, '').replace(',', '.');
  const n = Number(s);
  return isNaN(n) ? 0 : n;
}




// Guruwalk income = the flat commission we charge the guide, 6 €/guest.
function guruwalkIncome_(guests) {
  return Number(guests || 0) * Number(RNR.FREE_COMMISSION_PER_GUEST || 0);
}


// Income for every free-model source (Guruwalk, Free Tour, Website): the same flat
// 6 €/guest commission the guide owes us.
function incomeForFreeSource_(source, guests) {
  return Math.round(Number(guests || 0) * Number(RNR.FREE_COMMISSION_PER_GUEST || 0) * 100) / 100;
}


/******************************************************
 * 23. DATE AND TIME HELPERS
 ******************************************************/

// Turn almost any date into a time-stripped Date (midnight), or null. Accepts a real
// Date, ISO yyyy-MM-dd, European d/m/y, the Spanish long form ("14 de julio de
// 2026") used by GYG modifications, and finally anything Date can parse. A leading
// weekday word in any language is dropped first.
function normalizeDate_(x) {
  if (x instanceof Date && !isNaN(x)) return stripTime_(x);

  let s = String(x || '').trim();
  if (!s) return null;

  // Drop a leading weekday word in any language, e.g. "Sat," / "Sáb," / "Fri".
  s = s.replace(/^[A-Za-zÀ-ÿ]{2,10},\s*/i, '').replace(/\s+/g, ' ').trim();

  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));

  const euro = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
  if (euro) {
    let year = Number(euro[3]);
    if (year < 100) year += 2000;
    return new Date(year, Number(euro[2]) - 1, Number(euro[1]));
  }

  // Spanish long date, e.g. "14 de julio de 2026" (with optional " a las 17:00").
  // GYG modification emails use this format; confirmations use English dates.
  const es = s.match(/(\d{1,2})\s+de\s+([a-zà-ÿ]+)\s+de\s+(\d{4})/i);
  if (es) {
    const mo = RNR_SPANISH_MONTHS_[es[2].toLowerCase()];
    if (mo !== undefined) return new Date(Number(es[3]), mo, Number(es[1]));
  }

  const d = new Date(s);
  if (isNaN(d)) return null;
  return stripTime_(d);
}


// Normalise a time to the canonical "H:MM AM/PM" the sheet uses, or '' if unreadable.
function normalizeTime_(x) {
  // A manually-typed time cell that Sheets stored as a time VALUE (a Date, often
  // the 1899 epoch) — not text — must still normalise, or the row looks like it
  // has no time and never completes / moves to Done.
  if (x instanceof Date && !isNaN(x)) return timeFrom24_(x.getHours(), x.getMinutes());

  const s = String(x || '').trim();
  if (!s) return '';

  let m = s.match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/i);
  if (m) return `${Number(m[1])}:${String(m[2]).padStart(2, '0')} ${m[3].toUpperCase()}`;

  m = s.match(/^(\d{1,2}):(\d{2})$/);
  if (m) return timeFrom24_(Number(m[1]), Number(m[2]));

  return '';
}


// Format a 24-hour hour+minute as a 12-hour "H:MM AM/PM" string.
function timeFrom24_(hour, minute) {
  const suffix = hour >= 12 ? 'PM' : 'AM';
  const h12 = ((hour + 11) % 12) + 1;
  return `${h12}:${String(minute).padStart(2, '0')} ${suffix}`;
}


// Combine a date and a time into one sortable Date. A booking with no usable date
// sorts to the far future (year 9999) so it never looks already past.
function combineDateTime_(date, time) {
  const d = normalizeDate_(date);
  if (!d) return new Date(9999, 0, 1);

  const t = normalizeTime_(time);
  const m = t.match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/i);

  let h = 0, min = 0;
  if (m) {
    h = Number(m[1]);
    min = Number(m[2]);
    if (m[3].toUpperCase() === 'PM' && h < 12) h += 12;
    if (m[3].toUpperCase() === 'AM' && h === 12) h = 0;
  }

  return new Date(d.getFullYear(), d.getMonth(), d.getDate(), h, min, 0);
}


// Drop the clock part of a Date, returning midnight of the same day (or null).
function stripTime_(d) {
  if (!(d instanceof Date) || isNaN(d)) return null;
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}


// A date's "yyyy-MM-dd" string key — the day-level identity used for grouping and
// for matching a cancellation to its booking. '' when the date is unusable.
function dateKey_(date) {
  const d = normalizeDate_(date);
  if (!d) return '';
  return [
    d.getFullYear(),
    String(d.getMonth() + 1).padStart(2, '0'),
    String(d.getDate()).padStart(2, '0')
  ].join('-');
}


// True once a tour has finished — DONE_AFTER_HOURS past its start. Used to decide a
// booking is in the past (for modification anchoring and thread archival), distinct
// from tourDayIsOver_ which governs when the row actually moves to Done.
function isCompleted_(booking) {
  const b = normalizeBooking_(booking);
  const start = combineDateTime_(b.date, b.time);
  const doneAt = new Date(start.getTime() + RNR.DONE_AFTER_HOURS * 60 * 60 * 1000);
  return new Date() >= doneAt;
}

// Whether a booking's row should leave the active tabs for Done. It stays until the
// DAY is over (evening cutoff DONE_VISIBLE_UNTIL_HOUR), not just a couple of hours
// after the start, so the guide portal keeps showing the shift with its check-ins
// all day. Aligned with the Control portal's evening cutoff.
function tourDayIsOver_(booking) {
  const b = normalizeBooking_(booking);
  if (!b.date) return isCompleted_(b);   // no usable date -> fall back to start+2h
  const end = new Date(b.date.getTime());
  end.setHours(RNR.DONE_VISIBLE_UNTIL_HOUR, 0, 0, 0);
  return new Date() >= end;
}


// The Done-tab aggregation key: date|time|language, matching readDoneMap_.
function doneKey_(date, time, language) {
  return [dateKey_(date), normalizeTime_(time), normalizeLanguage_(language)].join('|');
}


/******************************************************
 * 24. EMAIL TEXT HELPERS
 ******************************************************/

// getBestMessageText_ is the single choke point for reading a message body: it
// caches per message id so a message is fetched at most once per run, and swallows
// body-read failures so one bad message can't abort the run.

// Choose which rendering of a message body to parse, then normalise it. Gmail gives
// two non-equivalent flavours: getBody() is real HTML (htmlToText_ turns the booking
// table into clean "label \n value" lines), while getPlainBody() renders <strong> as
// *asterisks* and can flatten the table (which once stored a 3-adult booking as 1).
// Rule: prefer whichever flavour actually contains the participants block; if both or
// neither do, prefer HTML when it looks substantial; then strip the asterisk bold
// markers so either flavour parses identically.
function pickBestBody_(html, plain) {
  const norm = t => String(t || '').replace(/\*+/g, '');
  const h = norm(html), p = norm(plain);
  const hasParts = t => /N[uú]mero de participantes|Participantes|Number of participants|Participants?\b|Travelers?:|Travellers?:/i.test(t);

  const hOk = h && hasParts(h);
  const pOk = p && hasParts(p);

  if (hOk && !pOk) return h;
  if (pOk && !hOk) return p;
  if (h && h.length >= 200) return h;      // both or neither: HTML is richer
  return p || h;
}


// The single choke point for a message body. Caches per message id (one Gmail fetch
// per message per run) and, if a body read throws on a rare Gmail state, falls back
// to the subject so one bad message never aborts the run.
function getBestMessageText_(msg) {
  try {
    if (!RNR_TEXT_CACHE_) RNR_TEXT_CACHE_ = new Map();

    const id = msg.getId();
    if (RNR_TEXT_CACHE_.has(id)) return RNR_TEXT_CACHE_.get(id);

    let text = '';
    try {
      const plain = String(msg.getPlainBody() || '').trim();
      const html = htmlToText_(msg.getBody() || '');
      text = pickBestBody_(html, plain);
    } catch (bodyErr) {
      // Rare Gmail states throw on body read. Fall back to the subject.
      text = String(msg.getSubject() || '');
    }

    RNR_TEXT_CACHE_.set(id, text);
    return text;

  } catch (e) {
    return '';
  }
}


// Flatten an HTML email body into parseable text. Block-level close tags become
// newlines so each field lands on its own "label \n value" line, remaining tags are
// dropped, entities are decoded, and whitespace is tidied.
function htmlToText_(html) {
  return String(html || '')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/p>/gi, '\n')
    .replace(/<\/div>/gi, '\n')
    .replace(/<\/tr>/gi, '\n')
    .replace(/<\/td>/gi, '\n')
    .replace(/<\/th>/gi, '\n')
    .replace(/<\/li>/gi, '\n')
    .replace(/<\/h[1-6]>/gi, '\n')   // headings must break the line, or a heading like
                                     // "You have a booking modification" runs straight
                                     // into the next line ("Walker: …") and an anchored
                                     // "^Walker" label read misses the name (Guruwalk).
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&#39;/gi, "'")
    .replace(/&quot;/gi, '"')
    .replace(/\r/g, '')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n[ \t]+/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}


// Try each regex in order and return the first capture group that matches (trimmed),
// or '' if none do. The workhorse behind almost every field read in the parsers.
function extractFirst_(text, regexes) {
  const s = String(text || '');
  for (const r of regexes) {
    const m = s.match(r);
    if (m && m[1] !== undefined) return String(m[1]).trim();
  }
  return '';
}


/******************************************************
 * 26. RESPONSE AND ERROR HELPERS
 ******************************************************/

// Plain-text web response helper for doGet/doPost.
function textResponse_(text) {
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.TEXT);
}


// Null/undefined -> '', everything else -> String(v).
function safeString_(v) {
  return v === null || v === undefined ? '' : String(v);
}


// Flag a confirmation that was READ but could not become a booking (parse failed or
// only invalid bookings — usually an OTA changed its email format). This is the most
// dangerous silent failure: the reservation is on no tab, so a slot looks empty. We
// don't email; instead we count it for the Status tab and mark the email unread every
// run (the thread is never Processed, so it is re-seen and re-flagged until a human
// fixes the parser). The unread confirmations ARE the "not processed" signal.
function flagUnprocessedConfirmation_(thread, labelName) {
  try {
    if (RNR_RUN_STATS_) {
      if (!RNR_RUN_STATS_.confirmFailures) RNR_RUN_STATS_.confirmFailures = [];
      let subject = '';
      try { subject = thread && thread.getFirstMessageSubject() ? thread.getFirstMessageSubject() : ''; } catch (e) {}
      RNR_RUN_STATS_.confirmFailures.push(String(labelName || '') + ' — ' + (subject || '(no subject)'));
      // Track the OLDEST stuck confirmation so the Status tab can show how long a
      // booking has been missing — a backlog that keeps aging is the real alarm.
      try {
        const d = thread && thread.getLastMessageDate ? thread.getLastMessageDate() : null;
        const ms = d ? d.getTime() : 0;
        if (ms && (!RNR_RUN_STATS_.oldestUnprocessedMs || ms < RNR_RUN_STATS_.oldestUnprocessedMs)) {
          RNR_RUN_STATS_.oldestUnprocessedMs = ms;
        }
      } catch (e) { /* age is best-effort */ }
    }
    safeMarkUnread_(thread);   // the durable, no-email signal
  } catch (e) { /* never let flagging break the run */ }
}

// Human age like "3 h 12 min" / "8 min" from a past epoch-ms, or '' if none.
function ageText_(ms) {
  if (!ms) return '';
  let mins = Math.max(0, Math.round((Date.now() - ms) / 60000));
  const h = Math.floor(mins / 60); mins -= h * 60;
  return (h ? h + ' h ' : '') + mins + ' min';
}

// Schedule the full audit to run in ~1 minute when a fast run couldn't register a
// confirmation, so the fuller, more permissive re-read happens soon instead of
// waiting for the next scheduled audit. Not inline (this run holds the script lock).
// Throttled, and stale one-off triggers are cleared first so they can't pile up to
// Apps Script's trigger limit (one-off triggers don't self-delete).
function triggerAuditSoon_() {
  try {
    const props = PropertiesService.getScriptProperties();
    const last = Number(props.getProperty('RNR_LAST_AUDIT_TRIGGER') || 0);
    if (Date.now() - last < RNR.AUDIT_TRIGGER_THROTTLE_MS) return;
    ScriptApp.getProjectTriggers().forEach(t => {
      if (t.getHandlerFunction() === 'runBookingAuditOneShot_') {
        try { ScriptApp.deleteTrigger(t); } catch (e) {}
      }
    });
    ScriptApp.newTrigger('runBookingAuditOneShot_').timeBased().after(60 * 1000).create();
    props.setProperty('RNR_LAST_AUDIT_TRIGGER', String(Date.now()));
  } catch (e) { console.log('triggerAuditSoon_: ' + e); }
}

// The handler triggerAuditSoon_ schedules: deletes its own one-off trigger (they are
// not auto-removed), then forces a full booking audit.
function runBookingAuditOneShot_() {
  try {
    ScriptApp.getProjectTriggers().forEach(t => {
      if (t.getHandlerFunction() === 'runBookingAuditOneShot_') {
        try { ScriptApp.deleteTrigger(t); } catch (e) {}
      }
    });
  } catch (e) { /* ignore */ }
  runBookingAudit(true);   // force a FULL re-read: this fires precisely because a confirmation couldn't register
}

// Record one error on the Errors tab (and bump the run's error count). Wrapped so a
// logging failure can never itself break the run.
function logError_(type, err, rawData) {
  try {
    if (RNR_RUN_STATS_) RNR_RUN_STATS_.errors++;
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(RNR.SHEETS.ERRORS) || ss.insertSheet(RNR.SHEETS.ERRORS);

    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, RNR.ERROR_HEADERS.length).setValues([RNR.ERROR_HEADERS]);
    }

    const details = String(err && err.stack ? err.stack : err);
    const now = new Date();
    const nowText = Utilities.formatDate(now, 'Europe/Madrid', 'yyyy-MM-dd HH:mm');

    // DEDUP: same Type + same first 120 chars of Details within the last 24h
    // -> bump Count + Last seen on the existing row instead of appending.
    // Rows are kept NEWEST-ON-TOP (row 2 down), so the recent rows to scan are the
    // first n after the header, and iterating top-down visits newest first.
    const sig = type + '|' + details.slice(0, 120);
    const last = sh.getLastRow();
    if (last >= 2) {
      const n = Math.min(30, last - 1);
      const v = sh.getRange(2, 1, n, RNR.ERROR_HEADERS.length).getValues();
      for (let i = 0; i < v.length; i++) {
        const ts = v[i][0];
        if (!(ts instanceof Date) || now - ts > 24 * 3600000) continue;
        if (String(v[i][1]) + '|' + String(v[i][2]).slice(0, 120) === sig) {
          const row = 2 + i;
          sh.getRange(row, 5).setValue((Number(v[i][4]) || 1) + 1);
          sh.getRange(row, 6).setValue(nowText);
          return;
        }
      }
    }

    // NEWEST ON TOP: insert just below the header instead of appending at the bottom.
    sh.insertRowsAfter(1, 1);
    sh.getRange(2, 1, 1, RNR.ERROR_HEADERS.length).setValues([[now, type, details, rawData || '', 1, nowText]]);
  } catch (e) {
    console.log('logError_ failed: ' + e + ' | original: ' + type + ' ' + err);
  }
}


/******************************************************
 * 27. DEBUG / PARSER TUNING HELPERS
 *
 * Run these from the Apps Script editor. They print exactly what each
 * parser extracts so you can confirm the field regexes match your real
 * emails before trusting the automation.
 ******************************************************/

// Editor shortcuts: dump how the GYG / Free Tour confirmation parser reads the
// latest real emails under that label.
function debugGygParsingOnly() {
  debugParseLabel_(RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG, parseGygMessage_);
}

function debugFreetourParsingOnly() {
  debugParseLabel_(RNR.LABELS.FREETOUR_CONFIRM, RNR.SOURCE.FREETOUR, parseFreetourMessage_);
}

// For each of a label's recent threads, print the parsed booking, whether it is
// valid, and a sample of the source text — so a regex can be confirmed against real
// emails before the automation is trusted.
function debugParseLabel_(labelName, source, parserFn) {
  const label = GmailApp.getUserLabelByName(labelName);
  if (!label) { console.log('Missing label: ' + labelName); return; }

  const threads = label.getThreads(0, 10);
  console.log('Threads found under ' + labelName + ': ' + threads.length);

  threads.forEach((thread, ti) => {
    console.log('\n===== THREAD ' + (ti + 1) + ' =====');
    console.log('Subject: ' + thread.getFirstMessageSubject());

    thread.getMessages().forEach((msg, mi) => {
      const parsed = parserFn(msg, 'confirm');
      console.log('\n-- message ' + (mi + 1) + ' --');
      console.log('Parsed: ' + JSON.stringify(parsed, null, 2));
      if (parsed) console.log('Valid booking: ' + isValidBooking_(parsed));

      const text = (msg.getSubject() || '') + '\n' + getBestMessageText_(msg);
      console.log('Text sample:\n' + text.slice(0, 2500));
    });
  });
}


// Editor helper: dump parsed bookings for every source and every mode
// (confirm/cancel/modify) at once — a broad sanity check across all parsers.
function debugRecentParsedEmails() {
  const tests = [
    [RNR.LABELS.VIATOR_CONFIRM, RNR.SOURCE.VIATOR, 'confirm'],
    [RNR.LABELS.VIATOR_CANCEL, RNR.SOURCE.VIATOR, 'cancel'],
    [RNR.LABELS.VIATOR_MODIFY, RNR.SOURCE.VIATOR, 'modify'],
    [RNR.LABELS.GURUWALK_CONFIRM, RNR.SOURCE.GURUWALK, 'confirm'],
    [RNR.LABELS.GURUWALK_CANCEL, RNR.SOURCE.GURUWALK, 'cancel'],
    [RNR.LABELS.GURUWALK_MODIFY, RNR.SOURCE.GURUWALK, 'modify'],
    [RNR.LABELS.GYG_CONFIRM, RNR.SOURCE.GYG, 'confirm'],
    [RNR.LABELS.GYG_CANCEL, RNR.SOURCE.GYG, 'cancel'],
    [RNR.LABELS.GYG_MODIFY, RNR.SOURCE.GYG, 'modify'],
    [RNR.LABELS.FREETOUR_CONFIRM, RNR.SOURCE.FREETOUR, 'confirm'],
    [RNR.LABELS.FREETOUR_CANCEL, RNR.SOURCE.FREETOUR, 'cancel'],
    [RNR.LABELS.FREETOUR_MODIFY, RNR.SOURCE.FREETOUR, 'modify']
  ];

  for (const [labelName, source, mode] of tests) {
    const label = GmailApp.getUserLabelByName(labelName);
    console.log('\n\n===== ' + labelName + ' =====');
    if (!label) { console.log('Missing label.'); continue; }

    label.getThreads(0, 5).forEach(thread => {
      console.log(JSON.stringify(parseThread_(thread, source, mode), null, 2));
    });
  }
}


// Editor helper: print which labels sit on each thread under every RNR label, to
// sanity-check the label lifecycle (a cancel strips confirm/modify; done strips
// everything but done) without waiting for a live run.
function debugLabelLifecycleAudit() {
  Object.entries(RNR.LABELS).forEach(([key, labelName]) => {
    const label = GmailApp.getUserLabelByName(labelName);
    if (!label) { console.log(key + ' (' + labelName + '): MISSING'); return; }

    const threads = label.getThreads(0, 5);
    console.log('\n===== ' + key + ' — ' + labelName + ' (' + threads.length + ' shown) =====');

    threads.forEach(thread => {
      const names = (thread.getLabels() || []).map(l => l.getName()).join(', ');
      console.log(thread.getFirstMessageSubject() + '  ->  [' + names + ']');
    });
  });
}


/******************************************************
 * 28. PARSER FIXTURES + ACCEPTANCE TESTS
 *
 * Run testBookingParsers() from the Apps Script editor. It parses embedded
 * copies of real emails (no Gmail reads) and logs PASS/FAIL per assertion.
 * Add a new fixture whenever an OTA changes its template.
 ******************************************************/

// Build a stand-in Gmail message from a subject + body (and optional from/to/cc) so
// the parsers can be tested against fixture text with no Gmail reads.
function makeFakeMsg_(subject, body, opts) {
  const id = 'FIXTURE_' + Math.random().toString(36).slice(2);
  const o = opts || {};
  return {
    getId: function () { return id; },
    getSubject: function () { return subject; },
    getPlainBody: function () { return body; },
    getBody: function () { return ''; },
    getDate: function () { return new Date(); },
    getFrom: function () { return o.from || ''; },
    getTo: function () { return o.to || ''; },
    getCc: function () { return o.cc || ''; }
  };
}

// Embedded copies of real OTA emails (subject + body), each chosen to pin down one
// tricky parsing case. testBookingParsers() runs the parsers against these with no
// Gmail reads; add a fixture whenever an OTA changes its template.
const RNR_FIXTURES_ = {
  // GYG Spanish confirmation with children (tour language differs from customer's).
  gygEsChildren: {
    subject: 'Booking - S779080 - GYGWZARHZ63W',
    body: [
      '¡Hola! Buenas noticias.', 'Se ha reservado tu producto', '',
      'Barcelona Ultimate Tour: Sagrada Familia, Gaudi & Old Town',
      'Número de referencia', 'GYGWZARHZ63W',
      'Fecha', 'July 20, 2026 11:00 AM',
      'Número de participantes', '1 x Child (Edad 0 - 13)', '3 x Adults (Edad 14 - 99)',
      'Cliente principal', 'Fabiola Gardi',
      'customer-3o35yxxqhbthbdbn@reply.getyourguide.com',
      'Teléfono: +393334666605', 'Idioma: Italian',
      'Idioma del tour', 'Inglés (Live tour guide)',
      'Precio', '54,90 €'
    ].join('\n')
  },
  // GYG Spanish private confirmation (Tour privado / Group up to N)
  gygEsPrivate: {
    subject: 'Urgente: nueva reserva recibida - S779080 - GYGG45QBNGLN',
    body: [
      '¡Hola! Buenas noticias.', 'Ha recibido una reserva de última hora:', '',
      'Barcelona Ultimate Tour: Sagrada Familia, Gaudi & Old Town', 'Tour privado',
      'Número de referencia', 'GYGG45QBNGLN',
      'Fecha', 'July 15, 2026 10:00 AM',
      'Número de participantes', '1 x Group up to 10 (5 Personas)',
      'Cliente principal', 'Daniel Morban',
      'customer-ytsxu45y6p5ru2gk@reply.getyourguide.com',
      'Teléfono: +18099921237', 'Idioma: Spanish',
      'Idioma del tour', 'Inglés (Live tour guide)',
      'Precio', '133,30 €'
    ].join('\n')
  },
  // Viator private product confirmation (language comes from the Tour Grade).
  viatorPrivate: {
    subject: 'New Booking for Fri, Jul 24, 2026 (#BR-1422956849)',
    body: [
      'You have a new reservation for Private Complete Barcelona Walking Tour with Local Guide.',
      'Booking Details',
      'Booking Reference: BR-1422956849',
      'Tour Name: Private Complete Barcelona Walking Tour with Local Guide',
      'Travel Date: Fri, Jul 24, 2026',
      'Lead Traveler Name: Detlef Bludau',
      'Traveler Names: Detlef Bludau, Passenger Two, Passenger Three, Passenger Four',
      'Travelers: 4 Adults',
      'Product Code: 5631527P5',
      'Tour Grade: German Tour 11:00',
      'Tour Grade Code: TG3~11:00',
      'Tour Language: German - Guide',
      'Net Rate: EUR €93,50',
      'Phone: (Alternate Phone)DE+49 1797747255 Send the customer a message.'
    ].join('\n')
  },
  // Guards the plain-body flavour: Gmail's getPlainBody() renders <strong> as
  // *...*, which can hide the participant counts. These two must still read
  // 3 adults + 1 child, and a 5-person private group — not 1 guest.
  gygPlainBodyChildren: {
    subject: 'Booking - S779080 - GYG996ZFRKQ9',
    body: [
      '¡Hola! Buenas noticias.', 'Ha recibido una reserva de última hora:',
      'Barcelona Ultimate Tour: Sagrada Familia, Gaudi & Old Town',
      'Número de referencia', 'GYG996ZFRKQ9',
      'Fecha', 'July 20, 2026 11:00 AM',
      'Número de participantes', '',
      '*1 x* Child (Edad 0 - 13)', '*3 x* Adults (Edad 14 - 99)',
      'Cliente principal', 'Katarzyna Świstak',
      'Teléfono: +48607788771', 'Idioma: Polish',
      'Idioma del tour', 'Inglés (Live tour guide)',
      'Precio', '54,90 €'
    ].join('\n')
  },
  gygPlainBodyPrivate: {
    subject: 'Booking - S779080 - GYG48YMW6KAB',
    body: [
      '¡Hola! Buenas noticias.', 'Se ha reservado tu producto',
      'Barcelona Ultimate Tour: Sagrada Familia, Gaudi & Old Town', 'Tour privado',
      'Número de referencia', 'GYG48YMW6KAB',
      'Fecha', 'July 21, 2026 10:00 AM',
      'Número de participantes', '',
      '*1 x* Group up to 8 (*5* Personas)',
      'Cliente principal', 'Angelika Mbanza',
      'Teléfono: +41763166313', 'Idioma: French',
      'Idioma del tour', 'Inglés (Live tour guide)',
      'Precio', '133,30 €'
    ].join('\n')
  },
  // Viator mixed adults + children
  viatorChildren: {
    subject: 'New Booking for Mon, Aug 3, 2026 (#BR-1409320087)',
    body: [
      'Booking Reference: BR-1409320087',
      'Travel Date: Mon, Aug 3, 2026',
      'Lead Traveler Name: Hang Nguyen',
      'Travelers: 2 Adults, 3 Children',
      'Tour Grade Code: TG1~11:00',
      'Tour Language: English - Guide',
      'Net Rate: EUR €95,60',
      'Phone: +17032093574'
    ].join('\n')
  },
  // Guards name cleaning: GYG can render the anonymised customer email and the
  // Teléfono/Idioma labels on the SAME line as "Cliente principal". Only the human
  // name ("Daleska Miclos") must survive into the Name column.
  gygInlineCustomerEmail: {
    subject: 'Booking - S779080 - GYG996ZAK7R7',
    body: [
      '¡Hola! Buenas noticias.', 'Se ha reservado tu producto',
      'Barcelona Ultimate Tour: Sagrada Familia, Gaudi & Old Town',
      'Número de referencia', 'GYG996ZAK7R7',
      'Fecha', 'July 23, 2026 11:00 AM',
      'Número de participantes', '1 x Adults (Edad 14 - 99)',
      'Cliente principal Daleska Miclos customer-raawfecnv52myobv@reply.getyourguide.com Teléfono: +34632276997 Idioma: English',
      'Idioma del tour', 'Inglés (Live tour guide)',
      'Precio', '18,30 €'
    ].join('\n')
  },
  // GYG Italian-language tour confirmation.
  gygItalian: {
    subject: 'Booking - S779080 - GYGITALIAN1',
    body: [
      '¡Hola! Buenas noticias.', 'Se ha reservado tu producto',
      'Barcelona Ultimate Tour: Sagrada Familia, Gaudi & Old Town',
      'Número de referencia', 'GYGITALIAN1',
      'Fecha', 'July 20, 2026 11:00 AM',
      'Número de participantes', '2 x Adults (Edad 14 - 99)',
      'Cliente principal', 'Marco Rossi',
      'Teléfono: +390612345678', 'Idioma: Italian',
      'Idioma del tour', 'Italiano (Live tour guide)',
      'Precio', '54,90 €'
    ].join('\n')
  },
  // GYG Italian cancellation (must override / be rejected in confirm mode).
  gygItalianCancel: {
    subject: 'Reserva cancelada - S779080 - GYGITALIAN1',
    body: [
      'Tu reserva ha sido cancelada.',
      'Número de referencia', 'GYGITALIAN1',
      'Idioma del tour', 'Italiano (Live tour guide)'
    ].join('\n')
  },
  // Viator French-language tour confirmation.
  viatorFrench: {
    subject: 'New Booking for Fri, Jul 24, 2026 (#BR-1422956850)',
    body: [
      'You have a new reservation for Complete Barcelona Walking Tour.',
      'Booking Reference: BR-1422956850',
      'Travel Date: Fri, Jul 24, 2026',
      'Lead Traveler Name: Pierre Dupont',
      'Travelers: 3 Adults',
      'Tour Grade: French Tour 17:00',
      'Tour Grade Code: TG3~17:00',
      'Tour Language: French - Guide',
      'Net Rate: EUR €70,00',
      'Phone: +33612345678'
    ].join('\n')
  }
};

// Run every fixture through its parser and log PASS/FAIL per assertion. The
// acceptance test for the parsers — run it from the editor after touching any
// parser or adding a fixture.
function testBookingParsers() {
  resetRunCaches_();
  let pass = 0, fail = 0;
  const check = (label, cond, got) => {
    if (cond) { pass++; console.log('PASS  ' + label); }
    else { fail++; console.log('FAIL  ' + label + '  (got: ' + JSON.stringify(got) + ')'); }
  };

  // GYG Spanish confirmation with children
  let f = RNR_FIXTURES_.gygEsChildren;
  let b = parseGygMessage_(makeFakeMsg_(f.subject, f.body), 'confirm');
  check('GYG ES: parses', !!b, b);
  if (b) {
    check('GYG ES: booking id', b.bookingId === 'GYGWZARHZ63W', b.bookingId);
    check('GYG ES: 3 adults (not 4)', b.guests === 3, b.guests);
    check('GYG ES: 1 child parsed', b.children === 1, b.children);
    check('GYG ES: notes say child', /1 child/.test(b.notes), b.notes);
    check('GYG ES: name', b.name === 'Fabiola Gardi', b.name);
    check('GYG ES: tour language English (not customer Italian)', b.language === 'English', b.language);
    check('GYG ES: income 54.90*0.75', Math.abs(b.income - 41.18) < 0.02, b.income);
    check('GYG ES: date Jul 20 2026', b.dateKey === '2026-07-20', b.dateKey);
    check('GYG ES: time 11:00 AM', b.time === '11:00 AM', b.time);
    check('GYG ES: valid', isValidBooking_(b), b);
  }

  // GYG private
  f = RNR_FIXTURES_.gygEsPrivate;
  b = parseGygMessage_(makeFakeMsg_(f.subject, f.body), 'confirm');
  check('GYG priv: parses', !!b, b);
  if (b) {
    check('GYG priv: 5 personas -> 5 adults', b.guests === 5, b.guests);
    check('GYG priv: Private note', /Private/.test(b.notes), b.notes);
    check('GYG priv: no children', b.children === 0, b.children);
    check('GYG priv: income 133.30*0.75', Math.abs(b.income - 99.98) < 0.02, b.income);
  }

  // Viator private product
  f = RNR_FIXTURES_.viatorPrivate;
  b = parseViatorMessage_(makeFakeMsg_(f.subject, f.body), 'confirm');
  check('Viator priv: parses', !!b, b);
  if (b) {
    check('Viator priv: id', b.bookingId === 'BR-1422956849', b.bookingId);
    check('Viator priv: 4 adults', b.guests === 4, b.guests);
    check('Viator priv: Private note', /Private/.test(b.notes), b.notes);
    check('Viator priv: German', b.language === 'German', b.language);
    check('Viator priv: time 11:00 AM', b.time === '11:00 AM', b.time);
    check('Viator priv: net 93.50', Math.abs(b.income - 93.5) < 0.01, b.income);
  }

  // Viator adults + children
  f = RNR_FIXTURES_.viatorChildren;
  b = parseViatorMessage_(makeFakeMsg_(f.subject, f.body), 'confirm');
  check('Viator kids: parses', !!b, b);
  if (b) {
    check('Viator kids: 2 adults', b.guests === 2, b.guests);
    check('Viator kids: 3 children', b.children === 3, b.children);
    check('Viator kids: notes', /3 children/.test(b.notes), b.notes);
    check('Viator kids: income unchanged by children', Math.abs(b.income - 95.6) < 0.01, b.income);
  }

  // The Gmail plain-body (*bold*) flavour must parse identically to HTML.
  f = RNR_FIXTURES_.gygPlainBodyChildren;
  b = parseGygMessage_(makeFakeMsg_(f.subject, f.body), 'confirm');
  check('GYG plain-body: parses', !!b, b);
  if (b) {
    check('GYG plain-body: 3 adults (was 1 — the bug)', b.guests === 3, b.guests);
    check('GYG plain-body: 1 child recorded', b.children === 1, b.children);
    check('GYG plain-body: notes mention child', /1 child/.test(b.notes), b.notes);
    check('GYG plain-body: name with diacritics', b.name === 'Katarzyna Świstak', b.name);
    check('GYG plain-body: income 54.90*0.75', Math.abs(b.income - 41.18) < 0.02, b.income);
  }

  f = RNR_FIXTURES_.gygPlainBodyPrivate;
  b = parseGygMessage_(makeFakeMsg_(f.subject, f.body), 'confirm');
  check('GYG plain-body private: parses', !!b, b);
  if (b) {
    check('GYG plain-body private: 5 guests (was 1 — the bug)', b.guests === 5, b.guests);
    check('GYG plain-body private: Private note', /Private/.test(b.notes), b.notes);
    check('GYG plain-body private: no children', b.children === 0, b.children);
    check('GYG plain-body private: income 133.30*0.75', Math.abs(b.income - 99.98) < 0.02, b.income);
  }

  // A customer email inline with the name must be stripped so the Name column holds
  // only the person's name.
  f = RNR_FIXTURES_.gygInlineCustomerEmail;
  b = parseGygMessage_(makeFakeMsg_(f.subject, f.body), 'confirm');
  check('GYG inline email: parses', !!b, b);
  if (b) {
    check('GYG inline email: name only (no email/labels)', b.name === 'Daleska Miclos', b.name);
    check('GYG inline email: name carries no @ or customer-', !/@|customer-/i.test(b.name), b.name);
    check('GYG inline email: booking id', b.bookingId === 'GYG996ZAK7R7', b.bookingId);
  }

  // Italian tour: parses, routes to Italian Tours, does NOT fall back to English.
  f = RNR_FIXTURES_.gygItalian;
  b = parseGygMessage_(makeFakeMsg_(f.subject, f.body), 'confirm');
  check('GYG Italian: parses', !!b, b);
  if (b) {
    check('GYG Italian: language Italian (not English)', b.language === 'Italian', b.language);
    check('GYG Italian: routes to Italian Tours', languageToSheet_(b.language) === RNR.SHEETS.ITALIAN, languageToSheet_(b.language));
    check('GYG Italian: 2 adults', b.guests === 2, b.guests);
  }
  // Italian cancellation overrides / is rejected in confirm mode.
  f = RNR_FIXTURES_.gygItalianCancel;
  check('GYG Italian cancel: rejected in confirm mode',
    parseGygMessage_(makeFakeMsg_(f.subject, f.body), 'confirm') === null, 'not null');
  const bItCancel = parseGygMessage_(makeFakeMsg_(f.subject, f.body), 'cancel');
  check('GYG Italian cancel: parsed in cancel mode with isCancellation', !!bItCancel && bItCancel.isCancellation === true, bItCancel);

  // French tour (Viator): parses, routes to French Tours, no English fallback.
  f = RNR_FIXTURES_.viatorFrench;
  b = parseViatorMessage_(makeFakeMsg_(f.subject, f.body), 'confirm');
  check('Viator French: parses', !!b, b);
  if (b) {
    check('Viator French: language French (not English)', b.language === 'French', b.language);
    check('Viator French: routes to French Tours', languageToSheet_(b.language) === RNR.SHEETS.FRENCH, languageToSheet_(b.language));
    check('Viator French: 3 adults', b.guests === 3, b.guests);
  }

  // Language routing units (recognition, regression, unsupported, no fallback).
  check('lang: normalizeLanguage_ Italiano -> Italian', normalizeLanguage_('Italiano (Live tour guide)') === 'Italian', normalizeLanguage_('Italiano (Live tour guide)'));
  check('lang: normalizeLanguage_ Français -> French', normalizeLanguage_('Français') === 'French', normalizeLanguage_('Français'));
  check('lang: normalizeLanguage_ Italian NOT English (no fallback)', normalizeLanguage_('Italian') !== 'English', normalizeLanguage_('Italian'));
  check('lang: normalizeLanguage_ French NOT English (no fallback)', normalizeLanguage_('French') !== 'English', normalizeLanguage_('French'));
  check('lang: regression EN/DE/ES', normalizeLanguage_('Inglés') === 'English' && normalizeLanguage_('Deutsch') === 'German' && normalizeLanguage_('Español') === 'Spanish', 'regression');
  check('lang: unsupported -> English (documented default)', normalizeLanguage_('Klingon') === 'English', normalizeLanguage_('Klingon'));
  check('lang: sheetToLanguage_ round-trips IT/FR', sheetToLanguage_(RNR.SHEETS.ITALIAN) === 'Italian' && sheetToLanguage_(RNR.SHEETS.FRENCH) === 'French', 'roundtrip');

  // Footer noise ("actualizaciones") must NOT flip a confirmation to modify
  f = RNR_FIXTURES_.gygEsChildren;
  b = parseGygMessage_(makeFakeMsg_(f.subject,
        f.body + '\nPuede recibir actualizaciones y novedades en su correo.'), 'confirm');
  check('GYG ES: footer "actualizaciones" still parses as confirmation', !!b && b.bookingId === 'GYGWZARHZ63W', b);

  // Cancellation always wins over confirmation (classification level)
  const cancelTxt = f.body + '\nThe following booking has been cancelled.';
  const bc = parseViatorMessage_(makeFakeMsg_('Cancelled Booking: Mon, Aug 3, 2026', cancelTxt), 'confirm');
  check('Viator: cancel text rejected in confirm mode', bc === null, bc);

  // cleanPersonName_ unit checks — the shared cleaner used by every parser.
  check('cleanName: strips GYG inline email',
    cleanPersonName_('Georgi Nikolov Gitsov customer-zft@reply.getyourguide.com Teléfono: +359 Idioma: English') === 'Georgi Nikolov Gitsov',
    cleanPersonName_('Georgi Nikolov Gitsov customer-zft@reply.getyourguide.com Teléfono: +359 Idioma: English'));
  check('cleanName: strips trailing labels without email',
    cleanPersonName_('Jean-Pierre Dupont Phone: +33 1') === 'Jean-Pierre Dupont',
    cleanPersonName_('Jean-Pierre Dupont Phone: +33 1'));
  check('cleanName: leaves a clean name untouched',
    cleanPersonName_('Katarzyna Świstak') === 'Katarzyna Świstak',
    cleanPersonName_('Katarzyna Świstak'));

  console.log('---------------------------------');
  console.log('RESULT: ' + pass + ' passed, ' + fail + ' failed');
  return fail === 0;
}


/******************************************************
 * 28B. INVARIANT CHECKS
 *
 * Enforced facts, verified on every audit run:
 *   I1  one booking id -> at most one active row (across ALL language tabs)
 *   I2  a booking with a cancellation email is not active
 *   I3  a completed tour (start + 2h) is not in the active tabs
 *   I4  every active row has name, date, time, source, booking id
 * Violations are logged (deduped) — they never throw.
 ******************************************************/

// Verify the enforced facts (I1–I5) on every active row and log any violation
// (deduped), never throwing. This is the run's self-check: a duplicate id, a
// completed or cancelled row still active, a row missing an essential field, or a
// contaminated name all surface here so a silent data problem becomes visible.
function checkInvariants_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const seenIds = {};
    const problems = [];

    activeSheetNames_().forEach(sheetName => {
      const sh = ss.getSheetByName(sheetName);
      if (!sh || sh.getLastRow() < 2) return;
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
      rows.forEach((row, i) => {
        const b = rowToBooking_(row, sheetName);
        const where = sheetName + ' row ' + (i + 2);

        if (!b.name || !b.bookingId || !b.date || !b.time || !b.source) {
          problems.push('I4 invalid row (' + where + '): missing ' +
            [!b.name && 'name', !b.bookingId && 'booking id', !b.date && 'date',
             !b.time && 'time', !b.source && 'source'].filter(Boolean).join(', '));
          return;
        }
        // I5: a name that still holds an email / "customer-" token / URL means a
        // parser let contamination through (checked on the RAW cell, since
        // rowToBooking_ cleans on read). Catches the class of bug regardless of
        // which OTA template caused it.
        const rawName = String(row[0] || '');
        if (/@|customer-|https?:\/\//i.test(rawName)) {
          problems.push('I5 contaminated name (' + where + '): ' + rawName.slice(0, 60));
        }
        const idKey = b.source + '|' + normalizeId_(b.bookingId);
        if (seenIds[idKey]) {
          problems.push('I1 duplicate active booking ' + b.bookingId + ' (' +
            seenIds[idKey] + ' AND ' + where + ')');
        } else {
          seenIds[idKey] = where;
        }
        if (isCompleted_(b)) {
          problems.push('I3 completed tour still active (' + where + '): ' +
            b.bookingId + ' ' + b.dateKey + ' ' + b.time);
        }
        if (isBookingCancelledByEmail_(b)) {
          problems.push('I2 cancelled booking still active (' + where + '): ' + b.bookingId);
        }
      });
    });

    problems.forEach(p => logError_('INVARIANT ' + p.slice(0, 2), p, ''));
    if (problems.length) console.log('Invariant violations: ' + problems.length);
    return problems.length;
  } catch (e) {
    console.log('checkInvariants_: ' + e);
    return -1;
  }
}


/******************************************************
 * 29. MANAGER DIAGNOSIS + FORCE TOOLS
 *
 * systemStatus()            -> full health report in the execution log
 * forceProcessEverythingNow() -> full audit re-read + status report
 * testInternalAlertEmail()  -> proves this script can send email
 ******************************************************/

// One-stop health report. Run from the editor and read the Execution log: it probes
// Gmail read access (the daily quota), the project timezone, the remaining email
// quota, unprocessed threads per label, installed triggers, and the newest Errors
// rows — the first thing to run when something seems stuck.
function systemStatus() {
  const lines = [];
  resetRunCaches_();
  RNR_SKIP_PROCESSED_ = true;

  // 1. Gmail read probe (fails loudly when the daily read quota is exhausted)
  try {
    const label = GmailApp.getUserLabelByName(RNR.LABELS.GYG_CONFIRM);
    const t = label ? label.getThreads(0, 1) : [];
    if (t.length) getBestMessageText_(t[0].getMessages()[0]);
    lines.push('Gmail read access: OK');
  } catch (e) {
    lines.push('Gmail read access: FAILING -> ' + e +
      '  (usually the daily Gmail quota; it recovers within 24h and unprocessed mail is retried automatically)');
  }

  // 1b. Project timezone (all date math assumes Europe/Madrid)
  try {
    const tz = Session.getScriptTimeZone();
    if (tz !== 'Europe/Madrid') {
      lines.push('WARNING: script timezone is ' + tz + ' — must be Europe/Madrid ' +
        '(Apps Script > Project Settings). Dates/cutoffs will be wrong until fixed.');
    } else {
      lines.push('Timezone: Europe/Madrid OK');
    }
  } catch (e) { /* ignore */ }

  // 2. Email quota
  try { lines.push('Emails this script can still send today: ' + MailApp.getRemainingDailyQuota()); }
  catch (e) { lines.push('Email quota check failed: ' + e); }

  // 3. Unprocessed threads per label (newest 30 per label)
  sourceConfigs_().forEach(cfg => {
    [['confirm', cfg.confirm], ['modify', cfg.modify], ['cancel', cfg.cancel]].forEach(pair => {
      const labelName = pair[1];
      if (!labelName) return;
      try {
        const label = GmailApp.getUserLabelByName(labelName);
        if (!label) { lines.push(labelName + ': LABEL MISSING IN GMAIL'); return; }
        const threads = label.getThreads(0, 30) || [];
        const un = threads.filter(t => !threadHasProcessedLabel_(t)).length;
        if (un) lines.push(labelName + ': ' + un + ' unprocessed (of newest ' + threads.length + ')');
      } catch (e) {
        lines.push(labelName + ': read failed -> ' + e);
      }
    });
  });

  // 4. Triggers
  try {
    const fns = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
    lines.push('Triggers installed here: ' + (fns.join(', ') || 'NONE'));
    if (fns.indexOf('runBookingSystem') === -1) lines.push('WARNING: runBookingSystem has NO trigger');
    if (fns.indexOf('runBookingAudit') === -1) lines.push('WARNING: runBookingAudit has NO trigger');
  } catch (e) { lines.push('Trigger check failed: ' + e); }

  // 5. Newest error rows
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RNR.SHEETS.ERRORS);
    if (sh && sh.getLastRow() > 1) {
      const n = Math.min(5, sh.getLastRow() - 1);
      const v = sh.getRange(2, 1, n, 3).getDisplayValues();   // newest-on-top: first n rows after the header
      lines.push('Newest Errors rows:');
      v.forEach(r => lines.push('   ' + r[0] + ' | ' + r[1] + ' | ' + String(r[2]).slice(0, 140)));
    } else {
      lines.push('Errors tab: empty');
    }
  } catch (e) { lines.push('Errors read failed: ' + e); }

  lines.forEach(l => console.log(l));
  return lines.join('\n');
}

// Force button: re-read EVERY labelled thread (Processed included), repair sheet
// state, then print the status report. Idempotent and safe any time — use it when
// you see mail without Processed, or a missing/duplicated booking.
function forceProcessEverythingNow() {
  runBookingAudit();
  return systemStatus();
}

// Recovery: reprocess ONE booking. Set DEBUG_BOOKING_ID (section 31), then run this.
// It strips the Processed label from that booking's threads (bounded search by id)
// and runs one fast pass so the normal pipeline re-reads exactly those threads.
// Never touches unread state, never mass-restores mail.
function reprocessBookingById() {
  const wanted = normalizeId_(DEBUG_BOOKING_ID);
  if (!wanted) { console.log('Set DEBUG_BOOKING_ID first (section 31).'); return; }

  resetRunCaches_();
  let stripped = 0;
  sourceConfigs_().forEach(cfg => {
    [cfg.confirm, cfg.modify, cfg.cancel].forEach(labelName => {
      if (!labelName) return;
      try {
        const threads = GmailApp.search(searchTokenForLabel_(labelName) + ' "' + wanted + '"', 0, 10) || [];
        threads.forEach(t => { safeRemoveLabel_(t, RNR.LABELS.PROCESSED); stripped++; });
      } catch (e) { console.log('reprocess search ' + labelName + ': ' + e); }
    });
  });
  console.log('Processed label removed from ' + stripped + ' thread(s) for ' + wanted +
              '. Running one fast pass now...');
  runBookingSystem({ force: true });   // manual reprocess must run regardless of the poll window
  console.log('Done. Check the result with debugBooking if needed.');
}


// Send a test email to management to prove this script can send mail at all.
function testInternalAlertEmail() {
  MailApp.sendEmail({
    to: RNR.INTERNAL_ALERT_TO,
    subject: 'R&R test email — booking system',
    body: 'If you can read this, the booking script CAN send email. Sent: ' + new Date()
  });
  console.log('Sent. Remaining daily email quota: ' + MailApp.getRemainingDailyQuota());
}


/******************************************************
 * 30. INBOX BACKFILL
 ******************************************************/

// One-off repair for the inbox-as-live-list policy: the inbox should hold every
// upcoming tour's thread. This walks every Confirmations and Modifications label,
// works out each thread's tour date, and moves it back to the inbox when the tour
// has not finished yet. Cancelled threads are never resurrected, and a thread
// already in the inbox is left alone. Run from the editor; safe to re-run.
function restoreUpcomingThreadsToInbox() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { console.log('Another run is active; try again in a minute.'); return; }

  RNR_RUN_STARTED_AT_ = Date.now();
  resetRunCaches_();
  RNR_SKIP_PROCESSED_ = false;      // walk EVERYTHING, processed included

  let restored = 0, checked = 0, skippedDone = 0, errors = 0;
  const restoredList = [];

  try {
    sourceConfigs_().forEach(cfg => {
      [cfg.confirm, cfg.modify].filter(Boolean).forEach(labelName => {
        if (!runHasTimeLeft_()) return;
        const label = getLabel_(labelName);
        if (!label) return;

        const threads = label.getThreads(0, RNR.MAX_THREADS_AUDIT) || [];
        threads.forEach(thread => {
          if (!runHasTimeLeft_()) return;
          checked++;
          try {
            // Never resurrect a cancelled booking's thread.
            if (threadHasLabel_(thread, cfg.cancel)) return;
            if (thread.isInInbox()) return;                 // already visible

            if (threadTourIsUpcoming_(thread, cfg.source)) {
              thread.moveToInbox();
              restored++;
              if (restoredList.length < 40) {
                restoredList.push(thread.getFirstMessageSubject() || '(no subject)');
              }
            } else {
              skippedDone++;
            }
          } catch (e) {
            errors++;
            console.log('restore skip: ' + e);
          }
        });
      });
    });
  } catch (err) {
    logError_('restoreUpcomingThreadsToInbox', err, '');
  } finally {
    lock.releaseLock();
  }

  console.log('Threads checked: ' + checked);
  console.log('Restored to inbox (upcoming tours): ' + restored);
  console.log('Left archived (tour already finished): ' + skippedDone);
  console.log('Errors: ' + errors);
  if (restoredList.length) {
    console.log('--- restored ---');
    restoredList.forEach(s => console.log('  ' + s));
    if (restored > restoredList.length) console.log('  ...and ' + (restored - restoredList.length) + ' more');
  }
  return restored;
}

// True when a thread's tour has NOT finished yet. Tries the parsed bookings first,
// then the subject/body date fallback. An unreadable date is treated as upcoming,
// so the backfill never hides something it couldn't read.
function threadTourIsUpcoming_(thread, source) {
  try {
    const bookings = uniqueBookings_(parseThread_(thread, source, 'any')).filter(isValidBooking_);
    if (bookings.length) return bookings.some(b => !isCompleted_(b));

    const d = extractTourDateFromThread_(thread);
    if (!d) return true;                       // unreadable -> show it
    const t = extractTourTimeFromThread_(thread) || RNR.DEFAULT_TIME;
    return !isCompleted_(normalizeBooking_({
      name: 'x', bookingId: 'x', date: d, time: t,
      language: RNR.LANGUAGE.ENGLISH, source,
      hasExplicitDate: true, hasExplicitTime: true
    }));
  } catch (e) {
    return true;                               // on doubt, show it
  }
}


/******************************************************
 * 31. SINGLE-BOOKING DIAGNOSIS + FORCE REPAIR
 *
 * Use these when a row on the sheet does not match the email.
 *
 *   debugBooking('GYG996ZFRKQ9')   -> prints EXACTLY what the script reads
 *                                     and parses for that booking.
 *   reparseActiveRowsFromEmail()   -> re-reads every active row's own
 *                                     confirmation email and rewrites the
 *                                     row. Fixes historical rows in one go.
 ******************************************************/

// Default id for the editor-run tools below (debugBooking / reprocessBookingById):
// edit it, then run, since the editor can't pass a function argument.
const DEBUG_BOOKING_ID = 'GYG996ZFRKQ9';

// Print the full parsing story for ONE booking id. Read the Execution log top to
// bottom: which label the thread sits under, which body flavour was chosen and why,
// the exact participants window the parser saw, and the final parsed booking versus
// the current sheet row. The fastest way to tell a parser bug from a "never
// re-processed" one.
function debugBooking(bookingId) {
  const wanted = normalizeId_(bookingId || DEBUG_BOOKING_ID);
  if (!wanted) { console.log('Set DEBUG_BOOKING_ID at the top of section 31, then run again.'); return; }

  resetRunCaches_();
  RNR_SKIP_PROCESSED_ = false;
  let found = 0;

  sourceConfigs_().forEach(cfg => {
    [['CONFIRM', cfg.confirm], ['MODIFY', cfg.modify], ['CANCEL', cfg.cancel]].forEach(pair => {
      const kind = pair[0], labelName = pair[1];
      if (!labelName) return;
      const label = getLabel_(labelName);
      if (!label) return;

      (label.getThreads(0, RNR.MAX_THREADS_AUDIT) || []).forEach(thread => {
        const subject = thread.getFirstMessageSubject() || '';
        thread.getMessages().forEach(msg => {
          let html = '', plain = '';
          try { html = htmlToText_(msg.getBody() || ''); } catch (e) { html = '(html read failed: ' + e + ')'; }
          try { plain = String(msg.getPlainBody() || '').trim(); } catch (e) { plain = '(plain read failed: ' + e + ')'; }
          const chosen = pickBestBody_(html, plain);
          const full = subject + '\n' + chosen;
          if (full.toUpperCase().indexOf(wanted) === -1) return;

          found++;
          console.log('\n==================================================');
          console.log('FOUND under: ' + labelName + '  (' + kind + ')');
          console.log('Subject    : ' + subject);
          console.log('In inbox   : ' + thread.isInInbox() + '   | Processed label: ' + threadHasProcessedLabel_(thread));
          console.log('Body sizes : html=' + html.length + ' chars, plain=' + plain.length + ' chars');
          console.log('Body used  : ' + (chosen === html.replace(/\*+/g, '') ? 'HTML' : 'PLAIN') +
                      ' (whichever contained the participants block)');

          // The exact window the participant parser works on.
          const lines = String(chosen).split('\n').map(l => l.trim());
          let idx = -1;
          for (let i = 0; i < lines.length; i++) {
            if (/^(N[uú]mero de participantes|Participantes|Participants?|Number of participants|Travelers?:|Travellers?:)/i.test(lines[i])) { idx = i; break; }
          }
          if (idx === -1) {
            console.log('PARTICIPANTS BLOCK: *** NOT FOUND *** — this is why the guest count is wrong.');
            console.log('First 40 lines of the text actually parsed:');
            lines.slice(0, 40).forEach((l, i) => console.log('   ' + i + ': [' + l + ']'));
          } else {
            console.log('Participants window (what the parser sees):');
            lines.slice(idx, idx + 6).forEach((l, i) => console.log('   ' + (idx + i) + ': [' + l + ']'));
            console.log('participantCounts_ -> ' + JSON.stringify(participantCounts_(lines.slice(idx, idx + 6).join('\n'))));
          }

          if (cfg.source === RNR.SOURCE.GYG) {
            console.log('gygParticipants_   -> ' + JSON.stringify(gygParticipants_(full)));
            console.log('gygGuests_ (legacy)-> ' + gygGuests_(full));
          }

          const parsed = parseThread_(thread, cfg.source, 'any')
            .filter(b => normalizeId_(b.bookingId) === wanted)[0];
          console.log('PARSED BOOKING     -> ' + JSON.stringify(parsed, null, 2));

          const row = findActiveBookingById_(cfg.source, wanted);
          console.log('CURRENT SHEET ROW  -> ' + (row ? JSON.stringify({
            name: row.name, guests: row.guests, children: row.children,
            notes: row.notes, date: row.dateKey, time: row.time
          }) : '(no active row)'));
          if (parsed && row && Number(parsed.guests) !== Number(row.guests)) {
            console.log('>>> MISMATCH: email says ' + parsed.guests + ' guests, sheet says ' + row.guests +
                        '. Run reparseActiveRowsFromEmail() to rewrite the sheet from the emails.');
          }
        });
      });
    });
  });

  if (!found) console.log('No thread found containing ' + wanted + ' under any RNR label.');
}


// Re-read every active booking row's own confirmation email and rewrite the row
// from it — use after a parser fix so historical rows pick up the correction at
// once. Idempotent: rows are updated in place (never duplicated), and
// cancelled/completed bookings are left untouched.
function reparseActiveRowsFromEmail() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { console.log('Another run is active; try again in a minute.'); return; }

  RNR_RUN_STARTED_AT_ = Date.now();
  resetRunCaches_();
  RNR_SKIP_PROCESSED_ = false;   // read everything, Processed included

  let checked = 0, fixed = 0, unchanged = 0, noEmail = 0;
  const changes = [];

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // Index every confirmation booking once (source|id -> parsed booking).
    const cache = getConfirmationCache_();

    activeSheetNames_().forEach(sheetName => {
      const sh = ss.getSheetByName(sheetName);
      if (!sh || sh.getLastRow() < 2) return;

      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
      rows.forEach((row, i) => {
        const current = rowToBooking_(row, sheetName);
        if (!current.bookingId || !current.source) return;
        checked++;

        const parsed = cache.get(current.source + '|' + normalizeId_(current.bookingId));
        if (!parsed) { noEmail++; return; }

        const newGuests = Number(parsed.guests || 0);
        const newChildren = Number(parsed.children || 0);
        const newNotes = String(parsed.notes || '');

        // Only rewrite when the email genuinely disagrees with the sheet.
        const differs = newGuests !== Number(current.guests) ||
                        newChildren !== Number(current.children) ||
                        (newNotes && newNotes !== String(current.notes || ''));
        if (!differs) { unchanged++; return; }

        // Preserve any manual note a manager typed (e.g. "Moved to 21 ...").
        const manualNote = String(current.notes || '')
          .split(' · ')
          .filter(part => !/^Private$/i.test(part) && !/\d+\s*(child|infant)/i.test(part))
          .join(' · ');
        const mergedNotes = [newNotes, manualNote].filter(Boolean).join(' · ');

        const updated = normalizeBooking_({
          name: current.name || parsed.name,
          phone: current.phone || parsed.phone,
          guests: newGuests,
          children: newChildren,
          infants: Number(parsed.infants || 0),
          date: current.date,           // keep the sheet's date/time: a
          time: current.time,           // modification may have moved it
          language: current.language,
          source: current.source,
          income: Number(parsed.income || current.income || 0),
          bookingId: current.bookingId,
          notes: mergedNotes,
          hasExplicitGuests: true, hasExplicitDate: true,
          hasExplicitTime: true, hasExplicitIncome: true
        });

        writeBookingRow_(sh, i + 2, updated);
        fixed++;
        changes.push(current.bookingId + ' (' + current.name + '): guests ' +
                     current.guests + ' -> ' + newGuests +
                     (newChildren ? ', children ' + newChildren : '') );
      });
    });
  } catch (err) {
    logError_('reparseActiveRowsFromEmail', err, '');
    console.log(String(err && err.stack ? err.stack : err));
  } finally {
    lock.releaseLock();
  }

  console.log('Active rows checked      : ' + checked);
  console.log('Rows corrected from email: ' + fixed);
  console.log('Already correct          : ' + unchanged);
  console.log('No confirmation email found (left alone): ' + noEmail);
  if (changes.length) {
    console.log('--- corrections ---');
    changes.forEach(c => console.log('  ' + c));
  }
  // The portal reads the Portal Feed, NOT the BookingSheet — so a sheet correction is
  // invisible until the feed is rebuilt. Always rebuild it here so a reparse propagates
  // all the way to the portal in one run (idempotent; also covers the case where an
  // earlier reparse already fixed the sheet but the feed stayed stale).
  if (checked) safeRebuildPortalFeed_();
  // Return a summary (not just the count) so the admin-run endpoint can report
  // exactly which rows it corrected — e.g. "GYG… : guests 1 -> 3".
  return { fixed: fixed, checked: checked, unchanged: unchanged, noEmail: noEmail, changes: changes, feedRebuilt: !!checked };
}

// One-off (run from the editor): re-tag any active booking whose GetYourGuide email
// now parses to a different GYG-family source than the row shows — e.g. an existing
// "3-in-1 Tour" row still tagged "GetYourGuide" becomes "GYG". Only re-labels WITHIN
// the GYG family and touches ONLY the Source cell, never another OTA and never a
// manager's other edits. Run it after deploying a new GYG product tag so existing
// rows catch up; new bookings are already tagged by the parser. Idempotent.
function retagGygProductsNow() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { console.log('Another run is active; try again in a minute.'); return 0; }
  RNR_RUN_STARTED_AT_ = Date.now();
  resetRunCaches_();
  RNR_SKIP_PROCESSED_ = false;           // read every confirmation, Processed included

  const GYG_FAMILY = [RNR.SOURCE.GYG, RNR.SOURCE.GYG2, RNR.SOURCE.SF_EXT];
  const SOURCE_COL = RNR.ACTIVE_HEADERS.indexOf('Source') + 1;   // 1-based; 'Source' is col F
  let fixed = 0; const changes = [];
  try {
    if (SOURCE_COL < 1) throw new Error('Source column not found in ACTIVE_HEADERS');
    // Correct source per booking id, from the freshly parsed confirmation emails
    // (the parser now returns GYG for the 3-in-1 tour). The cache VALUE carries the
    // correctly-parsed source even though it is keyed by the config source.
    const cache = getConfirmationCache_();
    const correctById = {};
    cache.forEach(function (bk) {
      const id = normalizeId_(bk.bookingId);
      if (id && GYG_FAMILY.indexOf(bk.source) !== -1) correctById[id] = bk.source;
    });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    activeSheetNames_().forEach(function (sheetName) {
      const sh = ss.getSheetByName(sheetName);
      if (!sh || sh.getLastRow() < 2) return;
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
      rows.forEach(function (row, i) {
        const cur = rowToBooking_(row, sheetName);
        const id = normalizeId_(cur.bookingId);
        if (!id) return;
        const correct = correctById[id];
        // Only re-tag a GYG-family row to a different GYG-family source.
        if (correct && cur.source !== correct && GYG_FAMILY.indexOf(cur.source) !== -1) {
          reconcileSourceCell_(sh, i + 2, correct);
          fixed++; changes.push(cur.bookingId + ' [' + sheetName + '] ' + cur.source + ' -> ' + correct);
        }
      });
    });

    if (fixed) safeRebuildPortalFeed_();   // so the portal shows the new source
    console.log('Re-tagged ' + fixed + ' GYG booking(s).');
    changes.forEach(c => console.log('  ' + c));
  } catch (e) {
    logError_('retagGygProductsNow', e, '');
    console.log(String(e && e.stack ? e.stack : e));
  } finally {
    lock.releaseLock();
  }
  return fixed;
}


