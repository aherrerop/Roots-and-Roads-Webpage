/**
 * check-cross-project.js — guard against SILENT DRIFT of the constants/logic that are
 * DUPLICATED across the two Apps Script projects (booking + control).
 *
 * Why this exists: the normal test runner loads each project as its OWN suite (they both
 * define functions like `fullTourCount_`, so they can't share one process). That means a
 * value edited in one project but forgotten in the other would NOT fail any test — and some
 * of those values must agree or the system misbehaves silently (e.g. the capacity email and
 * the portal's red "Full" outline would disagree). This lint reads both files as text and
 * asserts the shared pieces still match. Wired into `pretest`, so it runs on every `npm test`.
 *
 * Add a row to CHECKS below whenever you duplicate a constant/function across the projects.
 */
'use strict';
const fs = require('fs');
const path = require('path');

const CONTROL = path.join(__dirname, '..', 'apps-script', 'control', 'guidePortal.gs');
const BOOKING = path.join(__dirname, '..', 'apps-script', 'booking', 'bookingList_v2.gs');
const control = fs.readFileSync(CONTROL, 'utf8');
const booking = fs.readFileSync(BOOKING, 'utf8');

// Pull `function name_(...) { ... }` and return its body with whitespace collapsed, so two
// copies compare equal regardless of indentation / line endings.
function fnBody(src, name) {
  const re = new RegExp('function\\s+' + name + '\\s*\\([^)]*\\)\\s*\\{([\\s\\S]*?)\\n\\}', 'm');
  const m = src.match(re);
  return m ? m[1].replace(/\/\/.*$/gm, '').replace(/\s+/g, ' ').trim() : null;
}
// Pull the first `KEY: <number>` or `KEY = <number>`.
function num(src, key) {
  const m = src.match(new RegExp(key + '\\s*[:=]\\s*(\\d+)'));
  return m ? Number(m[1]) : null;
}

let fails = 0;
function check(name, ok, detail) {
  console.log((ok ? 'PASS  ' : 'FAIL  ') + name + (detail ? '  —  ' + detail : ''));
  if (!ok) fails++;
}

// 1) fullTourCount_ MUST be byte-identical: the capacity-alert email (booking) and the
//    portal red-outline (control) both use it; drift = they silently disagree.
const cCount = fnBody(control, 'fullTourCount_');
const bCount = fnBody(booking, 'fullTourCount_');
check('fullTourCount_ identical across projects',
  !!cCount && cCount === bCount,
  cCount === bCount ? cCount : ('control=[' + cCount + '] booking=[' + bCount + ']'));

// 2) The "tour is full" cap must match (control PORTAL vs booking RNR).
const cThresh = num(control, 'TOUR_FULL_THRESHOLD');
const bThresh = num(booking, 'TOUR_FULL_THRESHOLD');
check('TOUR_FULL_THRESHOLD matches', cThresh != null && cThresh === bThresh,
  'control=' + cThresh + ' booking=' + bThresh);

// 3) The feed horizon the booking project writes must cover the window the portal reads.
const cUpcoming = num(control, 'UPCOMING_DAYS');
const bFeedDays = num(booking, 'PORTAL_FEED_DAYS');
check('feed horizon covers portal window (PORTAL_FEED_DAYS >= UPCOMING_DAYS)',
  cUpcoming != null && bFeedDays != null && bFeedDays >= cUpcoming,
  'UPCOMING_DAYS=' + cUpcoming + ' PORTAL_FEED_DAYS=' + bFeedDays);

// 4) The past-history window the manager View shows must match the snapshot the booking
//    project keeps (control HISTORY_DAYS vs booking PAST_FEED_DAYS).
const cHist = num(control, 'HISTORY_DAYS');
const bPast = num(booking, 'PAST_FEED_DAYS');
check('history window matches (HISTORY_DAYS == PAST_FEED_DAYS)',
  cHist != null && cHist === bPast, 'HISTORY_DAYS=' + cHist + ' PAST_FEED_DAYS=' + bPast);

// 5) portalFeedSig_ (the cross-account new-booking stamp) must use the SAME recipe on both
//    sides: sorted booking ids -> MD5 -> "<count>:<hash>". (Fail-safe if it drifts — it just
//    forces the fresh path — but a match keeps the fast path working, so flag drift early.)
const cSig = fnBody(control, 'portalFeedSig_');
const bSig = fnBody(booking, 'portalFeedSig_');
const sigRecipe = s => !!s && /\.sort\(\)/.test(s) && /DigestAlgorithm\.MD5/.test(s) && /ids\.length \+ ':'/.test(s);
check('portalFeedSig_ uses the same recipe (sorted ids + MD5 + "count:hash")',
  sigRecipe(cSig) && sigRecipe(bSig),
  'control=' + sigRecipe(cSig) + ' booking=' + sigRecipe(bSig));

// 6) guidesWantedFor_ MUST escalate identically on both sides: the capacity email (booking)
//    says "add a 3rd/4th guide" and the portal (control) renders that many guide rows /
//    the red outline — they must agree. Bodies differ only by the config namespace
//    (PORTAL. vs RNR.), so normalise that before comparing.
const nsNorm = s => (s ? s.replace(/\b(?:PORTAL|RNR)\./g, 'CFG.') : s);
const cWant = nsNorm(fnBody(control, 'guidesWantedFor_'));
const bWant = nsNorm(fnBody(booking, 'guidesWantedFor_'));
check('guidesWantedFor_ identical across projects (modulo PORTAL./RNR. namespace)',
  !!cWant && cWant === bWant,
  cWant === bWant ? cWant : ('control=[' + cWant + '] booking=[' + bWant + ']'));

console.log('');
if (fails) {
  console.log('CROSS-PROJECT CHECK FAILED — a value duplicated across the two projects has drifted. Fix BOTH copies.');
  process.exit(1);
}
console.log('CROSS-PROJECT CHECK PASSED.');
