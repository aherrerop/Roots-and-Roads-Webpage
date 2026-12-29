/* ============================================================
   Roots & Roads — Stripe payment backend  (STANDALONE)
   ------------------------------------------------------------
   This is a SEPARATE Google Apps Script web app. It is NOT the
   guide portal and NOT the booking project — it touches neither.
   Its only job: create Stripe "embedded checkout" sessions for the
   website, and confirm paid bookings.

   Why a backend at all: the website is static (GitHub Pages), and a
   Stripe SECRET key must never live in the browser. The browser asks
   this web app for a checkout session; the price is computed HERE.

   SETUP (done once, in the Apps Script editor → Project Settings →
   Script properties). Add these properties:
     STRIPE_SECRET_KEY     sk_test_...   (TEST key first; live later)
     RETURN_URL            https://rootsandroadsbcn.com/v2/booking-complete/
     BREVO_API_KEY         xkeysib-...   (same value as the booking project)
     BREVO_TEMPLATE_ID     <number>      (same value as the booking project)
   (Notification recipient is NOTIFY_EMAIL, set in code below. The two
    BREVO_* values are what sends the guest their confirmation email.)
   Then Deploy → New deployment → Web app → Execute as "Me",
   Access "Anyone". Copy the /exec URL into booking.js (CHECKOUT_ENDPOINT).
   ============================================================ */

// Prices are tax-inclusive and MUST match the website.
var PRICE_ADULT = 25;   // € per adult
var PRICE_CHILD = 2;    // € per child
function privateTotal_(guests) { return Math.max(180, PRICE_ADULT * guests + 30); } // floor €180

// The management inbox. A paid booking is handed to the EXISTING booking system by
// EMAIL to this address: we send the "NEW WEBSITE RESERVATION" alert (with machine
// DateKey / Time24 / Income lines) and the booking system's own parser reads it and
// writes the row — exactly like every other source. We never write its sheet, and we
// never ask for anything to be entered by hand.
var NOTIFY_EMAIL = "rootsandroadstours@gmail.com";

var STRIPE_API = "https://api.stripe.com/v1";

// ---- Partner discount codes ------------------------------------------------
// Every code shares this recognized prefix; the rest identifies the partner
// (e.g. RR0713GH2 -> partner suffix "GH2"). The discount % itself lives in the
// ledger's "Rates" tab so it can be changed without touching code.
var CODE_PREFIX = "RR0713";
var DEFAULT_DISCOUNT_PCT = 10;     // fallback ONLY if the ledger can't be read
var LEDGER_ID_PROP = "LEDGER_ID";  // the commission-ledger spreadsheet id (Script property)

function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ""; }

/* ---- One-time setup (run this once from the editor) ---------------
   It (a) pops the Google permission prompt so the web app can call
   Stripe and send mail, and (b) fills in the non-secret settings.
   You still add STRIPE_SECRET_KEY yourself (Project Settings →
   Script properties) — it must never live in code.               */
function setup() {
  var sp = PropertiesService.getScriptProperties();
  if (!sp.getProperty("RETURN_URL"))    sp.setProperty("RETURN_URL", "https://rootsandroadsbcn.com/v2/booking-complete/");
  // Make the single permission prompt also cover outbound requests to Stripe.
  try { UrlFetchApp.fetch("https://api.stripe.com/v1", { muteHttpExceptions: true }); } catch (e) {}
  return "OK — now add STRIPE_SECRET_KEY in Project Settings → Script properties.";
}

/* ---- One-time: create the commission ledger spreadsheet -----------
   Run this once from the editor (it also pops the permission prompt for
   Google Sheets). It builds a spreadsheet with four tabs:
     Rates       — editable knobs (discount %, guide cost, tax %) + the
                   partner table (Suffix | Partner | Commission %).
     Partners    — auto log of each code use whose suffix IS in the table.
     Unassigned  — auto log of each code use whose suffix is NOT in the table.
     Errors      — anything that went wrong while logging.
   The money columns are sheet FORMULAS, so changing a rate re-tallies
   everything. Returns the spreadsheet URL. Safe to re-run (won't duplicate). */
function setupCommissionLedger() {
  var sp = PropertiesService.getScriptProperties();
  var existing = sp.getProperty(LEDGER_ID_PROP);
  if (existing) {
    try { return "Ledger already exists: " + SpreadsheetApp.openById(existing).getUrl(); } catch (e) {}
  }

  var ss = SpreadsheetApp.create("Roots and Roads — Commission Ledger");

  // ---- Rates: editable knobs, then the partner table ----
  var rates = ss.getSheets()[0].setName("Rates");
  rates.getRange("A1:B4").setValues([
    ["Setting", "Value"],
    ["Website discount %", 10],
    ["Guide cost per booking (€)", 0],
    ["Tax %", 0]
  ]);
  rates.getRange("A6").setValue("PARTNERS — add one row per partner. Suffix = the part after " + CODE_PREFIX + " (e.g. GH2).");
  rates.getRange("A7:C8").setValues([
    ["Suffix", "Partner", "Commission %"],
    ["GH2", "Great Hotel 2  (example — edit or delete)", 10]
  ]);
  rates.getRange("A1:B1").setFontWeight("bold");
  rates.getRange("A6:C7").setFontWeight("bold");
  rates.setColumnWidth(1, 240); rates.setColumnWidth(2, 280);
  rates.setFrozenRows(1);

  // ---- a log tab (Partners / Unassigned): raw columns A–F are written by the
  // backend; the money columns G–N are array formulas that auto-extend. ----
  function buildLog(name) {
    var sh = ss.insertSheet(name);
    sh.getRange("A1:N1").setValues([[
      "Date", "Code", "Suffix", "Stripe ref", "Guests", "Gross €",
      "Partner", "Commission %", "Guide cost €", "Gross − Guide €", "Tax €",
      "Net (Gross − Guide − Tax) €", "Commission on gross €", "Commission on net €"
    ]]).setFontWeight("bold");
    // Extra booking columns (raw, written by the backend) — mirror the BookingSheet
    // row so a ledger line can be matched to its booking. Placed AFTER the money
    // formulas (G–N) so those are never shifted.
    sh.getRange("O1:T1").setValues([[
      "Booking ID", "Tour date", "Time", "Language", "Guest name", "Guest email"
    ]]).setFontWeight("bold");
    sh.getRange("G2").setFormula('=ARRAYFORMULA(IF(C2:C="","",IFERROR(VLOOKUP(C2:C,Rates!$A$8:$C,2,FALSE),"— not in table —")))');
    sh.getRange("H2").setFormula('=ARRAYFORMULA(IF(C2:C="","",IFERROR(VLOOKUP(C2:C,Rates!$A$8:$C,3,FALSE),0)))');
    sh.getRange("I2").setFormula('=ARRAYFORMULA(IF(F2:F="","",Rates!$B$3))');
    sh.getRange("J2").setFormula('=ARRAYFORMULA(IF(F2:F="","",F2:F-I2:I))');
    sh.getRange("K2").setFormula('=ARRAYFORMULA(IF(F2:F="","",F2:F*Rates!$B$4/100))');
    sh.getRange("L2").setFormula('=ARRAYFORMULA(IF(F2:F="","",J2:J-K2:K))');
    sh.getRange("M2").setFormula('=ARRAYFORMULA(IF(F2:F="","",F2:F*H2:H/100))');
    sh.getRange("N2").setFormula('=ARRAYFORMULA(IF(F2:F="","",L2:L*H2:H/100))');
    sh.setFrozenRows(1);
    sh.setColumnWidth(4, 230);
    return sh;
  }
  buildLog("Partners");
  buildLog("Unassigned");

  var err = ss.insertSheet("Errors");
  err.getRange("A1:D1").setValues([["Date", "Where", "Message", "Context"]]).setFontWeight("bold");
  err.setFrozenRows(1);

  sp.setProperty(LEDGER_ID_PROP, ss.getId());
  return "Ledger created: " + ss.getUrl();
}

/* ---- Commission-ledger helpers ------------------------------------ */
function ledger_() {
  var id = prop_(LEDGER_ID_PROP);
  if (!id) return null;
  try { return SpreadsheetApp.openById(id); } catch (e) { return null; }
}

// The website discount %, read from the Rates tab (cached 2 min), fallback const.
function discountPercent_() {
  var cache = CacheService.getScriptCache();
  var c = cache.get("discount_pct");
  if (c !== null) return Number(c);
  var pct = DEFAULT_DISCOUNT_PCT;
  try {
    var ss = ledger_();
    if (ss) {
      var v = ss.getSheetByName("Rates").getRange("B2").getValue();
      if (v !== "" && !isNaN(v) && Number(v) >= 0) pct = Number(v);
    }
  } catch (e) {}
  cache.put("discount_pct", String(pct), 120);
  return pct;
}

// Is this partner suffix listed in the Rates partner table?
function partnerKnown_(suffix) {
  if (!suffix) return false;
  try {
    var ss = ledger_();
    if (!ss) return false;
    var vals = ss.getSheetByName("Rates").getRange("A8:A").getValues();
    var want = String(suffix).trim().toUpperCase();
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][0]).trim().toUpperCase() === want) return true;
    }
  } catch (e) {}
  return false;
}

// Validate a typed code: it must start with CODE_PREFIX. The partner suffix need
// NOT be known yet (unknown ones still get the discount and are logged to
// "Unassigned" for month-end review).
function validateCode_(code) {
  var c = String(code || "").toUpperCase().replace(/\s+/g, "");
  if (!c) return { valid: false };
  if (c.indexOf(CODE_PREFIX) !== 0) return { valid: false };
  return { valid: true, code: c, suffix: c.substring(CODE_PREFIX.length), percent: discountPercent_() };
}

// Make sure a reusable Stripe coupon exists for this percentage, return its id.
function ensureCoupon_(pct, secret) {
  pct = Math.round(Number(pct) || 0);
  if (pct <= 0) return null;
  var id = "rr_pct_" + pct;
  var cache = CacheService.getScriptCache();
  if (cache.get("coupon_" + id)) return id;
  var got = stripe_("GET", "/coupons/" + id, null, secret);
  if (got && got.id) { cache.put("coupon_" + id, "1", 21600); return id; }
  var made = stripe_("POST", "/coupons", {
    "id": id, "percent_off": String(pct), "duration": "once",
    "name": "Roots and Roads partner discount " + pct + "%"
  }, secret);
  if (made && made.id) { cache.put("coupon_" + id, "1", 21600); return id; }
  return null;   // couldn't create it — proceed without a discount rather than fail checkout
}

// Append one code use to the ledger (Partners if the suffix is known, else
// Unassigned). Writes only raw columns A–F; the money columns are formulas.
function logDiscountUse_(s, m, guests) {
  var ss = ledger_();
  if (!ss) return;
  var suffix = m.discount_suffix || "";
  var sh = ss.getSheetByName(partnerKnown_(suffix) ? "Partners" : "Unassigned");
  if (!sh) return;
  // Next empty row from column A (A–F are raw; G–N are array formulas).
  var colA = sh.getRange("A2:A").getValues();
  var row = 2;
  for (var i = 0; i < colA.length; i++) { if (colA[i][0] !== "" && colA[i][0] !== null) row = i + 3; }
  sh.getRange(row, 1, 1, 6).setValues([[
    new Date(), (m.discount_code || ""), suffix, s.id, guests, (s.amount_total / 100)
  ]]);
  // Extra booking columns O–T — appended AFTER the formula block (G–N) so those
  // array formulas are never disturbed. They mirror the BookingSheet row, so a
  // ledger line can be matched to its booking (Booking ID is the shared key).
  var cd = s.customer_details || {};
  sh.getRange(row, 15, 1, 6).setValues([[
    websiteBookingId_(s.id), (m.date || ""), (m.time || ""),
    (m.language || ""), (cd.name || ""), (cd.email || "")
  ]]);
}

function logLedgerError_(where, e, ctx) {
  try {
    var ss = ledger_(); if (!ss) return;
    var sh = ss.getSheetByName("Errors"); if (!sh) return;
    sh.appendRow([new Date(), where, String(e && e.message ? e.message : e), ctx || ""]);
  } catch (ignore) {}
}

/* ---- Reconciler: catch any discounted booking missing from the ledger --------
   fulfilIfPaid_ logs a discount best-effort and still marks the session handled
   even if the ledger write failed — so a hiccup could permanently miss a row.
   This re-reads recent PAID Stripe sessions that carried a discount code and
   appends any whose Stripe ref is not already in the ledger. Idempotent: it
   dedupes on the Stripe session id (column D), so it is safe to run as often as
   you like. Run it from the editor, or install the daily trigger below. Returns a
   short summary string. */
function reconcileDiscountLedger() {
  var secret = prop_("STRIPE_SECRET_KEY");
  var ss = ledger_();
  if (!secret) return "Not configured: STRIPE_SECRET_KEY is missing.";
  if (!ss) return "Not configured: LEDGER_ID is missing (run setupCommissionLedger).";

  // Every Stripe ref already in the ledger (both tabs), so we never double-log.
  var have = {};
  ["Partners", "Unassigned"].forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 4, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
      var ref = String(r[0] || "").trim();
      if (ref) have[ref] = true;
    });
  });

  // Walk recent checkout sessions (last ~60 days), newest first, one page at a time.
  var sinceSec = Math.floor((Date.now() - 60 * 86400000) / 1000);
  var added = 0, scanned = 0, startingAfter = "";
  for (var page = 0; page < 20; page++) {
    var path = "/checkout/sessions?limit=100&created[gte]=" + sinceSec;
    if (startingAfter) path += "&starting_after=" + encodeURIComponent(startingAfter);
    var res = stripe_("GET", path, null, secret);
    if (res.error || !res.data || !res.data.length) break;

    for (var i = 0; i < res.data.length; i++) {
      var s = res.data[i];
      scanned++;
      var m = s.metadata || {};
      if (s.payment_status !== "paid") continue;   // only paid bookings are real
      if (!m.discount_code) continue;               // only discounted ones belong in the ledger
      if (have[s.id]) continue;                     // already logged — skip
      var guests = (parseInt(m.adults, 10) || 1) + (parseInt(m.children, 10) || 0);
      try { logDiscountUse_(s, m, guests); have[s.id] = true; added++; }
      catch (e) { logLedgerError_("reconcileDiscountLedger", e, s.id); }
    }

    if (!res.has_more) break;
    startingAfter = res.data[res.data.length - 1].id;
  }

  return "Ledger reconcile: scanned " + scanned + " session(s), added " + added + " missing discount row(s).";
}

// Install a once-a-day trigger that runs reconcileDiscountLedger. Run ONCE from the
// editor (safe to re-run — it clears any previous copy first).
function installDailyLedgerReconcile() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "reconcileDiscountLedger") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("reconcileDiscountLedger").timeBased().everyDays(1).atHour(4).create();
  return "Daily ledger reconcile installed (runs ~4am Europe/Madrid).";
}

/* ---- Browser entry point (JSONP, so there are no CORS problems) ---- */
function doGet(e) {
  var p = (e && e.parameter) || {};
  var cb = p.callback || "callback";
  try {
    var out;
    if (p.action === "status") out = sessionStatus_(p.session_id);
    else if (p.action === "validatecode") out = validateCode_(p.code);   // website "Apply code"
    else out = createSession_(p);              // default: create a checkout session
    return jsonp_(cb, out);
  } catch (err) {
    return jsonp_(cb, { error: String(err && err.message ? err.message : err) });
  }
}

/* ---- Create an embedded Checkout session for this selection -------- */
function createSession_(p) {
  var secret = prop_("STRIPE_SECRET_KEY");
  if (!secret) return { error: "Payment not configured yet." };

  var adults   = Math.max(1, parseInt(p.adults, 10) || 1);
  var children = Math.max(0, parseInt(p.children, 10) || 0);
  var isPrivate = (p["private"] === "1" || p["private"] === "true");
  var guests = adults + children;

  // Build the Stripe form body (x-www-form-urlencoded).
  var body = {
    "ui_mode": "embedded_page",
    "mode": "payment",
    "return_url": prop_("RETURN_URL") + "?session_id={CHECKOUT_SESSION_ID}",
    // Ask the guest for their phone (email + name are already collected at
    // checkout). These land in the booking notification to management.
    "phone_number_collection[enabled]": "true",
    // Carry the booking details so the confirmation/fulfilment knows them.
    "metadata[date]": p.date || "",
    "metadata[time]": p.time || "",
    "metadata[language]": p.language || "",
    "metadata[adults]": String(adults),
    "metadata[children]": String(children),
    "metadata[private]": isPrivate ? "yes" : "no"
  };

  var i = 0;
  function addLine(name, unitCents, qty) {
    body["line_items[" + i + "][price_data][currency]"] = "eur";
    body["line_items[" + i + "][price_data][product_data][name]"] = name;
    body["line_items[" + i + "][price_data][unit_amount]"] = String(unitCents);
    body["line_items[" + i + "][quantity]"] = String(qty);
    i++;
  }

  if (isPrivate) {
    addLine("Private Barcelona 3-in-1 Walking Tour (up to " + guests + ")", privateTotal_(guests) * 100, 1);
  } else {
    addLine("Barcelona 3-in-1 Walking Tour — Adult", PRICE_ADULT * 100, adults);
    if (children > 0) addLine("Barcelona 3-in-1 Walking Tour — Child", PRICE_CHILD * 100, children);
  }

  // Partner discount code (optional): if the prefix matches, apply a Stripe
  // coupon for the current discount %, and carry the code so fulfilment can log
  // the partner commission. An unrecognised partner suffix still gets the
  // discount — it's just reviewed later in the ledger's "Unassigned" tab.
  var disc = validateCode_(p.code);
  if (disc.valid) {
    var couponId = ensureCoupon_(disc.percent, secret);
    if (couponId) {
      body["discounts[0][coupon]"] = couponId;
      body["metadata[discount_code]"] = disc.code;
      body["metadata[discount_suffix]"] = disc.suffix;
      body["metadata[discount_pct]"] = String(disc.percent);
    }
  }

  var res = stripe_("POST", "/checkout/sessions", body, secret);
  if (res.error) return { error: res.error.message || "Stripe error" };
  return { clientSecret: res.client_secret };
}

/* ---- Return page asks: did this session get paid? ----------------- */
function sessionStatus_(sessionId) {
  var secret = prop_("STRIPE_SECRET_KEY");
  if (!secret || !sessionId) return { error: "Missing session." };
  var s = stripe_("GET", "/checkout/sessions/" + encodeURIComponent(sessionId), null, secret);
  if (s.error) return { error: s.error.message || "Stripe error" };
  // Fulfilment happens HERE: when the buyer lands on the confirmation page
  // we KNOW the session is paid, so notify management (fire-once). By design,
  // if the buyer closes the tab before this loads, no notification is sent.
  if (s.payment_status === "paid") { try { fulfilIfPaid_(sessionId); } catch (e) {} }
  var cd = s.customer_details || {};
  return {
    status: s.status,                 // "complete" when finished
    paid: s.payment_status === "paid",
    notified: !!prop_("paid_" + sessionId),   // management has been told
    name: cd.name || "",
    email: cd.email || "",
    phone: cd.phone || "",
    booking: s.metadata || {}
  };
}

function fulfilIfPaid_(sessionId) {
  var secret = prop_("STRIPE_SECRET_KEY");
  // Expand the payment's charge so we also get its hosted receipt URL (receipt_url),
  // which we pass to the guest's confirmation email as a "view / download receipt" link.
  var s = stripe_("GET", "/checkout/sessions/" + encodeURIComponent(sessionId) +
                         "?expand[0]=payment_intent.latest_charge", null, secret);
  if (s.error || s.payment_status !== "paid") return;

  // Fire-once: skip if we've already handled this session.
  var cacheKey = "paid_" + sessionId;
  if (prop_(cacheKey)) return;

  var m = s.metadata || {};
  var cd = s.customer_details || {};
  var guests = (parseInt(m.adults, 10) || 1) + (parseInt(m.children, 10) || 0);
  var amount = s.amount_total / 100;                       // numeric, e.g. 46.80
  var currency = String(s.currency || "eur").toUpperCase();
  var bookingId = websiteBookingId_(sessionId);

  // The hosted Stripe receipt for this payment (guest can view / print / save it as PDF).
  // Best-effort: if the charge isn't expanded for any reason we just omit the receipt line.
  var receiptUrl = "";
  try {
    var pi = s.payment_intent;
    var charge = pi && pi.latest_charge;
    receiptUrl = (charge && charge.receipt_url) || "";
  } catch (e) { receiptUrl = ""; }

  // Hand the paid booking to the EXISTING booking system the SAME way every other
  // source does — by EMAIL. We send the "NEW WEBSITE RESERVATION" alert to the
  // management inbox; the booking system's own parser reads its machine lines
  // (DateKey / Time24 / Income) and writes the row. We never write the sheet and
  // never ask for manual entry. The alert IS the booking record, so if the send
  // fails we do NOT mark the session handled — a confirmation-page refresh retries.
  try {
    sendReservationAlert_(cd, m, guests, amount, currency, bookingId, sessionId, receiptUrl);
  } catch (e) {
    return;   // not marked handled -> a page refresh will send it again
  }

  // The guest confirmation email is sent by the BOOKING system, which holds the working
  // Brevo keys, when its parser processes the reservation alert above. We deliberately do
  // NOT send it from here, so the guest is never emailed twice and there is one sender.

  // If a partner discount code was used, log it to the commission ledger
  // (best-effort — a ledger hiccup must never block the booking).
  if (m.discount_code) {
    try { logDiscountUse_(s, m, guests); }
    catch (e) { logLedgerError_("logDiscountUse_", e, sessionId); }
  }

  // Mark handled, so a buyer refreshing the confirmation page can't double-send.
  PropertiesService.getScriptProperties().setProperty(cacheKey, "1");
}

/* ---- Fulfilment helpers ------------------------------------------- */

// A stable, unique website booking id derived from the Stripe session, so the alert
// email and the guest confirmation share one reference and reprocessing the alert
// never creates a duplicate. Matches the booking system's "RR" + hash style.
function websiteBookingId_(sessionId) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(sessionId));
  var hash = Utilities.base64EncodeWebSafe(bytes).replace(/[^A-Z0-9]/gi, "").slice(0, 9).toUpperCase();
  return "RR" + hash;
}

// Format a "yyyy-MM-dd" string as "EEE, d MMM yyyy" (e.g. Wed, 30 Dec 2026).
function humanDate_(ymd) {
  var p = String(ymd || "").split("-");
  if (p.length !== 3) return String(ymd || "");
  var d = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
  return Utilities.formatDate(d, "Europe/Madrid", "EEE, d MMM yyyy");
}

// Email the management inbox the "NEW WEBSITE RESERVATION" alert. The machine-readable
// DateKey / Time24 / Income lines let the booking system's parser reconstruct the
// booking and write the row (income included). Subject + format match what the booking
// system already recognizes and files under its Website-confirmations label.
function sendReservationAlert_(cd, m, guests, amount, currency, bookingId, sessionId, receiptUrl) {
  // The parser reads the labelled lines below. A partner discount code (when one
  // was used) is carried on its own line so the booking row shows it in Notes and
  // a reconciler can match the booking to its commission-ledger entry.
  var body =
    "A new website reservation has been received.\n\n" +
    "Language: " + (m.language || "") + "\n" +
    "Name: " + (cd.name || "") + "\n" +
    "Email: " + (cd.email || "") + "\n" +
    "Phone: " + (cd.phone || "") + "\n" +
    "Guests: " + guests + "\n" +
    "Tour date: " + humanDate_(m.date || "") + "\n" +
    "Time: " + (m.time || "") + "\n" +
    "Source: Website\n" +
    "Booking ID: " + bookingId + "\n" +
    "DateKey: " + (m.date || "") + "\n" +
    "Time24: " + to24h_(m.time || "") + "\n" +
    "Income: " + amount.toFixed(2) + " " + currency + "\n";
  // Machine line: the hosted Stripe receipt the guest-confirmation email links to.
  if (receiptUrl) body += "Receipt: " + receiptUrl + "\n";
  // Machine line: the partner discount code, so the booking row records it in Notes.
  if (m.discount_code) body += "Discount code: " + m.discount_code + "\n";
  MailApp.sendEmail({ to: NOTIFY_EMAIL, subject: "NEW WEBSITE RESERVATION - Roots & Roads", body: body });
}

// Convert a "3:30 PM" / "10:30 AM" clock to a true 24-hour "HH:MM" for the machine
// Time24 line. Anything already 24-hour (or unrecognised) is passed through unchanged.
function to24h_(t) {
  var s = String(t || "").trim();
  var m = s.match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/i);
  if (!m) return s;
  var h = Number(m[1]) % 12;
  if (/PM/i.test(m[3])) h += 12;
  return (h < 10 ? "0" : "") + h + ":" + m[2];
}

// Send the guest their confirmation through Brevo's transactional template — the SAME
// template the booking system uses, but with NO payment note and NO message (the site
// never collects one). Best-effort; needs BREVO_API_KEY + BREVO_TEMPLATE_ID in this
// project's Script properties (same values as the booking project).
function sendGuestConfirmation_(cd, m, guests, bookingId) {
  var email = String(cd.email || "").trim();
  if (!email) return;
  var apiKey = prop_("BREVO_API_KEY");
  var templateId = Number(prop_("BREVO_TEMPLATE_ID"));
  if (!apiKey || !templateId) return;   // not configured yet -> skip quietly

  var payload = {
    to: [{ email: email, name: cd.name || "" }],
    templateId: templateId,
    params: {
      NAME: cd.name || "",
      TOUR_DATE: humanDate_(m.date || ""),
      TOUR_TIME: m.time || "",
      BOOKING_ID: bookingId,
      GUESTS: String(guests),
      MESSAGE: ""
    }
  };
  var res = UrlFetchApp.fetch("https://api.brevo.com/v3/smtp/email", {
    method: "post",
    contentType: "application/json",
    headers: { "api-key": apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() >= 300) throw new Error("Brevo error: " + res.getContentText());
}

/* ---- Stripe REST call via UrlFetch -------------------------------- */
function stripe_(method, path, formObj, secret) {
  var opts = {
    method: method,
    headers: { Authorization: "Bearer " + secret },
    muteHttpExceptions: true
  };
  if (formObj) opts.payload = formObj;   // UrlFetch form-encodes a plain object
  var resp = UrlFetchApp.fetch(STRIPE_API + path, opts);
  var txt = resp.getContentText();
  try { return JSON.parse(txt); } catch (e) { return { error: { message: txt } }; }
}

/* ---- JSONP reply -------------------------------------------------- */
function jsonp_(cb, obj) {
  return ContentService
    .createTextOutput(cb + "(" + JSON.stringify(obj) + ");")
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}
