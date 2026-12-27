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
   (Notification recipient is NOTIFY_EMAIL, set in code below.)
   Then Deploy → New deployment → Web app → Execute as "Me",
   Access "Anyone". Copy the /exec URL into booking.js (CHECKOUT_ENDPOINT).
   ============================================================ */

// Prices are tax-inclusive and MUST match the website.
var PRICE_ADULT = 25;   // € per adult
var PRICE_CHILD = 2;    // € per child
function privateTotal_(guests) { return Math.max(180, PRICE_ADULT * guests + 30); } // floor €180

// Where new-booking notifications are sent (the management inbox) — used ONLY as a
// fallback if the booking system can't accept the booking.
var NOTIFY_EMAIL = "rootsandroadstours@gmail.com";

// The EXISTING booking system's website endpoint (same web app as the availability
// feed). A paid booking is POSTed here exactly like the old website did it: the
// booking system saves it to the sheet, emails the guest their confirmation (Brevo),
// and alerts management. We do NOT modify that system — we only call its endpoint.
var BOOKING_ENDPOINT = "https://script.google.com/macros/s/AKfycbzGjk_fmnHOqlAmiOi8U2cTMBbkv6l7awGTEGicgwk5On88XeivaD4SlJzYWAl-aw7Z/exec";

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
}

function logLedgerError_(where, e, ctx) {
  try {
    var ss = ledger_(); if (!ss) return;
    var sh = ss.getSheetByName("Errors"); if (!sh) return;
    sh.appendRow([new Date(), where, String(e && e.message ? e.message : e), ctx || ""]);
  } catch (ignore) {}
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
  var s = stripe_("GET", "/checkout/sessions/" + encodeURIComponent(sessionId), null, secret);
  if (s.error || s.payment_status !== "paid") return;

  // Fire-once: skip if we've already handled this session.
  var cacheKey = "paid_" + sessionId;
  if (prop_(cacheKey)) return;

  var m = s.metadata || {};
  var cd = s.customer_details || {};
  var guests = (parseInt(m.adults, 10) || 1) + (parseInt(m.children, 10) || 0);
  var amount = (s.amount_total / 100).toFixed(2) + " " + String(s.currency || "eur").toUpperCase();

  // Hand the paid booking to the EXISTING booking system, exactly as the old
  // website did: it saves the booking, emails the guest (Brevo) and alerts
  // management. The field names are the ones its website endpoint reads.
  var params = {
    name: cd.name || "",
    email: cd.email || "",
    phone: cd.phone || "",
    guests: String(guests),
    tour_date: m.date || "",
    tour_time: m.time || "",
    language: m.language || "",
    source: "Website",
    message: "Paid online via Stripe (" + amount + ")." +
             (m.private === "yes" ? " PRIVATE tour." : "") +
             " Stripe session " + sessionId
  };

  var ok = false;
  try {
    var resp = UrlFetchApp.fetch(BOOKING_ENDPOINT, {
      method: "post", payload: params, followRedirects: true, muteHttpExceptions: true
    });
    var body = String(resp.getContentText() || "");
    // "OK" = saved (+ its own guest/management emails). "BUSY" = the booking
    // system itself emailed management the raw details for manual entry.
    ok = (body.indexOf("OK") !== -1 || body.indexOf("BUSY") !== -1);
  } catch (e) { ok = false; }

  // Safety net: if the booking system didn't take it, make sure management
  // still learns of the PAID booking so it's entered by hand (never lost).
  if (!ok) {
    try {
      MailApp.sendEmail(
        NOTIFY_EMAIL,
        "PAID WEBSITE BOOKING — add manually (" + (m.date || "") + " " + (m.time || "") + ")",
        "A paid Stripe booking could not be saved automatically — please add it by hand.\n\n" +
        "Name:     " + params.name + "\nEmail:    " + params.email + "\nPhone:    " + params.phone +
        "\nGuests:   " + guests + "\nDate:     " + params.tour_date + "\nTime:     " + params.tour_time +
        "\nLanguage: " + params.language + "\nPaid:     " + amount +
        "\nStripe session: " + sessionId
      );
    } catch (e2) { /* nothing more we can do */ }
  }

  // If a partner discount code was used, log it to the commission ledger
  // (best-effort — a ledger hiccup must never block the booking).
  if (m.discount_code) {
    try { logDiscountUse_(s, m, guests); }
    catch (e) { logLedgerError_("logDiscountUse_", e, sessionId); }
  }

  // Mark handled either way, so a buyer refreshing the confirmation page can't
  // trigger a duplicate booking.
  PropertiesService.getScriptProperties().setProperty(cacheKey, "1");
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
