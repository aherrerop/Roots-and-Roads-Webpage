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

/* ---- Browser entry point (JSONP, so there are no CORS problems) ---- */
function doGet(e) {
  var p = (e && e.parameter) || {};
  var cb = p.callback || "callback";
  try {
    var out;
    if (p.action === "status") out = sessionStatus_(p.session_id);
    else if (p.action === "fulfilrecent") out = fulfilRecentPaid_();   // TEMP recovery helper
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

/* TEMP recovery: find the most recent PAID checkout session and push it through
   fulfilment (used to rescue a booking whose confirmation page never loaded).
   Remove after use. */
function fulfilRecentPaid_() {
  var secret = prop_("STRIPE_SECRET_KEY");
  var res = stripe_("GET", "/checkout/sessions?limit=3", null, secret);
  var list = (res && res.data) || [];   // newest first
  for (var k = 0; k < list.length; k++) {
    if (list[k].payment_status === "paid") {
      var id = list[k].id;
      // Clear any fire-once flag so this definitely re-sends, then fulfil ONLY
      // this one (the most recent paid session) and stop.
      PropertiesService.getScriptProperties().deleteProperty("paid_" + id);
      fulfilIfPaid_(id);
      return { fulfilled: id, email: (list[k].customer_details || {}).email || "", created: list[k].created };
    }
  }
  return { fulfilled: null };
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
