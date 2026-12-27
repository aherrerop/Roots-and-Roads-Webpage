/* ============================================================
   Roots & Roads V2 — booking widget
   Reuses the EXISTING manager-controlled availability web app
   (Apps Script). Nothing here touches the backend or the portal.

   Flow (GetYourGuide-style):
     1. Set adults + children and language.
     2. "Check availability" / "Select date" opens the calendar.
     3. Pick a date -> an options box appears with that day's start
        times (from live availability), a Private-tour tick, the
        price (tax-inclusive) and Continue.
     4. Continue reveals the contact fields, then submits the request.

   PRICES are tax-inclusive (the €25 already includes all taxes/fees).
   ============================================================ */
(function () {
  "use strict";

  var form = document.getElementById("booking-form");
  if (!form) return;

  /* ---- Config -------------------------------------------- */
  // Live availability + booking endpoint (manager-controlled). READ ONLY use.
  var ENDPOINT = "https://script.google.com/macros/s/AKfycbzGjk_fmnHOqlAmiOi8U2cTMBbkv6l7awGTEGicgwk5On88XeivaD4SlJzYWAl-aw7Z/exec";
  var PRICE_ADULT = 25;   // € per adult, tax-inclusive
  var PRICE_CHILD = 2;    // € per child, tax-inclusive
  function privateTotal(guests) { return Math.max(180, PRICE_ADULT * guests + 30); } // private premium, floor €180

  /* ---- Stripe (embedded checkout) ------------------------ */
  // The PUBLISHABLE key is public — safe to ship in the site.
  // The matching SECRET key lives ONLY in the backend (never here).
  // Backend = a separate Stripe web app that creates the embedded Checkout
  // session server-side (so the real price is computed away from the browser).
  var STRIPE_PUBLISHABLE_KEY = "pk_test_51UnKO32OmcZ5QovtrpcvChfvSLzSMdrZmDuWplYRwT773KFkOZp3sdv7sEXIEsb15Yf81BTtBAEPW2AjSkhvhLeU00S0ARIDVU";
  var CHECKOUT_ENDPOINT = "https://script.google.com/macros/s/AKfycbx3-cZ0kyD4s3yugaRRPy_gDLXPUhJdPRL-2UTLB5DkMCUgjlF-kx1iICrJx9NbBnhE7A/exec";
  // Payment is "ready" only once both are filled in with real values.
  var STRIPE_READY =
    STRIPE_PUBLISHABLE_KEY.indexOf("pk_") === 0 &&
    STRIPE_PUBLISHABLE_KEY.indexOf("REPLACE") === -1 &&
    CHECKOUT_ENDPOINT.indexOf("REPLACE") === -1;

  var MONTHS = ["January","February","March","April","May","June","July","August","September","October","November","December"];
  var WK = ["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"];

  /* ---- State --------------------------------------------- */
  var state = {
    adults: 1, children: 0,
    language: "English",
    date: null,        // "YYYY-MM-DD"
    time: null,
    isPrivate: false,
    code: "",          // applied partner discount code (empty = none)
    discountPct: 0,    // its discount %, confirmed by the backend
    viewY: 0, viewM: 0  // calendar month on screen
  };
  var cache = {};        // availability by "YYYY-MM"

  /* ---- Elements ------------------------------------------ */
  var el = {
    adultCount: document.getElementById("adult-count"),
    childCount: document.getElementById("child-count"),
    language:   document.getElementById("tour_language"),
    dateLabel:  document.getElementById("date-label"),
    dateTrigger:document.getElementById("date-trigger"),
    timeBox:    document.getElementById("bo-time-box"),
    timeLabel:  document.getElementById("bo-time-label"),
    calModal:   document.getElementById("cal-modal"),
    calMonths:  document.getElementById("cal-months"),
    calPrev:    document.getElementById("rr-cal-prev"),
    calNext:    document.getElementById("rr-cal-next"),
    guestField: document.getElementById("guest-field"),
    guestLabel: document.getElementById("guest-label"),
    guestMenu:  document.getElementById("guest-menu"),
    langField:  document.getElementById("lang-field"),
    langLabel:  document.getElementById("lang-label"),
    langMenu:   document.getElementById("lang-menu"),
    calTimes:   document.getElementById("cal-times"),
    calTimesTitle: document.getElementById("cal-times-title"),
    slots:      document.getElementById("tour-time-options"),
    priv:       document.getElementById("book-private"),
    total:      document.getElementById("bo-total"),
    continue:   document.getElementById("book-continue"),
    msg:        document.getElementById("book-msg"),
    hidDate:    document.getElementById("tour_date"),
    hidTime:    document.getElementById("tour_time"),
    coModal:    document.getElementById("checkout-modal"),
    coEmbed:    document.getElementById("checkout-embed"),
    discToggle: document.getElementById("disc-toggle"),
    discRow:    document.getElementById("disc-row"),
    discCode:   document.getElementById("disc-code"),
    discApply:  document.getElementById("disc-apply"),
    discMsg:    document.getElementById("disc-msg")
  };

  /* ---- Helpers ------------------------------------------- */
  function pad(n) { return (n < 10 ? "0" : "") + n; }
  function ymOf(y, m) { return y + "-" + pad(m + 1); }
  function todayISO() { var d = new Date(); return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()); }
  function money(n) { return "€" + n.toFixed(2); }

  // JSONP fetch of one month's availability
  function fetchMonth(ym, cb) {
    if (cache[ym]) { cb(cache[ym]); return; }
    var name = "rrcal_" + ym.replace("-", "_") + "_" + Date.now();
    var s = document.createElement("script");
    var done = false;
    window[name] = function (data) {
      done = true;
      cache[ym] = (data && data.days) ? data.days : {};
      cleanup();
      cb(cache[ym]);
    };
    function cleanup() { try { delete window[name]; } catch (e) { window[name] = undefined; } if (s.parentNode) s.parentNode.removeChild(s); }
    s.onerror = function () { if (!done) { cache[ym] = {}; cleanup(); cb({}); } };
    s.src = ENDPOINT + "?ym=" + encodeURIComponent(ym) + "&callback=" + name;
    document.body.appendChild(s);
    setTimeout(function () { if (!done) { cache[ym] = {}; cleanup(); cb({}); } }, 9000);
  }

  // Slots available for a given date in the chosen language
  function slotsFor(days, date) {
    var list = (days && days[date]) ? days[date] : [];
    return list.filter(function (e) {
      return e && e.available !== false && (!e.language || e.language === state.language);
    });
  }
  function dayHasOpening(days, date) { return slotsFor(days, date).length > 0; }

  /* ---- Price --------------------------------------------- */
  function recalcPrice() {
    var guests = state.adults + state.children;
    var total, parts;
    if (state.isPrivate) {
      total = privateTotal(guests);
      parts = "Private tour · up to " + guests + (guests === 1 ? " person" : " people");
    } else {
      total = state.adults * PRICE_ADULT + state.children * PRICE_CHILD;
      parts = state.adults + (state.adults === 1 ? " adult" : " adults");
      if (state.children > 0) parts += " + " + state.children + (state.children === 1 ? " child" : " children");
    }
    // Apply an active partner discount (a % off the whole total). The "all taxes
    // included" note is static in the Total row; the discount is shown by the
    // "Code applied — N% off" status beside the discount-code link.
    var disc = state.discountPct > 0 ? total * state.discountPct / 100 : 0;
    var net = Math.max(0, total - disc);
    if (el.total) el.total.textContent = money(net);
  }

  /* ---- Partner discount code ----------------------------- */
  function showDiscMsg(text, ok) {
    if (!el.discMsg) return;
    el.discMsg.hidden = false;
    el.discMsg.textContent = text;
    el.discMsg.className = "bo-disc-msg" + (ok === true ? " ok" : ok === false ? " bad" : "");
  }
  function applyCode() {
    var code = (el.discCode.value || "").trim();
    if (!code) { showDiscMsg("Enter a code.", false); return; }
    el.discApply.disabled = true;
    showDiscMsg("Checking\u2026", null);
    jsonp(CHECKOUT_ENDPOINT, { action: "validatecode", code: code }, function (res) {
      el.discApply.disabled = false;
      if (res && res.valid) {
        state.code = res.code;
        state.discountPct = Number(res.percent) || 0;
        showDiscMsg("Code applied \u2014 " + state.discountPct + "% off.", true);
      } else {
        state.code = ""; state.discountPct = 0;
        showDiscMsg("Sorry, that code isn't valid.", false);
      }
      recalcPrice();
    });
  }
  if (el.discToggle) {
    el.discToggle.addEventListener("click", function () {
      var wasHidden = el.discRow.hidden;
      el.discRow.hidden = !wasHidden;
      if (wasHidden && el.discCode) el.discCode.focus();
    });
  }
  if (el.discApply) el.discApply.addEventListener("click", applyCode);
  if (el.discCode) el.discCode.addEventListener("keydown", function (e) {
    if (e.key === "Enter") { e.preventDefault(); applyCode(); }
  });

  /* ---- Steppers ------------------------------------------ */
  function setStepperDisabled() {
    form.querySelector('[data-step="adult-dec"]').disabled = state.adults <= 1;
    form.querySelector('[data-step="child-dec"]').disabled = state.children <= 0;
  }
  // Summary shown on the guests field when the popover is closed.
  function updateGuestLabel() {
    var txt = state.adults + (state.adults === 1 ? " adult" : " adults");
    if (state.children > 0) txt += ", " + state.children + (state.children === 1 ? " child" : " children");
    if (el.guestLabel) el.guestLabel.textContent = txt;
  }
  form.querySelectorAll("[data-step]").forEach(function (btn) {
    btn.addEventListener("click", function () {
      var k = btn.getAttribute("data-step");
      if (k === "adult-inc") state.adults = Math.min(15, state.adults + 1);
      if (k === "adult-dec") state.adults = Math.max(1, state.adults - 1);
      if (k === "child-inc") state.children = Math.min(15, state.children + 1);
      if (k === "child-dec") state.children = Math.max(0, state.children - 1);
      el.adultCount.textContent = state.adults;
      el.childCount.textContent = state.children;
      setStepperDisabled();
      updateGuestLabel();
      recalcPrice();
    });
  });

  /* ---- Guests popover (adults + children appear/disappear together) --- */
  function openGuests() { el.guestMenu.hidden = false; el.guestField.setAttribute("aria-expanded", "true"); }
  function closeGuests() { el.guestMenu.hidden = true; el.guestField.setAttribute("aria-expanded", "false"); }
  if (el.guestField) {
    el.guestField.addEventListener("click", function (e) {
      if (e.target.closest(".guest-menu")) return;   // stepper clicks keep the popover open
      if (el.guestMenu.hidden) openGuests(); else closeGuests();
    });
    document.addEventListener("click", function (e) {
      if (!el.guestField.contains(e.target)) closeGuests();
    });
    el.guestField.addEventListener("keydown", function (e) {
      if ((e.key === "Enter" || e.key === " ") && e.target === el.guestField) { e.preventDefault(); el.guestField.click(); }
      if (e.key === "Escape") closeGuests();
    });
  }

  /* ---- Language ------------------------------------------ */
  el.language.addEventListener("change", function () {
    state.language = el.language.value;
    // Availability can differ by language — refresh the open calendar / times.
    if (!el.calModal.hidden) {
      renderCalendar();
      if (state.date) pickDay(state.date);
    }
  });

  // Custom language dropdown (extends the field with the same outline/font).
  function openLang() { el.langMenu.hidden = false; el.langField.setAttribute("aria-expanded", "true"); }
  function closeLang() { el.langMenu.hidden = true; el.langField.setAttribute("aria-expanded", "false"); }
  function markLang() {
    el.langMenu.querySelectorAll("li").forEach(function (li) {
      li.classList.toggle("sel", li.getAttribute("data-lang") === el.language.value);
    });
  }
  if (el.langField) {
    el.langField.addEventListener("click", function (e) {
      if (e.target.closest(".lang-menu")) return;   // a click on an option is handled below
      if (el.langMenu.hidden) { markLang(); openLang(); } else { closeLang(); }
    });
    el.langMenu.querySelectorAll("li").forEach(function (li) {
      li.addEventListener("click", function () {
        var val = li.getAttribute("data-lang");
        el.language.value = val;
        el.langLabel.textContent = val;
        el.language.dispatchEvent(new Event("change"));
        closeLang();
      });
    });
    document.addEventListener("click", function (e) {
      if (!el.langField.contains(e.target)) closeLang();
    });
    el.langField.addEventListener("keydown", function (e) {
      if (e.key === "Enter" || e.key === " ") { e.preventDefault(); el.langField.click(); }
      if (e.key === "Escape") closeLang();
    });
  }

  /* ---- Calendar (full-screen overlay, two months side by side) --- */
  function openCalendar() {
    el.calModal.hidden = false;
    document.body.classList.add("cal-open");
    if (el.calTimes) el.calTimes.hidden = true;   // start on the calendar, times appear after a day is picked
    renderCalendar();
  }
  function closeCalendar() {
    el.calModal.hidden = true;
    document.body.classList.remove("cal-open");
  }
  el.dateTrigger.addEventListener("click", openCalendar);
  if (el.timeBox) el.timeBox.addEventListener("click", openCalendar);   // clicking the time re-opens the calendar
  el.calPrev.addEventListener("click", function () { shiftMonth(-1); });
  el.calNext.addEventListener("click", function () { shiftMonth(1); });
  el.calModal.querySelectorAll("[data-cal-close]").forEach(function (b) {
    b.addEventListener("click", closeCalendar);
  });
  document.addEventListener("keydown", function (e) {
    if (e.key === "Escape" && !el.calModal.hidden) closeCalendar();
  });

  function shiftMonth(delta) {
    var d = new Date(state.viewY, state.viewM + delta, 1);
    state.viewY = d.getFullYear(); state.viewM = d.getMonth();
    renderCalendar();
  }

  // Render the view month + the following month, side by side.
  function renderCalendar() {
    var now = new Date();
    el.calPrev.disabled = (state.viewY < now.getFullYear()) ||
      (state.viewY === now.getFullYear() && state.viewM <= now.getMonth());
    el.calMonths.innerHTML = "";
    for (var i = 0; i < 2; i++) {
      var d = new Date(state.viewY, state.viewM + i, 1);
      el.calMonths.appendChild(buildMonth(d.getFullYear(), d.getMonth()));
    }
  }

  // One month block: title, weekday row, day grid — filled from live availability.
  function buildMonth(y, m) {
    var wrap = document.createElement("div");
    wrap.className = "cal-month";

    var title = document.createElement("div");
    title.className = "cal-month-title";
    title.textContent = MONTHS[m] + " " + y;
    wrap.appendChild(title);

    var wk = document.createElement("div");
    wk.className = "cal-weekdays";
    ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"].forEach(function (w) {
      var s = document.createElement("span"); s.textContent = w; wk.appendChild(s);
    });
    wrap.appendChild(wk);

    var grid = document.createElement("div");
    grid.className = "cal-grid";
    grid.innerHTML = '<div class="cal-loading" style="grid-column:1/-1">Loading…</div>';
    wrap.appendChild(grid);

    var ym = ymOf(y, m);
    fetchMonth(ym, function (days) {
      grid.innerHTML = "";
      var first = new Date(y, m, 1);
      var lead = (first.getDay() + 6) % 7;   // Monday-first offset
      for (var i = 0; i < lead; i++) {
        var blank = document.createElement("button");
        blank.className = "is-blank"; blank.disabled = true; blank.tabIndex = -1;
        grid.appendChild(blank);
      }
      var daysInMonth = new Date(y, m + 1, 0).getDate();
      var today = todayISO();
      for (var dnum = 1; dnum <= daysInMonth; dnum++) {
        var date = ym + "-" + pad(dnum);
        var b = document.createElement("button");
        b.type = "button"; b.textContent = dnum;
        if (date < today) { b.className = "is-past"; b.disabled = true; }
        else if (dayHasOpening(days, date)) {
          b.className = "is-open";
          if (date === state.date) b.classList.add("sel");
          (function (dd, btn) {
            btn.addEventListener("click", function () {
              el.calMonths.querySelectorAll(".cal-grid button.sel").forEach(function (x) { x.classList.remove("sel"); });
              btn.classList.add("sel");
              pickDay(dd);
            });
          })(date, b);
        } else { b.className = "is-closed"; b.disabled = true; }
        grid.appendChild(b);
      }
    });
    return wrap;
  }

  function prettyDate(date) {
    var p = date.split("-");
    var d = new Date(+p[0], +p[1] - 1, +p[2]);
    return WK[d.getDay()] + ", " + (+p[2]) + " " + MONTHS[d.getMonth()] + " " + p[0];
  }

  /* ---- Pick a day -> show that day's times inside the overlay --- */
  function pickDay(date) {
    state.date = date; state.time = null;
    el.hidDate.value = date; el.hidTime.value = "";
    el.dateLabel.textContent = prettyDate(date);   // field shows the date straight away
    if (el.timeBox) el.timeBox.hidden = true;       // time box hides until a new time is picked

    var ym = date.slice(0, 7);
    fetchMonth(ym, function (days) {
      var list = slotsFor(days, date);
      el.calTimesTitle.textContent = "Select a time · " + prettyDate(date);
      el.slots.innerHTML = "";
      if (!list.length) {
        el.slots.innerHTML = '<span class="slot-placeholder">No start times available for this language on this date.</span>';
      } else {
        list.sort(function (a, b) { return (a.time || "").localeCompare(b.time || ""); });
        list.forEach(function (e) {
          var btn = document.createElement("button");
          btn.type = "button"; btn.className = "slot";
          var left = (typeof e.spotsLeft === "number" && e.spotsLeft <= 6 && e.spotsLeft > 0) ? "  ·  " + e.spotsLeft + " left" : "";
          btn.innerHTML = e.time + "<small style='font-weight:400;opacity:.7'>" + left + "</small>";
          btn.addEventListener("click", function () { pickTime(e.time); });
          el.slots.appendChild(btn);
        });
      }
      el.calTimes.hidden = false;
      el.calTimes.scrollIntoView({ behavior: "smooth", block: "nearest" });
    });
  }

  // Choosing a time finalises the selection and closes the overlay.
  function pickTime(time) {
    state.time = time; el.hidTime.value = time;
    el.dateLabel.textContent = prettyDate(state.date);   // date field keeps just the date
    if (el.timeBox) { el.timeLabel.textContent = time; el.timeBox.hidden = false; }  // time gets its own box
    closeCalendar();
    recalcPrice();
  }

  /* ---- Private tick -------------------------------------- */
  el.priv.addEventListener("change", function () { state.isPrivate = el.priv.checked; recalcPrice(); });

  /* ---- Continue / submit --------------------------------- */
  function setMsg(text, ok) { el.msg.textContent = text; el.msg.className = "book-msg " + (ok ? "ok" : "err"); }

  form.addEventListener("submit", function (e) {
    e.preventDefault();
    if (!state.date) { setMsg("Please choose a date first.", false); return; }
    if (!state.time) { setMsg("Please choose a start time.", false); return; }
    if (!STRIPE_READY || !window.Stripe) {
      // Graceful fallback until the Stripe account + backend are connected.
      setMsg("Online card payment is being set up. To book now, message us on WhatsApp (+34 934 520 142) or email info@rootsandroadsbcn.com.", false);
      return;
    }
    startCheckout();
  });

  /* ---- Embedded Stripe checkout -------------------------- */
  // Ask the backend (secret key side) to create a Checkout session for this
  // selection, then mount Stripe's embedded checkout in an on-page overlay.
  var stripeInstance = null;   // created once, on first use
  var checkoutObj = null;      // the current embedded-checkout instance

  function startCheckout() {
    // No "opening…" text — the disabled Continue button is feedback enough, and
    // a message here would be cut off at the bottom of the screen.
    el.continue.disabled = true;
    jsonp(CHECKOUT_ENDPOINT, {
      action:  "create",
      date:    state.date,
      time:    state.time,
      language: state.language,
      adults:  state.adults,
      children: state.children,
      "private": state.isPrivate ? 1 : 0,
      code:    state.code
    }, function (res) {
      el.continue.disabled = false;
      if (!res || !res.clientSecret) {
        setMsg((res && res.error) || "Sorry — we couldn't open checkout. Please try again.", false);
        return;
      }
      setMsg("", true);
      mountCheckout(res.clientSecret);
    });
  }

  function mountCheckout(clientSecret) {
    openCheckout();
    if (!stripeInstance) stripeInstance = window.Stripe(STRIPE_PUBLISHABLE_KEY);
    stripeInstance.initEmbeddedCheckout({ clientSecret: clientSecret }).then(function (checkout) {
      checkoutObj = checkout;
      checkout.mount("#checkout-embed");
    }).catch(function () {
      setMsg("Sorry — secure checkout failed to load. Please try again.", false);
      closeCheckout();
    });
  }

  function openCheckout() {
    if (!el.coModal) return;
    el.coModal.hidden = false;
    document.body.classList.add("cal-open");   // reuse the scroll-lock used by the calendar
  }
  function closeCheckout() {
    if (checkoutObj) { try { checkoutObj.destroy(); } catch (e) {} checkoutObj = null; }
    if (el.coEmbed) el.coEmbed.innerHTML = "";
    if (el.coModal) el.coModal.hidden = true;
    document.body.classList.remove("cal-open");
  }
  if (el.coModal) {
    el.coModal.querySelectorAll("[data-co-close]").forEach(function (b) {
      b.addEventListener("click", closeCheckout);
    });
    document.addEventListener("keydown", function (e) {
      if (e.key === "Escape" && !el.coModal.hidden) closeCheckout();
    });
  }

  // Minimal JSONP GET (same cross-origin approach as the availability feed),
  // so the browser can read the backend's reply without CORS headers.
  function jsonp(base, params, cb) {
    var name = "rrco_" + Date.now() + "_" + Math.floor(Math.random() * 1e6);
    var qs = "callback=" + name;
    for (var k in params) if (params.hasOwnProperty(k)) qs += "&" + encodeURIComponent(k) + "=" + encodeURIComponent(params[k]);
    var s = document.createElement("script");
    var done = false;
    window[name] = function (data) { done = true; cleanup(); cb(data); };
    function cleanup() { try { delete window[name]; } catch (e) { window[name] = undefined; } if (s.parentNode) s.parentNode.removeChild(s); }
    s.onerror = function () { if (!done) { cleanup(); cb(null); } };
    s.src = base + (base.indexOf("?") === -1 ? "?" : "&") + qs;
    document.body.appendChild(s);
    setTimeout(function () { if (!done) { cleanup(); cb(null); } }, 15000);
  }

  /* ---- Balance the sticky card -------------------------- */
  // Keep equal space above (to the banner) and below (to the screen bottom)
  // by centring the card in the viewport area under the fixed top bar.
  function balanceBook() {
    var book = document.querySelector(".book");
    if (!book) return;
    if (getComputedStyle(book).position !== "sticky") { book.style.top = ""; return; } // mobile: static
    var tb = parseInt(getComputedStyle(document.documentElement).getPropertyValue("--topbar-h"), 10) || 68;
    var gap = Math.max(16, Math.round((window.innerHeight - tb - book.offsetHeight) / 2));
    book.style.top = (tb + gap) + "px";
  }
  window.addEventListener("resize", balanceBook);
  if (window.ResizeObserver) {
    var bookEl = document.querySelector(".book");
    if (bookEl) new ResizeObserver(balanceBook).observe(bookEl);   // re-balance when the card's height changes
  }

  /* ---- Init ---------------------------------------------- */
  (function init() {
    var now = new Date();
    state.viewY = now.getFullYear(); state.viewM = now.getMonth();
    state.language = el.language.value || "English";
    setStepperDisabled();
    updateGuestLabel();
    recalcPrice();
    balanceBook();
    // Preload this month + next month's availability so the calendar opens instantly.
    fetchMonth(ymOf(now.getFullYear(), now.getMonth()), function () {});
    var nx = new Date(now.getFullYear(), now.getMonth() + 1, 1);
    fetchMonth(ymOf(nx.getFullYear(), nx.getMonth()), function () {});
  })();
})();
