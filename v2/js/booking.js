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
  var PRICE_CHILD = 13;   // € per child, tax-inclusive
  function privateTotal(guests) { return Math.min(180, PRICE_ADULT * guests + 30); } // private premium, capped

  var MONTHS = ["January","February","March","April","May","June","July","August","September","October","November","December"];
  var WK = ["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"];

  /* ---- State --------------------------------------------- */
  var state = {
    adults: 1, children: 0,
    language: "English",
    date: null,        // "YYYY-MM-DD"
    time: null,
    isPrivate: false,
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
    check:      document.getElementById("check-availability"),
    cal:        document.getElementById("book-cal"),
    calTitle:   document.getElementById("rr-cal-title"),
    calPrev:    document.getElementById("rr-cal-prev"),
    calNext:    document.getElementById("rr-cal-next"),
    calGrid:    document.getElementById("rr-cal-grid"),
    options:    document.getElementById("book-options"),
    boDate:     document.getElementById("bo-date"),
    slots:      document.getElementById("tour-time-options"),
    priv:       document.getElementById("book-private"),
    total:      document.getElementById("bo-total"),
    breakdown:  document.getElementById("bo-break"),
    continue:   document.getElementById("book-continue"),
    contact:    document.getElementById("book-contact"),
    msg:        document.getElementById("book-msg"),
    hidDate:    document.getElementById("tour_date"),
    hidTime:    document.getElementById("tour_time")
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
    if (el.total) el.total.textContent = money(total);
    if (el.breakdown) el.breakdown.innerHTML = "<span>" + parts + "</span> · All taxes and fees included";
  }

  /* ---- Steppers ------------------------------------------ */
  function setStepperDisabled() {
    form.querySelector('[data-step="adult-dec"]').disabled = state.adults <= 1;
    form.querySelector('[data-step="child-dec"]').disabled = state.children <= 0;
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
      recalcPrice();
    });
  });

  /* ---- Language ------------------------------------------ */
  el.language.addEventListener("change", function () {
    state.language = el.language.value;
    // Re-render the current month and, if a date is open, its slots
    renderCalendar();
    if (state.date) selectDate(state.date);
  });

  /* ---- Calendar ------------------------------------------ */
  function openCalendar() {
    el.cal.hidden = false;
    renderCalendar();
    el.cal.scrollIntoView({ behavior: "smooth", block: "nearest" });
  }
  el.check.addEventListener("click", openCalendar);
  el.dateTrigger.addEventListener("click", openCalendar);
  el.calPrev.addEventListener("click", function () { shiftMonth(-1); });
  el.calNext.addEventListener("click", function () { shiftMonth(1); });

  function shiftMonth(delta) {
    var d = new Date(state.viewY, state.viewM + delta, 1);
    state.viewY = d.getFullYear(); state.viewM = d.getMonth();
    renderCalendar();
  }

  function renderCalendar() {
    var ym = ymOf(state.viewY, state.viewM);
    el.calTitle.textContent = MONTHS[state.viewM] + " " + state.viewY;
    // Disable prev when at or before the current month
    var now = new Date();
    el.calPrev.disabled = (state.viewY < now.getFullYear()) ||
      (state.viewY === now.getFullYear() && state.viewM <= now.getMonth());
    el.calGrid.innerHTML = '<div class="cal-loading" style="grid-column:1/-1">Loading availability…</div>';

    fetchMonth(ym, function (days) {
      if (ymOf(state.viewY, state.viewM) !== ym) return; // user moved on
      el.calGrid.innerHTML = "";
      var first = new Date(state.viewY, state.viewM, 1);
      // Monday-first offset
      var lead = (first.getDay() + 6) % 7;
      for (var i = 0; i < lead; i++) {
        var blank = document.createElement("button");
        blank.className = "is-blank"; blank.disabled = true; blank.tabIndex = -1;
        el.calGrid.appendChild(blank);
      }
      var daysInMonth = new Date(state.viewY, state.viewM + 1, 0).getDate();
      var today = todayISO();
      for (var dnum = 1; dnum <= daysInMonth; dnum++) {
        var date = ymOf(state.viewY, state.viewM) + "-" + pad(dnum);
        var b = document.createElement("button");
        b.type = "button"; b.textContent = dnum;
        if (date < today) { b.className = "is-past"; b.disabled = true; }
        else if (dayHasOpening(days, date)) {
          b.className = "is-open";
          if (date === state.date) b.classList.add("sel");
          (function (dd) { b.addEventListener("click", function () { selectDate(dd); }); })(date);
        } else { b.className = "is-closed"; b.disabled = true; }
        el.calGrid.appendChild(b);
      }
    });
  }

  function prettyDate(date) {
    var p = date.split("-");
    var d = new Date(+p[0], +p[1] - 1, +p[2]);
    return WK[d.getDay()] + ", " + (+p[2]) + " " + MONTHS[d.getMonth()] + " " + p[0];
  }

  /* ---- Pick a date -> options box ------------------------ */
  function selectDate(date) {
    state.date = date; state.time = null;
    el.dateLabel.textContent = prettyDate(date);
    el.hidDate.value = date;
    el.cal.hidden = true;
    // mark selected in grid (if still rendered)
    el.calGrid.querySelectorAll("button").forEach(function (b) { b.classList.remove("sel"); });

    var ym = date.slice(0, 7);
    fetchMonth(ym, function (days) {
      var list = slotsFor(days, date);
      el.boDate.textContent = prettyDate(date);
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
          btn.addEventListener("click", function () {
            el.slots.querySelectorAll(".slot").forEach(function (s) { s.classList.remove("sel"); });
            btn.classList.add("sel");
            state.time = e.time; el.hidTime.value = e.time;
          });
          el.slots.appendChild(btn);
        });
      }
      el.options.hidden = false;
      recalcPrice();
      el.options.scrollIntoView({ behavior: "smooth", block: "nearest" });
    });
  }

  /* ---- Private tick -------------------------------------- */
  el.priv.addEventListener("change", function () { state.isPrivate = el.priv.checked; recalcPrice(); });

  /* ---- Continue / submit --------------------------------- */
  function setMsg(text, ok) { el.msg.textContent = text; el.msg.className = "book-msg " + (ok ? "ok" : "err"); }

  form.addEventListener("submit", function (e) {
    e.preventDefault();
    if (!state.date) { setMsg("Please choose a date first.", false); return; }
    if (!state.time) { setMsg("Please choose a start time.", false); return; }

    // First Continue click: reveal contact fields
    if (el.contact.hidden) {
      el.contact.hidden = false;
      el.continue.textContent = "Request to book";
      setMsg("", true);
      el.contact.querySelector("input").focus();
      return;
    }

    // Second click: validate + send
    var name = form.name.value.trim();
    var email = form.email.value.trim();
    var phone = form.phone.value.trim();
    if (!name || !email || !phone) { setMsg("Please fill in your name, email and phone.", false); return; }

    el.continue.disabled = true;
    setMsg("Sending your request…", true);

    var fd = new FormData();
    fd.append("mode", "booking");
    fd.append("date", state.date);
    fd.append("time", state.time);
    fd.append("language", state.language);
    fd.append("adults", state.adults);
    fd.append("children", state.children);
    fd.append("private", state.isPrivate ? "yes" : "no");
    fd.append("name", name);
    fd.append("email", email);
    fd.append("phone", phone);

    fetch(ENDPOINT, { method: "POST", body: fd, mode: "no-cors" })
      .then(function () {
        form.querySelector(".book-price").style.display = "none";
        el.continue.style.display = "none";
        el.contact.hidden = true;
        setMsg("✓ Request sent! We'll confirm your " + prettyDate(state.date) + " tour by email shortly.", true);
      })
      .catch(function () {
        el.continue.disabled = false;
        setMsg("Something went wrong. Please email info@rootsandroadsbcn.com and we'll help.", false);
      });
  });

  /* ---- Init ---------------------------------------------- */
  (function init() {
    var now = new Date();
    state.viewY = now.getFullYear(); state.viewM = now.getMonth();
    state.language = el.language.value || "English";
    setStepperDisabled();
    recalcPrice();
  })();
})();
