/* ============================================================
   Roots & Roads V2 — booking widget
   Reuses the EXISTING live availability + booking integration
   (the same Apps Script web app the current site's main_js.js uses).
   Nothing about the backend, the manager's access or the guide
   portal changes — this only reads availability and posts a request.

   Availability: GET  <endpoint>?ym=YYYY-MM&callback=…  (JSONP)
     -> { ym, days: { "YYYY-MM-DD": [ {language,time,spotsLeft,available,status} ] } }
   Booking:      POST <endpoint>  (FormData, no-cors)
   ============================================================ */
(function () {
  "use strict";

  // Same deployment the live site already points at.
  var ENDPOINT = "https://script.google.com/macros/s/AKfycbzGjk_fmnHOqlAmiOi8U2cTMBbkv6l7awGTEGicgwk5On88XeivaD4SlJzYWAl-aw7Z/exec";

  var form = document.getElementById("booking-form");
  if (!form) return;

  // ---- Pricing (temporary; easy to adjust later) -------------
  var PRICE_ADULT = 25;     // € per adult (public group tour)
  var PRICE_CHILD = 13;     // € per child
  // Private tour: whole-group total = min(180, 25 × guests + 30)
  function privateTotal(guests) { return Math.min(180, PRICE_ADULT * guests + 30); }

  // ---- Elements ----------------------------------------------
  var langSel   = document.getElementById("tour_language");
  var adultCount = document.getElementById("adult-count");
  var childCount = document.getElementById("child-count");
  var privateChk = document.getElementById("book-private");
  var totalEl   = document.getElementById("book-total-val");

  var calTitle = document.getElementById("rr-cal-title");
  var calPrev  = document.getElementById("rr-cal-prev");
  var calNext  = document.getElementById("rr-cal-next");
  var calGrid  = document.getElementById("rr-cal-grid");
  var calSelected = document.getElementById("rr-cal-selected");
  var slotsBox = document.getElementById("tour-time-options");

  var dateHidden = document.getElementById("tour_date");
  var timeHidden = document.getElementById("tour_time");
  var contactBox = document.getElementById("book-contact");
  var submitBtn  = form.querySelector(".booking-submit");
  var msgEl      = document.getElementById("book-msg");

  // ---- Localization (follows <html lang>) --------------------
  var LANG = (document.documentElement.lang || "en").slice(0, 2).toLowerCase();
  var LOCALE = { en: "en-GB", es: "es-ES", fr: "fr-FR", de: "de-DE", it: "it-IT" }[LANG] || "en-GB";
  var T = {
    en: { choose: "Pick a date to see times.", none: "No tours on this date.", selected: "Selected:", closed: "Sold out", sending: "Sending…", book: "Request to book", ok: "Thank you! We've received your request and will email you shortly to confirm.", err: "Something went wrong. Please try again or email us directly.", total: "Total", from: "from", need: "Please choose a date and time." },
    es: { choose: "Elige una fecha para ver horarios.", none: "No hay tours en esta fecha.", selected: "Seleccionado:", closed: "Agotado", sending: "Enviando…", book: "Solicitar reserva", ok: "¡Gracias! Hemos recibido tu solicitud y te escribiremos pronto para confirmar.", err: "Algo ha salido mal. Inténtalo de nuevo o escríbenos directamente.", total: "Total", from: "desde", need: "Elige una fecha y una hora." },
    fr: { choose: "Choisissez une date pour voir les horaires.", none: "Aucun tour à cette date.", selected: "Sélectionné :", closed: "Complet", sending: "Envoi…", book: "Demander à réserver", ok: "Merci ! Nous avons bien reçu votre demande et vous écrirons bientôt pour confirmer.", err: "Une erreur s'est produite. Réessayez ou écrivez-nous directement.", total: "Total", from: "à partir de", need: "Choisissez une date et un horaire." },
    de: { choose: "Wählen Sie ein Datum, um Zeiten zu sehen.", none: "Keine Touren an diesem Datum.", selected: "Ausgewählt:", closed: "Ausgebucht", sending: "Senden…", book: "Buchung anfragen", ok: "Vielen Dank! Wir haben Ihre Anfrage erhalten und melden uns in Kürze per E-Mail.", err: "Etwas ist schiefgelaufen. Bitte versuchen Sie es erneut oder schreiben Sie uns direkt.", total: "Gesamt", from: "ab", need: "Bitte wählen Sie Datum und Uhrzeit." },
    it: { choose: "Scegli una data per vedere gli orari.", none: "Nessun tour in questa data.", selected: "Selezionato:", closed: "Esaurito", sending: "Invio…", book: "Richiedi prenotazione", ok: "Grazie! Abbiamo ricevuto la tua richiesta e ti scriveremo a breve per confermare.", err: "Qualcosa è andato storto. Riprova o scrivici direttamente.", total: "Totale", from: "da", need: "Scegli una data e un orario." }
  }[LANG] || null;
  var t = T || { choose: "Pick a date to see times.", none: "No tours on this date.", selected: "Selected:", closed: "Sold out", sending: "Sending…", book: "Request to book", ok: "Thank you! We'll email you to confirm.", err: "Something went wrong.", total: "Total", from: "from", need: "Please choose a date and time." };

  // ---- State -------------------------------------------------
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var viewYear = today.getFullYear(), viewMonth = today.getMonth();
  var selectedISO = "", selectedTime = "";
  var monthSlots = {};   // { iso: [ {language,time,spotsLeft,available} ] }

  // ---- Helpers -----------------------------------------------
  function pad2(n) { return String(n).padStart(2, "0"); }
  function ymKey(y, m) { return y + "-" + pad2(m + 1); }
  function isoDate(y, m, d) { return y + "-" + pad2(m + 1) + "-" + pad2(d); }
  function isoToDate(iso) { var p = iso.split("-").map(Number); return new Date(p[0], p[1] - 1, p[2]); }
  function mondayIndex(date) { return (date.getDay() + 6) % 7; }
  function selectedLanguage() { return String(langSel ? langSel.value : "English").trim(); }
  function adults() { return Number(adultCount.textContent) || 0; }
  function children() { return Number(childCount.textContent) || 0; }
  function guests() { return adults() + children(); }
  function timeToMin(s) {
    s = String(s || "").trim();
    var ap = s.match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/i);
    if (ap) { var h = Number(ap[1]); if (ap[3].toUpperCase() === "PM" && h !== 12) h += 12; if (ap[3].toUpperCase() === "AM" && h === 12) h = 0; return h * 60 + Number(ap[2]); }
    var hm = s.match(/^(\d{1,2}):(\d{2})$/); if (hm) return Number(hm[1]) * 60 + Number(hm[2]);
    return 99999;
  }

  // ---- Pricing display ---------------------------------------
  function recalcTotal() {
    var total = privateChk && privateChk.checked
      ? privateTotal(guests())
      : PRICE_ADULT * adults() + PRICE_CHILD * children();
    totalEl.textContent = "€" + total;
  }

  // ---- Availability (JSONP, same contract as main_js.js) -----
  function normalizeSlot(s) {
    var status = String(s.status || "").toUpperCase();
    var spots = Number(s.spotsLeft != null ? s.spotsLeft : (s.spots_left != null ? s.spots_left : 0));
    return {
      language: String(s.language || "").trim(),
      time: String(s.time || "").trim(),
      spotsLeft: spots,
      available: s.available === true && !status.startsWith("CLOSED") && spots > 0
    };
  }
  function fetchMonth(ym) {
    return new Promise(function (resolve) {
      var cb = "rrV2Avail_" + Date.now() + "_" + Math.floor(Math.random() * 1e5);
      var script = document.createElement("script");
      window[cb] = function (json) {
        var out = {};
        try {
          if (json && json.days) Object.keys(json.days).forEach(function (iso) {
            out[iso] = Array.isArray(json.days[iso]) ? json.days[iso].map(normalizeSlot) : [];
          });
        } catch (e) { /* ignore malformed payload */ }
        delete window[cb]; script.remove(); resolve(out);
      };
      script.onerror = function () { delete window[cb]; script.remove(); resolve({}); };
      script.src = ENDPOINT + (ENDPOINT.indexOf("?") > -1 ? "&" : "?") + "ym=" + encodeURIComponent(ym) + "&callback=" + cb + "&t=" + Date.now();
      document.body.appendChild(script);
    });
  }
  // All slots for a date in the selected language (keeps closed ones so we can grey them).
  function slotsForDate(iso) {
    var lang = selectedLanguage().toLowerCase();
    return (monthSlots[iso] || [])
      .filter(function (s) { return s.language.toLowerCase() === lang; })
      .sort(function (a, b) { return timeToMin(a.time) - timeToMin(b.time); });
  }
  function openSlotsForDate(iso) { return slotsForDate(iso).filter(function (s) { return s.available; }); }

  // ---- Calendar rendering ------------------------------------
  function dayState(btn, iso) {
    var d = isoToDate(iso); d.setHours(0, 0, 0, 0);
    var past = d < today;
    var open = openSlotsForDate(iso).length > 0;
    btn.classList.toggle("is-past", past);
    btn.classList.toggle("is-open", !past && open);
    btn.classList.toggle("is-closed", !past && !open);
    btn.disabled = past || !open;
  }
  function renderSlots() {
    selectedTime = ""; timeHidden.value = ""; slotsBox.innerHTML = "";
    if (!selectedISO) { slotsBox.innerHTML = '<p class="slot-placeholder">' + t.choose + "</p>"; return; }
    var all = slotsForDate(selectedISO);
    if (!all.length) { slotsBox.innerHTML = '<p class="slot-placeholder">' + t.none + "</p>"; return; }
    all.forEach(function (s) {
      var b = document.createElement("button");
      b.type = "button"; b.className = "slot"; b.dataset.time = s.time;
      // Show every shift; grey out (disable) the closed one, keep the open one clickable.
      b.innerHTML = s.time + (s.available ? "" : " <small>" + t.closed + "</small>");
      b.disabled = !s.available;
      if (s.available) b.addEventListener("click", function () {
        selectedTime = s.time; timeHidden.value = s.time;
        slotsBox.querySelectorAll(".slot").forEach(function (x) { x.classList.toggle("sel", x.dataset.time === selectedTime); });
        if (contactBox) contactBox.hidden = false;
      });
      slotsBox.appendChild(b);
    });
  }
  function renderCalendar() {
    calTitle.textContent = new Date(viewYear, viewMonth, 1).toLocaleString(LOCALE, { month: "long", year: "numeric" });
    calPrev.disabled = (viewYear === today.getFullYear() && viewMonth === today.getMonth());
    calGrid.innerHTML = '<p class="cal-loading">…</p>';
    return fetchMonth(ymKey(viewYear, viewMonth)).then(function (data) {
      monthSlots = data;
      calGrid.innerHTML = "";
      var firstIdx = mondayIndex(new Date(viewYear, viewMonth, 1));
      var days = new Date(viewYear, viewMonth + 1, 0).getDate();
      for (var i = 0; i < firstIdx; i++) {
        var blank = document.createElement("button"); blank.className = "is-blank"; blank.disabled = true; blank.tabIndex = -1; calGrid.appendChild(blank);
      }
      for (var d = 1; d <= days; d++) {
        var iso = isoDate(viewYear, viewMonth, d);
        var btn = document.createElement("button");
        btn.type = "button"; btn.textContent = String(d); btn.dataset.date = iso;
        dayState(btn, iso);
        btn.addEventListener("click", (function (iso, btn) { return function () {
          if (btn.disabled) return;
          selectedISO = iso; dateHidden.value = iso;
          calGrid.querySelectorAll("button").forEach(function (x) { x.classList.toggle("sel", x.dataset.date === selectedISO); });
          var pretty = isoToDate(iso).toLocaleDateString(LOCALE, { weekday: "long", day: "numeric", month: "long" });
          calSelected.textContent = t.selected + " " + pretty;
          renderSlots();
        }; })(iso, btn));
        calGrid.appendChild(btn);
      }
    });
  }

  // ---- Steppers ----------------------------------------------
  function bump(el, delta, min) {
    var v = Math.max(min, (Number(el.textContent) || 0) + delta);
    el.textContent = v; recalcTotal();
  }
  form.querySelectorAll("[data-step]").forEach(function (b) {
    b.addEventListener("click", function () {
      var s = b.dataset.step;
      if (s === "adult-inc") bump(adultCount, 1, 1);
      if (s === "adult-dec") bump(adultCount, -1, 1);
      if (s === "child-inc") bump(childCount, 1, 0);
      if (s === "child-dec") bump(childCount, -1, 0);
      // adult minus disabled at 1, child minus disabled at 0
      form.querySelector('[data-step="adult-dec"]').disabled = adults() <= 1;
      form.querySelector('[data-step="child-dec"]').disabled = children() <= 0;
    });
  });
  if (privateChk) privateChk.addEventListener("change", recalcTotal);

  // ---- Language change re-reads availability for that language
  if (langSel) langSel.addEventListener("change", function () {
    selectedISO = ""; selectedTime = ""; dateHidden.value = ""; timeHidden.value = "";
    calSelected.textContent = ""; if (contactBox) contactBox.hidden = true;
    renderSlots(); renderCalendar();
  });

  // ---- Month nav ---------------------------------------------
  calPrev.addEventListener("click", function () { if (calPrev.disabled) return; viewMonth--; if (viewMonth < 0) { viewMonth = 11; viewYear--; } resetSel(); renderCalendar(); });
  calNext.addEventListener("click", function () { viewMonth++; if (viewMonth > 11) { viewMonth = 0; viewYear++; } resetSel(); renderCalendar(); });
  function resetSel() { selectedISO = ""; selectedTime = ""; dateHidden.value = ""; timeHidden.value = ""; calSelected.textContent = ""; if (contactBox) contactBox.hidden = true; renderSlots(); }

  // ---- Submit (reveal contact → POST request) ----------------
  form.addEventListener("submit", function (e) {
    e.preventDefault();
    if (msgEl) { msgEl.textContent = ""; msgEl.className = "book-msg"; }
    if (!selectedISO || !selectedTime) { if (msgEl) { msgEl.textContent = t.need; msgEl.className = "book-msg err"; } return; }

    var data = new FormData(form);
    data.set("language", selectedLanguage());
    data.set("guests", String(guests()));
    data.set("adults", String(adults()));
    data.set("children", String(children()));
    data.set("tour_date", selectedISO);
    data.set("tour_time", selectedTime);
    data.set("private", privateChk && privateChk.checked ? "yes" : "no");
    data.set("tour", "Barcelona 3-in-1");
    data.set("consent", "yes");
    var phone = String(data.get("phone") || ""); data.set("phone", phone.replace(/\s+/g, ""));

    submitBtn.disabled = true; submitBtn.textContent = t.sending;
    fetch(ENDPOINT, { method: "POST", body: data, mode: "no-cors" })
      .then(function () {
        if (msgEl) { msgEl.textContent = t.ok; msgEl.className = "book-msg ok"; }
        form.reset(); adultCount.textContent = "1"; childCount.textContent = "0";
        selectedISO = ""; selectedTime = ""; dateHidden.value = ""; timeHidden.value = "";
        calSelected.textContent = ""; if (contactBox) contactBox.hidden = true;
        recalcTotal(); renderSlots(); renderCalendar();
      })
      .catch(function () { if (msgEl) { msgEl.textContent = t.err; msgEl.className = "book-msg err"; } })
      .finally(function () { submitBtn.disabled = false; submitBtn.textContent = t.book; });
  });

  // ---- Init --------------------------------------------------
  recalcTotal();
  renderSlots();
  // Load availability only as the panel approaches view (the call takes a moment).
  var started = false;
  function start() { if (started) return; started = true; renderCalendar(); }
  if ("IntersectionObserver" in window) {
    var obs = new IntersectionObserver(function (es, o) { if (es.some(function (x) { return x.isIntersecting; })) { o.disconnect(); start(); } }, { rootMargin: "600px 0px" });
    obs.observe(form);
  } else { start(); }
})();
