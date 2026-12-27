/* ============================================================
   Roots & Roads V2 — shared UI behaviour
   - Home: reveal the sticky top bar once the hero nav scrolls away
   - Mobile nav toggle
   - Expanded, scrollable gallery lightbox (click any image to browse all)
   - Reviews carousel arrows (forwards + backwards)
   ============================================================ */
(function () {
  "use strict";

  /* ---- Sticky top bar reveal (home only) ------------------- */
  var autoBar = document.querySelector(".topbar--auto");
  var heroNav = document.getElementById("hero-nav");
  if (autoBar && heroNav && "IntersectionObserver" in window) {
    var barObserver = new IntersectionObserver(function (entries) {
      entries.forEach(function (e) {
        autoBar.classList.toggle("is-visible", e.boundingClientRect.top < 0);
      });
    }, { threshold: 0 });
    barObserver.observe(heroNav);
  }

  /* ---- Language dropdown (phones) -------------------------- */
  // On phones the languages collapse to a single "EN v" button; tapping it
  // opens the list. Tapping anywhere else (or another trigger) closes it.
  var langToggles = document.querySelectorAll(".lang-toggle");
  function closeLangMenus(except) {
    document.querySelectorAll(".nav-lang.open").forEach(function (w) {
      if (w === except) return;
      w.classList.remove("open");
      var b = w.querySelector(".lang-toggle");
      if (b) b.setAttribute("aria-expanded", "false");
    });
  }
  langToggles.forEach(function (btn) {
    btn.addEventListener("click", function (e) {
      e.stopPropagation();
      var wrap = btn.closest(".nav-lang");
      if (!wrap) return;
      closeLangMenus(wrap);
      var open = wrap.classList.toggle("open");
      btn.setAttribute("aria-expanded", open ? "true" : "false");
    });
  });
  document.addEventListener("click", function () { closeLangMenus(null); });

  /* ---- Expanded gallery lightbox --------------------------- */
  // Every image tagged [data-lightbox] on the page joins one browsable
  // gallery. Images inside a hidden [data-gallery-pool] are NOT shown in
  // the preview but DO appear in the expanded gallery (add more there).
  var lb = document.getElementById("lightbox");
  if (lb) {
    var lbImg = lb.querySelector(".lightbox-main img");
    var lbThumbs = lb.querySelector(".lightbox-thumbs");
    var lbClose = lb.querySelector(".lightbox-close");
    var lbPrev = lb.querySelector(".lb-prev");
    var lbNext = lb.querySelector(".lb-next");

    // Build the image list (previews first, then pool extras), de-duped.
    var nodes = Array.prototype.slice.call(document.querySelectorAll("[data-lightbox]"));
    var seen = {};
    var imgs = [];
    nodes.forEach(function (n) {
      var src = n.getAttribute("data-full") || n.getAttribute("src");
      if (!src || seen[src]) return;
      seen[src] = true;
      imgs.push({ src: src, alt: n.getAttribute("alt") || "" });
    });
    var idx = 0;

    // Thumb strip
    if (lbThumbs && imgs.length > 1) {
      imgs.forEach(function (im, i) {
        var t = document.createElement("img");
        t.src = im.src; t.alt = "";
        t.addEventListener("click", function () { show(i); });
        lbThumbs.appendChild(t);
      });
    }

    function show(i) {
      idx = (i + imgs.length) % imgs.length;
      lbImg.src = imgs[idx].src;
      lbImg.alt = imgs[idx].alt;
      if (lbThumbs) lbThumbs.querySelectorAll("img").forEach(function (t, j) { t.classList.toggle("active", j === idx); });
    }
    function open(src) {
      var i = imgs.findIndex(function (im) { return im.src === src; });
      show(i < 0 ? 0 : i);
      lb.classList.add("open");
      document.body.style.overflow = "hidden";
    }
    function close() { lb.classList.remove("open"); lbImg.src = ""; document.body.style.overflow = ""; }

    nodes.forEach(function (n) {
      n.addEventListener("click", function () { open(n.getAttribute("data-full") || n.getAttribute("src")); });
    });
    if (lbPrev) lbPrev.addEventListener("click", function () { show(idx - 1); });
    if (lbNext) lbNext.addEventListener("click", function () { show(idx + 1); });
    lbClose.addEventListener("click", close);
    lb.addEventListener("click", function (e) { if (e.target === lb || e.target.classList.contains("lightbox-main")) close(); });
    document.addEventListener("keydown", function (e) {
      if (!lb.classList.contains("open")) return;
      if (e.key === "Escape") close();
      if (e.key === "ArrowLeft") show(idx - 1);
      if (e.key === "ArrowRight") show(idx + 1);
    });
  }

  /* ---- Reviews carousel arrows (forwards + backwards) ------- */
  var track = document.querySelector(".reviews-track");
  var prev = document.querySelector(".reviews-arrow-left");
  var next = document.querySelector(".reviews-arrow-right");
  if (track && prev && next) {
    function step() {
      var card = track.querySelector(".review-card");
      if (!card) return 320;
      var gap = parseInt(getComputedStyle(track).gap) || 20;
      return card.offsetWidth + gap;
    }
    function updateArrows() {
      prev.disabled = track.scrollLeft <= 4;
      next.disabled = track.scrollLeft + track.clientWidth >= track.scrollWidth - 4;
    }
    prev.addEventListener("click", function () { track.scrollBy({ left: -step(), behavior: "smooth" }); });
    next.addEventListener("click", function () { track.scrollBy({ left: step(), behavior: "smooth" }); });
    track.addEventListener("scroll", updateArrows);
    window.addEventListener("resize", updateArrows);
    updateArrows();
  }
})();
