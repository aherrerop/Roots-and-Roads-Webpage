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

  /* ---- Share panel ----------------------------------------- */
  // The "Share" button above the booking box opens a small panel with the
  // usual destinations. The link + prefilled text are built from THIS page,
  // so every share points at our own Roots & Roads tour page — never a third
  // party's. Guarded on the button, so this file stays inert on other pages.
  var shareBtn = document.getElementById("share-btn");
  var shareModal = document.getElementById("share-modal");
  if (shareBtn && shareModal) {
    // Canonical page URL (falls back to the address bar, minus any #hash/query).
    var canon = document.querySelector('link[rel="canonical"]');
    var shareUrl = (canon && canon.href) || (location.origin + location.pathname);
    // Share text = the page title, which already carries "— Roots & Roads".
    var shareText = (document.title || "Roots & Roads").trim();
    var eu = encodeURIComponent(shareUrl);
    var et = encodeURIComponent(shareText);

    // Point each destination at our page.
    function setHref(id, href) { var a = document.getElementById(id); if (a) a.setAttribute("href", href); }
    setHref("share-email", "mailto:?subject=" + et + "&body=" + encodeURIComponent(shareText + "\n\n" + shareUrl));
    setHref("share-fb", "https://www.facebook.com/sharer/sharer.php?u=" + eu);
    setHref("share-wa", "https://wa.me/?text=" + encodeURIComponent(shareText + " " + shareUrl));
    setHref("share-tw", "https://twitter.com/intent/tweet?text=" + et + "&url=" + eu);

    function openShare() {
      shareModal.hidden = false;
      shareBtn.setAttribute("aria-expanded", "true");
      document.body.style.overflow = "hidden";
    }
    function closeShare() {
      shareModal.hidden = true;
      shareBtn.setAttribute("aria-expanded", "false");
      document.body.style.overflow = "";
    }
    shareBtn.addEventListener("click", openShare);
    shareModal.querySelectorAll("[data-share-close]").forEach(function (el) {
      el.addEventListener("click", closeShare);
    });
    document.addEventListener("keydown", function (e) {
      if (e.key === "Escape" && !shareModal.hidden) closeShare();
    });

    // Copy link: write to the clipboard, confirm inline, then restore the label.
    var copyBtn = document.getElementById("share-copy");
    var copyLab = document.getElementById("share-copy-lab");
    if (copyBtn && copyLab) {
      var restoreT;
      var confirmCopy = function () {
        copyLab.textContent = "Link copied!";
        clearTimeout(restoreT);
        restoreT = setTimeout(function () { copyLab.textContent = "Copy link"; }, 1800);
      };
      var fallbackCopy = function () {
        var ta = document.createElement("textarea");
        ta.value = shareUrl; ta.style.position = "fixed"; ta.style.opacity = "0";
        document.body.appendChild(ta); ta.focus(); ta.select();
        try { document.execCommand("copy"); confirmCopy(); } catch (e) {}
        document.body.removeChild(ta);
      };
      copyBtn.addEventListener("click", function () {
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard.writeText(shareUrl).then(confirmCopy, fallbackCopy);
        } else {
          fallbackCopy();
        }
      });
    }

    // Clicking a share destination closes the panel (it opens in a new tab / app).
    shareModal.querySelectorAll("a.share-opt").forEach(function (a) {
      a.addEventListener("click", function () { setTimeout(closeShare, 0); });
    });
  }
})();
