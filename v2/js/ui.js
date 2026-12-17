/* ============================================================
   Roots & Roads V2 — shared UI behaviour
   - Home: reveal the sticky top bar once the hero nav scrolls away
   - Mobile nav toggle
   - Lightbox (click any gallery image to view full screen)
   - Reviews carousel arrows (tour page)
   ============================================================ */
(function () {
  "use strict";

  /* ---- Sticky top bar reveal (home only) ------------------- */
  // The home page shows its navigation at the bottom of the navy hero.
  // A fixed navy bar (.topbar--auto) stays hidden until the hero nav
  // scrolls out of view, then slides down and stays pinned.
  var autoBar = document.querySelector(".topbar--auto");
  var heroNav = document.getElementById("hero-nav");
  if (autoBar && heroNav && "IntersectionObserver" in window) {
    // Reveal the bar only once the hero nav has scrolled ABOVE the viewport
    // top (top < 0). While the hero nav is still on screen or below the fold
    // (top >= 0), keep the bar hidden.
    var barObserver = new IntersectionObserver(function (entries) {
      entries.forEach(function (e) {
        autoBar.classList.toggle("is-visible", e.boundingClientRect.top < 0);
      });
    }, { threshold: 0 });
    barObserver.observe(heroNav);
  }

  /* ---- Mobile nav toggle ----------------------------------- */
  document.querySelectorAll(".nav-toggle").forEach(function (btn) {
    btn.addEventListener("click", function () {
      var links = btn.closest(".nav").querySelector(".nav-links");
      if (links) {
        var open = links.classList.toggle("open");
        btn.setAttribute("aria-expanded", open ? "true" : "false");
      }
    });
  });

  /* ---- Lightbox -------------------------------------------- */
  // Any image tagged data-lightbox opens full screen on click.
  var lb = document.getElementById("lightbox");
  if (lb) {
    var lbImg = lb.querySelector("img");
    var lbClose = lb.querySelector(".lightbox-close");

    function openLightbox(src, alt) {
      lbImg.src = src;
      lbImg.alt = alt || "";
      lb.classList.add("open");
      document.body.style.overflow = "hidden";
    }
    function closeLightbox() {
      lb.classList.remove("open");
      lbImg.src = "";
      document.body.style.overflow = "";
    }

    document.querySelectorAll("[data-lightbox]").forEach(function (img) {
      img.addEventListener("click", function () {
        openLightbox(img.getAttribute("data-full") || img.src, img.alt);
      });
    });
    lbClose.addEventListener("click", closeLightbox);
    lb.addEventListener("click", function (e) { if (e.target === lb) closeLightbox(); });
    document.addEventListener("keydown", function (e) {
      if (e.key === "Escape" && lb.classList.contains("open")) closeLightbox();
    });
  }

  /* ---- Reviews carousel arrows (tour page) ----------------- */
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
