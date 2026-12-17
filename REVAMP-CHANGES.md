# Website Revamp — Change Log

Branch: `website-revamp` (nothing merged to `main`/live yet).
The **guide portal is untouched** — no change here affects `guide/`, `guide-staging/`,
`apps-script/`, or any Apps Script deployment. This is a pure static front-end revamp.

---

## What the revamp is

A new, premium front-end for would-be guests, based on the Canva design draft
(navy + cream palette, Fredoka display font, Lora serif accents). Three core pages —
**Home**, **3-in-1 Tour**, **Contact** — now exist in **5 languages** (EN, ES, FR, DE, IT).

Copy and photos are still being refined; see "Known caveats" at the end.

---

## New & changed files

### Shared
- **`css/revamp.css`** — new shared stylesheet for every revamp page (design tokens,
  header/nav, hero, cards, reviews, footer, tour layout, GYG-style booking widget,
  contact layout, responsive rules). Added the **language-switcher** styles (`.nav-lang`).

### English (hand-authored, canonical SEO page)
- **`index.html`** — new Home (hero, banner, photo trio, intro, reviews, footer).
- **`tour/index.html`** — new 3-in-1 Tour page with GYG-style booking widget
  (participant steppers, month calendar, time slots, live total).
- **`contact/index.html`** — new Contact page (info column + message form that opens a
  pre-filled email; no backend yet).
- Language switcher (`EN · ES · FR · DE · IT`) added to all three.

### New language versions (ES / FR / DE / IT)
Generated from one shared template so all languages stay in parity:
- `es/index.html`, `es/tour/index.html`, `es/contact/index.html`
- `fr/index.html`, `fr/tour/index.html`, `fr/contact/index.html`
- `de/index.html`, `de/tour/index.html`, `de/contact/index.html`
- `it/index.html`, `it/tour/index.html`, `it/contact/index.html`

Each is a full translation of the EN page — nav, hero, copy, reviews, tour highlights,
route, "good to know", booking widget (including localized month names, weekday headers,
date formatting and "traveler/travelers" wording), and the contact form (labels,
placeholders, consent, email subject/body).

> Note: the old `es/`, `fr/`, `de/`, `it/` homepages used the previous design
> (`main_css.css`) and have been replaced by the new design. Their other subpages
> (SEO landing pages, free-tour pages, etc.) are untouched in this pass.

### New images — `images/revamp/`
Optimized `.webp` from the "NEW WEBSITE PICS" Drive folder:
`sagrada_hero`, `gothic_alley`, `gaudi_facade`, `placa_catalunya`, `lleo_morera`,
`placa_rei`, `sfn_square`, plus `footer_pattern.png`.

---

## Design details applied
- Navy `#0e3a5b` + cream `#fbf8f2` palette, terracotta `#c56a3f` accent, gold `#e0a435` stars.
- Self-hosted **Fredoka** wordmark/display; **Lora** italic serif for section headings.
- Premium polish pass: refined spacing/margins, typographic scale, layered shadows,
  rounded cards, social-proof rating block (4.9 · 39 reviews).
- GYG-style booking widget replicating the GetYourGuide reservation flow.
- Contact page modeled on the propapropteu two-column (info + form) pattern, restyled to R&R.
- Language switcher in the header on every page (collapses into the mobile menu).

---

## Known caveats (before go-live)
1. **Sagrada hero photo** (`images/revamp/sagrada_hero.webp`) is only 720px wide — needs a
   hi-res replacement before launch.
2. **Booking checkout** has no backend yet — "Book now" currently links to Contact.
   (Stripe prepay + discount codes = Goal 2, later.)
3. **Contact form** has no backend — it opens a pre-filled email (`mailto:`). Backend = Goal 2.
4. Language switcher links point to each language's **home** (not the same page type);
   per-page hreflang mapping can be added with the AI/SEO work (Goal 3).
