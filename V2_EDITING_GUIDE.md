# Roots & Roads — V2 website editing guide

This is the new website living at **`rootsandroadsbcn.com/v2/`**. The old live
site and the Guide Portal are **not touched** by any of this — V2 is a separate
set of files under the `v2/` folder.

This guide shows you **what each part of the site is called**, **which file it
lives in**, and **exactly where to change a font, a size, a colour, a margin or
an image** — so you can keep editing it yourself.

---

## 1. Where everything lives

| File | What it is |
|------|------------|
| `v2/index.html` | **Home** page |
| `v2/tour/index.html` | **3-in-1 Tour** page |
| `v2/contact/index.html` | **Contact** page |
| `v2/css/site.css` | **All styling** (colours, fonts, sizes, spacing) — shared by all three pages |
| `v2/js/booking.js` | The **booking widget** logic (calendar + availability + price) |
| `v2/js/ui.js` | Menu, photo gallery pop-up, reviews arrows |
| `v2/js/contact.js` | Sends the contact form |
| `images/revamp/…` | Photos used by V2 |

### How to preview it on your computer
The pages are plain files. The quickest way to see them:
double-click `v2/index.html`. For the booking calendar to load real
availability you need them served over http (how GitHub Pages serves them),
but the layout, text and styling all show from a double-click.

### How changes go live
1. Edit a file and save.
2. Commit it to the `website-revamp` branch (your usual commit).
3. When you want it live, the `v2/` folder is copied onto `main` and pushed —
   GitHub Pages rebuilds in 1–2 minutes and `rootsandroadsbcn.com/v2/` updates.

---

## 2. The one place to change fonts, sizes, colours and spacing

Open **`v2/css/site.css`**. The **very top** of the file is a block called
`:root { … }`. **Every adjustable value is there**, grouped and commented.
You change the value once and it updates everywhere on the site.

**How to use it:** press **Ctrl+F**, type the variable name (they all start with
`--`), and change the number or colour after the `:`. Save. Done.

> Example: to make the big "Roots & Roads" title smaller, Ctrl+F for
> `--fs-hero-title` and lower the last number (`5.4rem`).

Here are the groups (the comment in the file after each tells you what it does):

### Colours — `Ctrl+F: COLOURS`
| Variable | Controls |
|----------|----------|
| `--color-navy` | The main dark blue (hero, titles, buttons) |
| `--color-cream` | Page background |
| `--color-gold` | Review stars |
| `--color-brown` | Route numbers + the "Tour ends" line |
| `--color-blue` | Booking buttons + the blue review bars |
| `--color-text` | Normal body text |
| `--color-muted` | Light grey secondary text |
| …and more, each commented | |

### Fonts (which typeface) — `Ctrl+F: FONTS`
| Variable | Used for |
|----------|----------|
| `--font-display` | Fredoka — big titles, labels, nav |
| `--font-serif` | Lora italic — the "Rooted in History" style headings & subtitle |
| `--font-script` | Permanent Marker — the brush "Roots & Roads" in the footer |
| `--font-body` | Normal paragraph text |

> To swap a font everywhere, change the first name inside these variables.

### Text sizes — `Ctrl+F: FONT SIZES` and `HEADING SIZES`
| Variable | Controls |
|----------|----------|
| `--fs-body` | Normal paragraph size |
| `--fs-hero-title` | "Roots & Roads" home title |
| `--fs-hero-tagline` | "Trace the past…" line |
| `--fs-tour-title` | The tour page title (two lines) |
| `--fs-serif-head` | Italic section headings |
| `--fs-highlights` | The Highlights items (made bigger per your note) |
| `--fs-route-label` | "The Route" heading size |

> Sizes like `clamp(3rem, 7.4vw, 5.4rem)` mean *minimum, auto-scale, maximum*.
> Change the **last** number to set the size on a normal computer screen.

### Spacing & margins — `Ctrl+F: SPACING` and `SECTION PADDING`
| Variable | Controls |
|----------|----------|
| `--pad-x` | Left/right page margin |
| `--space-section` | Top/bottom space around each big section |
| `--space-block` | Space between blocks on the tour page |
| `--maxw` | How wide the content can get |

### Hero (home top) — `Ctrl+F: HERO`
| Variable | Controls |
|----------|----------|
| `--hero-photo-h` | **Height of the hero photo** (the one on the right) |
| `--hero-pad-top` | Blue space above the hero content |
| `--hero-nav-space` | Blue margin **below** the hero (equals the banner height) |
| `--hero-title-gap` | Gap between the title and the tagline |
| `--hero-tagline-gap` | Gap between the tagline and the nav row |

### Image sizes — `Ctrl+F: IMAGE SIZES`
| Variable | Controls |
|----------|----------|
| `--banner-maxw` | Width of the home wide banner + square trio |
| `--banner-ratio` | Shape of the home wide banner |
| `--gallery-main-ratio` | Shape of the tour's main gallery image |

### Rounded corners — `Ctrl+F: RADII`
`--radius`, `--radius-sm`, `--radius-pill` — set 0 anywhere you want sharp corners.

### Booking card — `Ctrl+F: BOOKING CARD`
| Variable | Controls |
|----------|----------|
| `--book-bg` | Card background (now white) |
| `--book-maxw` | How wide the card is (keeps it compact) |
| `--book-pad` | Inner padding |
| `--book-field` | The grey selector fields |

---

## 3. The Home page — what each part is called

![Home page](docs/v2-screenshots/01-home.jpg)

| On the page | Name / CSS class | File |
|-------------|------------------|------|
| Whole blue top area | **Hero** — `.hero` | `v2/index.html` |
| "Discover Barcelona with" | Hero kicker — `.hero-kicker` | |
| "Roots & Roads" | Hero title — `.hero-title` | |
| "Trace the past…" | Hero tagline — `.hero-tagline` | |
| Photo on the right | Hero photo — `.hero-photo` (height = `--hero-photo-h`) | |
| HOME / 3-IN-1 TOUR / CONTACT + EN ES FR DE IT | Hero nav — `.hero-nav` | |
| Wide photo under the hero | Banner — `.banner` | |
| Three square photos | Card trio — `.card-trio` / each is `.photo-card` | |
| "Rooted in History…" + text | Intro — `.intro` (heading `.serif-head`) | |
| The three star quotes | Testimonials — `.testimonial` | |
| Brush "Roots & Roads" photo band | Footer band — `.footer-band` | |
| Dark bar with email + icons | Footer bar — `.footer-bar` | |

**Sticky banner:** when you scroll down, the navy bar (`.topbar`) slides in and
pins to the top. Its height is `--topbar-h` (68px). It is left unchanged, as you
asked.

> Clicking any home photo opens the **pop-up gallery** (you can browse all
> photos with the arrows). That is `.lightbox`, handled by `v2/js/ui.js`.

---

## 4. The 3-in-1 Tour page — what each part is called

![Tour page](docs/v2-screenshots/02-tour.jpg)

| On the page | Name / CSS class | File |
|-------------|------------------|------|
| "Barcelona 3-in-1 Walking Tour: / Sagrada Família…" | Tour title — `.tour-title` (two lines) | `v2/tour/index.html` |
| Big photo + 4 thumbnails | Gallery — `.tour-gallery-main` + `.tour-thumbs` | |
| "Three of Barcelona's icons…" | Subtitle — `.tour-lead` | |
| "Loved by English speakers…" | `.tour-loved` | |
| HIGHLIGHTS list | `.highlights` (size = `--fs-highlights`) | |
| THE ROUTE list | `.route` (numbers = `--color-brown`) | |
| "Tour ends at Plaça del Rei" | `.route-end` — simple brown line with the checkered flag | |
| GOOD TO KNOW icons | `.gtk` | |
| The booking box on the right | Booking card — `.book` (see §5) | |
| WHAT TRAVELERS LOVED score + bars | `.review-summary` (bars = `.rs-fill`, blue) | |
| The review cards that scroll | `.reviews-carousel` / each `.review-card` | |

### Adding more gallery photos
In `v2/tour/index.html`, find the block commented
`Extra photos: shown only inside the expanded gallery`. Add more lines like:
```html
<img data-lightbox src="/images/revamp/your-new-photo.webp" alt="Describe it" />
```
Any image with `data-lightbox` shows in the pop-up gallery. The first four under
`.tour-thumbs` are the preview; everything in the hidden pool shows only when the
gallery is opened. Put the file in `images/revamp/` first.

### The reviews
The score, the four bars and the review cards are plain text in the HTML — edit
the numbers and the quotes directly. Bar length is the `width:` on each
`.rs-fill` (e.g. `width:98%`). The four categories are **Guide, Value for money,
Comfortable pace, Guide clarity**.

---

## 5. The booking card and how availability works

![Booking calendar](docs/v2-screenshots/03-booking-calendar.jpg)
![Booking options](docs/v2-screenshots/03b-booking-options.jpg)

**How it behaves (GetYourGuide style):**
1. Choose **Adults** and **Children**, and the **language**.
2. Click **Check availability** (or the **Select date** field) → the **calendar**
   opens. Days the manager has open are dark/clickable; closed and past days are
   greyed out.
3. Pick a date → a box appears below with that day's **start times**
   (e.g. 10:30 AM / 3:30 PM), a **Private tour** tick, the **price** and
   **Continue**.
4. **Continue** reveals Name / Email / Phone and sends the request.

**It uses your existing availability system.** The calendar and the times come
from the **same manager-controlled Apps Script** the rest of the business uses —
nothing new was built on the backend. In `v2/js/booking.js` that is the
`ENDPOINT` line. Open times reflect `Weekly_Schedule` / `Website_Schedule`,
per language, exactly as the portal does.

**Prices (tax-inclusive)** are set at the top of `v2/js/booking.js`:
| Variable | Meaning |
|----------|---------|
| `PRICE_ADULT` | € per adult — **already includes all taxes/fees** |
| `PRICE_CHILD` | € per child |
| `privateTotal()` | the private-tour price formula |

The price box always shows **"All taxes and fees included"** — nothing is added
on top. There is **no "pay later"** text.

---

## 6. The Contact page — what each part is called

![Contact page](docs/v2-screenshots/04-contact.jpg)

Clean lines, no boxes — underline-style fields, like the reference site.

| On the page | Name / CSS class | File |
|-------------|------------------|------|
| "Get in touch" | `.serif-head` | `v2/contact/index.html` |
| Email / WhatsApp / Barcelona / Follow us | `.contact-info` → each `.ci-row` | |
| The form | `.contact-form` (underline fields = `.cf-field`) | |

- **Email:** `info@rootsandroadsbcn.com`
- **WhatsApp:** `+34 934 520 142` (`wa.me/34934520142`)

The form delivers via FormSubmit to `info@rootsandroadsbcn.com` — see
`CONTACT_ENDPOINT` in `v2/js/contact.js`. (FormSubmit emails a one-time
confirmation link to that address on the first send; click it once and messages
start arriving.)

---

## 7. A couple of things to know

- **Languages:** the site is built in **English first**. The ES/FR/DE/IT pages
  are the next step; when we add them, each language is its own copy of these
  pages (remember: edit one language = edit all).
- **Placeholder content to replace when you have it:** the review quotes and the
  "96% of English speakers" figure are sample text; the "Good to know" icons are
  simple placeholders until you give me the exact icons from Canva.
- **Nothing here changes the live site or the Guide Portal.** Everything is under
  `/v2/`.
