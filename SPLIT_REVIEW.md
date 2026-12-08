# Comprehensive engineering review — the load split & the whole booking/portal system
**Reviewer pass date:** 2026-12-07 · **Branch:** `file-read-model` · **State:** review phase (no cutover yet)

This is the "sat down cold, read the code, now tell you the truth" review you asked for. It is
**phase 1 of 4**: (1) review → (2) add safety nets / fix the cracks → (3) review again → (4) confirm done.
Nothing here has been changed yet; this is the map of what's solid, what's cracked, and what to do.

---

## 1. Loads — before vs after the split

| Path | Cold | Warm | Under overload (what bit you Dec-7) |
|---|---|---|---|
| **Before** — assemble from Sheets, shared account | ~3.7–4.7 s | ~0.15 s | **9–16 s** (live Portal Log, Dec 3) |
| **After** — read-model file, own account lane | ~0.8–2 s | ~0.12 s | n/a (not serialized behind booking triggers) |

Two independent wins:
- **Read-model file** removes per-load Sheet assembly: ~4 s → ~1 s cold.
- **Separate Google account** removes the contention that turned a 4 s load into a 9–16 s pile-up. *This* is the one that caused the wrong-guide incident (stale/slow assemble under overload).

Measured on staging + live logs; the production lane's own benchmark is staging-gated, but it reads the read-model in ~0.5 s, consistent with the "after" column.

---

## 2. System topology after the split

- **Booking project** (account: rootsandroadstours) — Gmail → sheet. Every-minute gated poll + daily audit. Writes the Portal Feed + the cross-account **stamp**. Unchanged by the split except the stamp writer.
- **Portal project** (account: **inforootsandroads**, new standalone script `11FQLGD…`) — serves guides/managers. Reads a private Drive **read-model JSON** instead of assembling from Sheets. Its own execution lane = no longer serialized behind booking's heavy triggers.
- **Source of truth stays the Sheets/ledger.** The read-model is a read-only mirror; every write still goes to Sheets. Worst case of a stale mirror = a slower (fresh-path) load, never a lost booking.

---

## 3. Subsystem review (correctness + fail-safes)

**Booking pipeline (`runBookingCore_`)** — ✅ strong.
- Every phase wrapped in `runPhase_`: one phase throwing is logged and the rest still run ("cannot miss a booking").
- Trigger entry via `safeTriggerRun_`: never throws, so Apps Script never emails the owner a failure summary; transient blips logged + swallowed, next poll retries.
- Idempotent upserts (re-processing a thread updates in place, never duplicates). Cancellations run first *and* again after modifications so a same-run reinstatement isn't wrongly cancelled.
- Audit = full re-read + `reconcileConfirmationsToBookingList_` (recovers any confirmed upcoming booking missing from the sheet) + `checkInvariants_` (duplicates / cancelled-still-active / completed-still-active).

**Portal assemble (`assembleSchedule_`)** — ✅ strong.
- One pipeline for both the live fallback and the pre-built feed, so they can't drift.
- `enforceLanguageCapability_` runs on the cold path **and** the snapshot fast path — a guide who provably can't speak a card's language is dropped from display. This is the hard block on the Dec-7 symptom.

**Read-model read (`readModelFromFile_` / `readOneReadModel_`)** — ✅ strong, fail-safe by construction.
- Three freshness gates, each "any doubt → return null → fresh Sheet path": `ver` (assign/move), `feedVer` (check-in), and the cross-project `feedSig` **stamp** (new booking from the booking project).
- `READMODEL_REQUIRE_STAMP=ON` (production): no stamp → refuse the file, serve fresh. So a mis-wired stamp can only make the portal *slower*, never stale.

**Snapshot fast path (`reapplySnapshotMutations_`)** — ✅ good, with a kill-switch.
- Re-derives each shift's guide from the fresh feed (byte-for-byte the cold rule) + re-applies overlays in the same order → output equals a cold assemble.
- Brand-new **booking** slots are built in (cannot-miss); a new empty offer slot waits for the next 5-min rebuild (no booking = nobody missed).
- `PLANA_BUILDIN=OFF` reverts to cold-rebuild-on-new-booking instantly, no deploy.

**Scheduling / manager locks (`makeSchedule`)** — ✅ logic correct; ⚠ one operational gap (see §6, crack #3).

---

## 4. Past errors, mapped

| Error (where) | Cause | Handled? | Action |
|---|---|---|---|
| Overload "9–16 s / overloaded" (Portal Log, Dec 3) | Portal serialized behind booking triggers on one account | **Fixed by split** (own lane) + read-model | Finish cutover |
| Wrong guide shown (Dec-7 incident) | Stale/slow assemble under overload | **Fixed**: split (less overload) + language guard (hard block) | — |
| `Service Spreadsheets failed…` ×2 (Booking Errors, Nov 5/8) | Sheet-open contention (booking + Control reading at once) | Self-heals next poll; split reduces contention | **Add retry/backoff** (crack #4) |
| `parseAirbnbMessage_ getDate … id 85` (Oct 20) | Malformed/absent date in one Airbnb email crashed the parser | Phase isolated (didn't stop others), but that booking wasn't parsed | **Harden the parser** (crack #5) |
| "Schedule lock conflict" (Control Errors) | Manager pinned a guide who can't actually work the slot | Logged + guide dropped from display | **Alert when it leaves a tour uncovered** (crack #3) |

---

## 5. The three fears — verdict

- **Overloading** → **addressed** (separate lane + read-model). Verify post-cutover with `?action=timings`.
- **Miscached guide assignment** → **addressed twice over** (less overload + language guard that cannot render a wrong-language guide, live on both paths).
- **Missing bookings** → **protected** (stamp fail-safe → fresh path on any doubt; audit reconcile recovered 0 today; live Gmail check: 0 unread/unregistered confirmations).

---

## 6. Schedule lock conflicts — what they are and why they matter

A manager pins a guide by typing their name **bold** in a `Schedule_<Language>` cell. `makeSchedule`
seats these **first** and **never overwrites** them. It flags a conflict when the pinned guide can't
really work the slot:
- **HARD** (logged to Errors, painted red): wrong language · overlaps another assigned tour (<5 h apart) · guide inactive · guide not in the Guides tab.
- **SOFT** (not logged): "not marked available" alone — normal, managers assign after talking to people.

**Why it's an issue:** the lock is *kept* (manager authority wins), but if it's a hard language
conflict the portal's language guard then **drops** that guide at display time → the tour shows
**"Not assigned"** with only a line in the Errors tab to explain it. Nobody is actively alerted, so a
tour can sit effectively unstaffed until someone reads the Errors tab. That collides with your maxim
*"never miss an assignment."* It is **not** a bug in the scheduler — it's correct surfacing of
inconsistent manager input — but the *response* is too quiet. Fix = crack #3.

---

## 7. Cracks & proposed safety nets (prioritized)

**P0 — must do before/with cutover**
1. **Dual-writer hazard.** After cutover, both the old Control and the production portal would run the 5-min feed/read-model/stamp rebuild → two writers. *Net:* install the rebuild trigger on production, **remove it from the old Control**, exactly one writer.
2. **Stamp folder wiring.** Set `STAMP_FOLDER_ID` (a Shared-Drive folder both accounts can write) on the production portal **and** the live booking project. Until then production runs fresh-path-only (safe, just not fast).
3. **Hard-lock-conflict alert.** When a hard lock conflict (or the language guard) leaves a tour with **zero** valid guides inside the visible window, send a one-shot management alert (same pattern as the full-tour alert), not just an Errors row. Optionally auto-substitute an eligible guide.

**P1 — resilience**
4. **Retry/backoff on sheet open** (`ensureSheet_`/sheet reads) so a transient "Service Spreadsheets failed" self-heals within the run instead of waiting a poll.
5. **Harden `parseAirbnbMessage_`** date handling: never throw on a missing/odd date — log + leave unprocessed so the audit retries, per "processed means correctly applied."
6. **Cross-account access watchdog.** The daily health check must alert if any of the 5 live sheets becomes unreadable from the portal account (the split's single new dependency).
7. **Paid-source registry drift guard.** `MODEL` (booking) / `PAID_SOURCES` (portal) / `ASSIGN_CFG.PAID_SOURCES` (balancer) are three copies. Add a test (or a startup assert) that they match, so editing one and forgetting another can't diverge silently.

**P2 — hygiene (separate from the split)**
8. **Inbox archive lag:** ~506 confirmation threads still labelled in the inbox (mostly past/cancelled + the `S809442`/destinationstewards account GYG notifications the parser correctly ignores). Not a missing booking; it feeds Gmail-quota pressure. A bounded archive sweep.
9. **PII exposure:** BookingSheet + guide files are `anyoneWithLink: writer`. Tighten to the specific accounts.

---

## 8. Cutover plan (reversible)

1. Wire `STAMP_FOLDER_ID` on production portal + live booking (P0 #2).
2. `installNearFutureFeedTrigger` on production; **delete** the old Control's rebuild trigger (P0 #1).
3. Deploy the live **booking** project (folder-aware stamp writer + newest-on-top logs) — dormant until the folder is set.
4. Flip the guide-login `PORTAL_URL` to the production `/exec`. **Rollback = flip it back** (one property).
5. Verify live: `?action=timings` (no overload), language guard, a test booking appears, a check-in shows.

Everything is flag/property-gated; each step reverts without a deploy.

---

## 9. Confidence statement (honest)

The architecture is sound and the fail-safes are real — I'd trust the *design* against all three fears.
I am **not yet** saying "done," because: cutover isn't finished (P0 items), and I haven't yet added the
safety nets for the uncovered-tour alert, the transient-sheet retry, and the Airbnb parser. Plan:
build P0+P1 **on staging first**, verify, re-review, then cut guides over, then confirm. I will not call
it done until that loop closes.
