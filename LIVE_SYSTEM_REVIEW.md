# Live Guide-Portal System Review — 2026-12-08

Scope: the **entire live system** as it runs now (after the account split + the
fail-proofing batch) — booking ingestion, the Portal Feed / read-model, the guide
portal read + write paths, the ledger, the safety nets/watchdog, cross-project
agreement, security, and the two-account topology. Reviewed against the **live code**
(pulled from the live scripts) and **live state** (health, deployments, Drive
permissions), not just the repo.

## Bottom line

**The system is mature and genuinely fail-safe.** The core loop (Gmail → Booking
Sheet → Portal Feed → portal → ledger) is defensively engineered and battle-hardened
over many rounds: every web-app action is wrapped so one bug can't crash the app; the
read path has **triple fallback** (read-model file → feed tab → language-tab scan) and
can **never serve stale data** (three independent version guards + fail-safe-on-missing
-stamp); check-ins are **UNION'd** (feed + ledger) and every read is fail-soft; writes
are **locked + idempotent upserts** (no dup, no wipe) with confirm-on-success; a daily
**watchdog** guards the data layer and alerts once on a new break. Full unit suite:
**green (exit 0, 14 suites, ~1180 checks)**. Both live lanes run **byte-identical code**
(verified).

What remains is a short list of **residual risks** — mostly specific to the new
two-account split, plus one real pre-existing security exposure. None of them is a
correctness bug in the portal logic. They are prioritized below.

---

## Findings (prioritized)

### P1 — ✅ RESOLVED 2026-12-08

**F1 · BookingSheet guest PII — FIXED.** BookingSheet restricted (anyone-with-link
removed; verified only the two accounts remain, and `bookingSheetOk:true` after). Ledger
was already private. Guide_3h/Guide_SF left **public on purpose** — guides tick their
availability via the link and those files hold no guest PII (owner decision 2026-12-08).

**F2 · Failover re-login — FIXED.** `syncTokenSecretAcrossLanes` run on both lanes
(primary published its existing secret → current primary guides stay logged in; backup
adopted it → one-time re-login on the backup only). One shared `token-secret.json` in the
private R&R folder confirms the sync. Failover now preserves a session.

---

### P1 (original, for reference)

**F1 · BookingSheet guest PII is world-open (`anyoneWithLink: writer`).** *(confirmed live)*
The BookingSheet (`…EM0BCw`) holds every guest's **name + phone** across all tours and
is shared so that **anyone with the link can read *and edit*** it. The web-app `/exec`
URL is public (it's in the login page in the public repo), though the sheet ID itself
isn't exposed to guide browsers — but "anyone with link, writer" is far too open for
live PII: it's a GDPR exposure and a data-integrity risk if the link ever leaks.
→ **Fix:** remove the `anyone` permission; share only with `rootsandroadstours@` (owner)
and `inforootsandroads@` (writer). **Check the Ledger (`…u8Mf40`) and the two guide
availability files the same way.** See [[gdpr-compliance-status]].

**F2 · Failover forces every guide to re-login (token secret is per-script).**
Login tokens are HMAC-signed with `tokenSecret_()`, which **auto-provisions a random
secret into each script's own Script Properties**. The primary (info@ PRODUCTION) and
the backup (container-bound Control, roots@) are **different scripts → different
secrets**. So when the client fails over to `BACKUP_PORTAL_URL` (on an auth/network
error), the guide's token — minted by the primary — is **rejected by the backup**, and
they're bounced to the login screen mid-shift.
→ **Fix:** set one **identical** `TOKEN_SECRET` Script Property on **both** scripts
(`setTokenSecret('<same 24+ char string>')` on each). Then a session survives failover.

### P2 — operational / latent

**F3 · Nothing monitors the info@ primary's *own* health.** The watchdog
(`dailyHealthCheck`/`preflightCheck_`) runs on the roots@ project and checks the
**shared data layer** (booking heartbeat, ledger, feed, backups, duplicate IDs) — so a
data-layer break is caught. But an **info@-specific** failure (info@ loses access to a
live sheet, or its deployment dies) is **masked for guides by client failover** and
raises **no alert** → it could go unnoticed.
→ **Fix:** install `dailyHealthCheck` on the info@ primary too (it'll check the same
shared data from info@'s side, which also proves info@'s sheet access), or add a simple
external uptime ping on the primary `/exec?action=health`.

**F4 · Cross-project constants are hand-kept in sync, untested across projects.**
`fullTourCount_`, `portalFeedSig_`, `TOUR_FULL_THRESHOLD` (20), the feed window (45) and
history window (2) are **duplicated** in the booking and control projects. I verified
they are **aligned today** (byte-identical where it matters). But the test runner loads
the two projects as **separate suites**, so nothing fails if someone edits one copy and
forgets the other. The stamp (`portalFeedSig_`) is fail-safe if it drifts (just forces
the fresh path), but `fullTourCount_` drift would make the capacity email and the portal
red-outline **silently disagree**.
→ **Fix:** keep the single-project invariant test I added (PORTAL vs ASSIGN_CFG) **and**
add a note/checklist so a change to any shared constant is applied in both projects (the
new-platform checklist in [[../SYSTEM_AUDIT.md]] partly covers this). Longer term, a
generated shared-constants file.

**F5 · The read-model fast path — arming code READY 2026-12-09 (commit d5173b1), flip pending deploy.**
Added `armReadModelFastPath()` (both portal lanes: sets the shared `STAMP_FOLDER_ID`, installs a
5-min read-model-only writer trigger via `rebuildReadModelOnly_` that does NOT touch the shared
near-future feed tab, builds once) + `armFeedStamp()` (booking project: same folder + first stamp).
Shared folder `1j67tTXm…` verified reachable by all three accounts. `REQUIRE_STAMP` stays ON, so the
flip is fail-safe (Sheet path until fully wired; never stale). Owner taps the two arm functions at
deploy. Original note below.


`setupProductionSplit` set `READMODEL_REQUIRE_STAMP=ON` with **no stamp folder wired**,
so the primary serves the **fresh Sheet path** — correct, but ~2 s slower, which is why
an assign feels slow (~4.6 s server + ~6 s reload). This is the **parked Phase-B
speed-up** (shared stamp folder + single read-model writer) and the parked **instant-
assign (optimistic UI)**. Not a bug — noting so it isn't rediscovered as one. See
[[open-todos]] items 7–8 and [[portal-performance]].

**F6 · One expensive action is callable anonymously.** Most diagnostic actions are
`ENV=staging`-guarded, but `?action=buildreadmodel` (and `readmodelcheck`) are **not**
token/ENV-gated, and the `/exec` URL is public. An anonymous caller could force
read-model rebuilds (mild CPU/quota burn on the owner account; **no data leak** — it
writes a private file and returns no PII).
→ **Fix:** gate `buildreadmodel` behind a token or `ENV`, or drop the public case
(the 5-min trigger and the internal build cover the real need).

### Nits / watch

- The **backup lane runs `contention: overloaded`** — expected; it's the old shared
  roots@ lane and only serves on failover.
- The **info@ lane read `busy` once** (ewma ~5 s) during testing — worth a glance over a
  real guide day; `normal` on the next check.
- The container-bound Control has **6 web-app deployments**, several unused (`@1/@2/@4`)
  — harmless clutter, could be pruned.

---

## Subsystem verdicts (all **SOLID** unless noted)

| Subsystem | Verdict | Notes |
|---|---|---|
| Web-app front door (`doGet`) | SOLID | every action in try/catch → clean error, never a crash; whole-response cache with an honest documented key invariant |
| Guide read path (`apiTours_`) | SOLID | triple fallback; never-stale (3 version guards); check-ins UNION'd + fail-soft; closed shifts resurface on a real booking; language safety-net on every path |
| Read-model / freshness / stamp | SOLID | structurally impossible to serve stale (ver / feedVer / feedSig + fail-safe-on-missing-stamp); all wrapped try/catch → fresh path |
| Write path (`apiSave_`/`apiAssign_`) | SOLID | lock → idempotent per-id upsert (no dup/wipe) → feed mirror under same lock; confirm-on-success; two-guide split |
| Booking ingestion | SOLID | poll→parse-per-platform→upsert→dedupe→reconcile→Done; `recoverMissingBookings`/`runBookingAudit` recover from Gmail; `withRetry_` self-heals Sheets transients; per-language parsers tested over real email formats |
| Modifications / cancellations | SOLID | take-the-NEW (language-independent); two independent wrong-apply detections; cancellation = lenient match; Processed gated on correctness |
| Ledger + backups | SOLID | upsert per booking id; weekly/monthly dated backups + non-destructive restore; monthly archive |
| Watchdog / health | SOLID* | `preflightCheck_` covers tz, booking heartbeat, ledger/feed reachability, backup freshness, duplicate IDs; alerts once per new break — *but runs on roots@ only (F3) |
| Two-account topology | SOLID* | lockstep code verified; client auto-failover to backup — *but F2 (re-login) and F3 (no primary monitor) |
| Security / privacy | **REVIEW** | F1 (world-open PII) is the real one; tokens, hashed passwords, redacted logs otherwise OK |

## What I verified live (not assumed)
- Both deployments healthy (`env:production`, live sheets), contention normal.
- Primary and backup run **byte-identical** `guidePortal` + `assignShifts` (0-diff).
- `fullTourCount_` and `portalFeedSig_` identical across the two projects.
- `tokenSecret_` auto-provisions (the `CHANGE_ME` constant is not the live secret).
- BookingSheet permissions = `anyoneWithLink: writer` (F1).
- Full unit suite green (exit 0, 14 suites, ~1180 checks).

---

# Post-deploy verification — 2026-12-09

Scope: confirm the **whole portal + R&R system works under the account split** after
today's changes — the **escalating full-tour guide tiers** (20→2nd, 40→3rd, 60→4th,
capped at 4; alert-and-manager-picks, never auto-assigned) shipped to all three lanes
plus the client, the inbox cleanup (23 old threads archived), and the **branch
reconciliation** (`file-read-model` merged into `main` and deleted — one branch now).

## Bottom line

**Verified working under the split.** Both portal lanes are healthy and — the point
that matters most for the split — **resolve the identical five sheets**, so a guide
bounced to the backup reads the same bookings, schedule, and pay ledger. Today's
escalation serves with no runtime error on both lanes, the new UI is live on the site,
and the full suite is green including the escalation e2e (3-way pay split) and the
cross-project drift guard. `main` is now byte-for-byte the deployed code.

## What was deployed today

| Lane | Deployment | Carries |
|---|---|---|
| Booking | v148 (`AKfycbzGjk…`) | 40→"add 3rd" / 60→"add 4th" capacity alarm (tier re-fire) |
| Backup control | v194 (`AKfycbxzl4w3…`) | escalation server |
| Primary info@ | in place `AKfycbx_4se8…@3` (same /exec URL) | escalation server |
| Client | `main` → GitHub Pages | N guide rows, N-way check-in, tier-aware Full badge |

## What I verified live (not assumed)

| Check | Result |
|---|---|
| Primary + backup `?action=health` | both `ok:true`, `env:production`, control/booking/ledger reachable, all tabs present |
| **Both lanes resolve the SAME sheets** | control `…2sSkLs`, booking `…EM0BCw`, 3h `…5rqf-0`, SF `…w-649o`, ledger `…u8Mf40` — identical → failover shows the same reality |
| Client wiring | `PORTAL_URL → AKfycbx_4se8` (primary), `BACKUP_PORTAL_URL → AKfycbxzl4w3` (backup); auto-failover intact |
| Escalation code serves without error | primary + backup `?action=timings` return valid JSON on the new code |
| Escalation UI live | markers present on rootsandroadsbcn.com/guide/ (`guidesWanted`, `.ckins`, `needsMoreGuides`, tiered Full badge) |
| Full unit suite | **14/14 suites, 0 failures, exit 0**; cross-project drift guard PASSED |
| Repo = live code | `main` apps-script 0-diff vs the deployed lanes; `file-read-model` fully merged then deleted |

## Split-safety of the escalation (verified in code)

- **Authoritative data is shared** across both lanes: bookings + main guide (Weekly_Schedule/grid) and check-ins + **per-guest pay attribution written as the guide's NAME into the shared ledger row** at save time (`apiSave_` uses the client's `extraGuides` payload, not a later property read). So pay is correct regardless of which lane handled the check-in.
- **Extra-guide display overlay** (who is 2nd/3rd/4th) is stored in per-project Script Properties (`PORTAL_SECOND_GUIDES`, `PORTAL_CHECKIN_GUIDE2`). Consequence: during the **rare failover window** (primary down), a just-added extra guide wouldn't show on the backup until re-picked. **Display-degraded only, never data-loss** — and pre-existing (the old single-2nd-guide feature already behaved this way; the escalation just generalises it to slots 3–4).

## Residual — needs the owner's eyes (I can't log into production)

- On a real 40+ tour: confirm the **Guide 3 row appears**, assign someone, and a
  **3rd-guide check-in lands in that guide's pay tab**. The e2e suite proves the logic
  end-to-end; this is the final live eyeball. Rollback stays one tap away (known-good tag).
