# Lane split — live cutover runbook

Route guides/managers across the two account deployments (info + main) so the two
populations stop serializing on one execution lane. Prep is DONE; this doc is the
single risky step, to run in a focused session at a quiet hour.

## State at prep time (2026-12-15)
- **Live server: DONE, dark.** Both deployments run the lane code: primary (info)
  `AKfycbx_4se8…` **@17**, backup (main) `AKfycbxzl4w3…` **@207**. `laneForGuide_`,
  `?action=lanecheck`, `?action=setlanemap`, and `lane` on the tours poll are all live.
  The live client ignores `lane`, so **live behaviour is unchanged today.**
- **Live front-end: PREPARED, NOT shipped.** Branch **`lane-split-live`** has the routing
  in `guide/index.html` (lane A=`PORTAL_URL`=info, lane B=`BACKUP_PORTAL_URL`=main;
  `PORTAL_VERSION="2026-12-15-lane-split"`). `main` is untouched → Pages still serves the
  old page. Verified locally: lane A→info, lane B→main, empty/default→info, failover=other.
- **Live `PORTAL_LANE_MAP`: NOT set** on either script (so `laneForGuide_` returns the
  hash default, which the live client ignores anyway).
- Staging has the full mechanism + the real map, 8A/8B, verified.

## The partition (starting map)
| Lane A = info (`PORTAL_URL`) | Lane B = main (`BACKUP_PORTAL_URL`) |
|---|---|
| **Carlos** (mgr), Lenja, Francesca, Polina, Mar, David | **Albert** (mgr), Miguel, Aldo, Chiara, Nicol, Elena |
| + inactive Amalia, Gian | + inactive Mario, Birthe |

One manager per lane; workload ≈ even (~36 vs ~37 tours/wk). Map JSON:
```
{"Carlos":"A","Lenja":"A","Francesca":"A","Polina":"A","Mar":"A","David":"A","Amalia":"A","Gian":"A","Albert":"B","Miguel":"B","Aldo":"B","Chiara":"B","Nicol":"B","Elena":"B","Mario":"B","Birthe":"B"}
```

> ⚠️ **TUNING NOTE:** lane B = **main also runs all the background triggers** (booking
> ingestion, 5-min feed rebuild, backups, watchdog). So lane B carries extra intermittent
> load that this guide-workload balance ignores. After cutover, watch lane-B guide loads;
> if they're worse, move guides B→A with `setlanemap` (mid-session re-home applies it live).
> Consider skewing the map so main (B) is the lighter guide side.

## Cutover steps
**Pick a quiet hour** — NOT a tour run-up (Madrid tours start 10:00 / 10:30 / 15:30).

1. **Get a manager token** (test account is a manager; token is valid on both lanes via the
   shared token secret). POST login to the live primary:
   ```
   curl -s -L -X POST "https://script.google.com/macros/s/AKfycbx_4se8V6uS9xhv43rqNdBAhe4MrMecjAdAFTtUwqPLTgVzqCsOUUJh3BdYcTwzG6hN/exec" \
     --data-urlencode "action=login" --data-urlencode "email=claude-test@rootsandroadsbcn.com" --data-urlencode "password=<see Guides tab>"
   ```
   Grab `token` from the reply. (Passwords are PLAINTEXT in the control Guides tab — a
   separate security debt to fix; do not paste the value anywhere it persists.)

2. **Set the map on BOTH scripts** (per-script property — info ≠ main, both must agree or a
   lane-B guide ping-pongs). On live `setlanemap` is manager-gated, so pass the token:
   ```
   # PRIMARY (info)
   curl -s -L -G "https://script.google.com/macros/s/AKfycbx_4se8V6uS9xhv43rqNdBAhe4MrMecjAdAFTtUwqPLTgVzqCsOUUJh3BdYcTwzG6hN/exec" \
     --data-urlencode "action=setlanemap" --data-urlencode "token=<TOKEN>" --data-urlencode 'map={...the map JSON above...}'
   # BACKUP (main)
   curl -s -L -G "https://script.google.com/macros/s/AKfycbxzl4w3VSVj4Tln9H3hcjuNZ_Z7J8zu7iI5ZPq9P4Ag6rZ19-XYgx_qWjFLohAa7iEf/exec" \
     --data-urlencode "action=setlanemap" --data-urlencode "token=<TOKEN>" --data-urlencode 'map={...same JSON...}'
   ```
   Each should return `{"ok":true,"count":16,"laneA":8,"laneB":8}`. Confirm agreement:
   `?action=lanecheck&name=Miguel` → `B` on BOTH URLs; `name=Carlos` → `A` on both.

3. **Ship the front-end:** merge the branch to main and push (deploys Pages).
   ```
   git checkout main && git merge --no-ff lane-split-live && git push origin main
   ```

4. **Verify live (quiet hour):**
   - Load the live portal, hard-refresh (or wait for the `PORTAL_VERSION` auto-reload).
   - Log in as the **test manager** → confirm the login reply has `lane`, and the tours
     request in the network panel hits the assigned lane's `/exec`.
   - Confirm a **lane-B** person routes to **main** AND a real **write** (assign/check-in)
     succeeds through main. (Main owns the sheets, so writes should work — but this is the
     must-pass gate; failover does NOT cover an app-level write failure.)
   - Optional: kill one lane (bad token/url) and confirm the client fails over to the other.

5. **Done** — guides re-home to their lane on first poll (graceful, no interruption).

## Rollback (either is instant)
- **Collapse the split:** `setlanemap` with `clear=1` on BOTH scripts → `laneForGuide_`
  returns the lighter-lane/hash default; everyone drifts back. Fastest.
- **Full revert:** `git revert` the front-end merge on main + push → page goes back to
  single-lane (everyone on info). Failover stays armed throughout.

## After it's stable
- Refine the map from the `?action=reqstats` measurement (per-person polls) — no redeploy,
  just `setlanemap` on both lanes.
- Remove the temporary study endpoints (`reqstats`, `lanecheck`) and the per-request tally
  once the partition is settled.
- Fix the plaintext-password debt in the Guides tab.
