# PLEX Employee Manual

PLEX is the work queue for GAP (award generation), authorization and concurrence. It gives you the next claim by priority and records what you did. Step-by-step duties are in the [Employee SOP](employee-sop.md).

## Home screen

| Area | Shows |
|---|---|
| EP Complete | Station closures today against the goal |
| Pace target | Where the station should be by now. Red means behind |
| Time remaining | Time left to the goal finish time |
| My closed, My GAPs | Your counts today and your share of your team's |
| Pace bar | Actual closures, with a marker for the target |
| Unassigned claims by bucket | Open work by priority |
| My claims | Claims you hold. Closed and continued ones sit at the bottom until the next day |

The screen refreshes every minute. Station counts update about every 5 minutes. **Team dashboard** shows GAPs and closures by team; its GAP numbers are still marked work in progress.

## Request buttons

| Button | Available to | Gives you |
|---|---|---|
| Request award | GAPers | Award work and award corrections |
| Request self-auth | Self-authorizers | A self-auth claim you can also authorize |
| Request authorization | Authorizers | Claims waiting for authorization and award corrections |
| Request concur | Assistant coaches | Claims waiting for concurrence, never your own work |

The number on each button is the open work station-wide; you may qualify for only part of it. A grey button means you are not in `PLEX_Users`, lack the role, or the station has limited work types.

## How claims are chosen

Highest priority bucket first, then longest assigned to the office.

1. ALS, Original Purple Heart, Terminal, Homeless
2. Backlog over 125 days
3. Blue Water Navy
4. Award return
5. Attorney fee
6. All other

- Some claims go only to qualified people (ALS, Blue Water Navy, accrued, attorney fee authorization, sensitive levels).
- You do not authorize your own GAP unless the claim is self-auth and you are a self-authorizer.
- You may receive several claims at once for the same veteran, even past your limit. A self-auth request can bring that veteran's other GAP claims too.

**Limits (defaults):** 3 award claims, 5 open claims in total. Your station can change these.

## Claim screen

Shows bucket, status, rework count, days pending, date of claim, EP, flash, special issues and sensitivity (0, 6 or 7). Buttons depend on status.

| Status | Meaning |
|---|---|
| PendingAward | Waiting for GAP |
| PendingAuth | Waiting for authorization |
| PendingConcur | Waiting for concurrence |
| RVSRCorrection | With rating for correction |
| AwardCorrection | Returned to GAP for correction |
| ContinuedAtAuth | Continued |
| Closed | Finished |

If concurrence is required, the claim leaves you and waits for an assistant coach. A denial sends it back to authorization.

## Leases

- You have 60 minutes (default) to act on a GAP, authorization or concurrence claim.
- **My claims** shades blue, then orange, then red, and shows minutes left.
- Correction claims and award returns are not released by the lease.
- From 14:30 (default), idle users (no recorded action for 30 minutes) lose held claims sooner.

## Import (only if you have import permission)

1. Select **Import work queue**.
2. Attach one CSV export and select **Upload and import**.
3. After a minute or two select **Refresh status**. Expect **Done** with counts.
4. **Failed** or **Rejected** shows why. Fix it and import again.

## Problems

| Message or symptom | Do this |
|---|---|
| "not in PLEX_Users" | Ask your coach to add you, then reopen the app |
| No claims available | None match your qualifications right now |
| At your claim limit | Finish a held claim |
| "... is not allowed from ..." | The status changed. Refresh and reopen the claim |
| A claim disappeared | Lease expired, reassigned, sensitivity raised or excluded. Ask your coach |
| Counts look stale | Refresh. If still old, tell your coach |
