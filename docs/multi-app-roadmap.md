# Future feature: end-to-end claim assignment across apps

**Status:** idea captured, not built. Last updated 2026-12-29.

## Goal

Separate apps for each part of the claims process, linked by claim handoffs, reconciled into one end-to-end view, and deployable at any station.

| App | Scope | State |
|---|---|---|
| PLEX (Award/Authorization) | GAP and AUTH work queue | In build |
| Rating | Rating portion | Planned; scope to be mapped with other teams |
| Development | Development | Planned; scope to be mapped |
| Priorities | Priority handling | Planned; scope to be mapped |

## Constraints

- GCC Power Platform, **standard connectors only**.
- No general Microsoft Graph calls from apps or flows (premium HTTP). Use the SharePoint connector and its **Send an HTTP request to SharePoint** action (SharePoint REST). Graph is used only by admin provisioning scripts.

## Architecture (proposed)

- Each app owns its lists. Only the owner writes to them.
- Apps communicate through a shared `PLEX_Handoff` list.
- The receiving app's flow processes each new row once.
- A scheduled flow reconciles handoffs that are stuck or disagree with the apps' claim status.

### `PLEX_Handoff` (draft)

| Column | Meaning |
|---|---|
| `Title` | Handoff ID, unique, so a retry cannot create a duplicate |
| `ClaimId` | Shared key across all apps (indexed) |
| `StationId` | Station number |
| `FromApp`, `ToApp` | `Award`, `Rating`, `Development`, `Priorities` |
| `Event` | Agreed event name, see below |
| `Priority`, `Sensitive` | Carried so the receiver can apply its rules |
| `HandoffStatus` | `New`, `Accepted`, `Rejected`, `Failed` (indexed) |
| `Actor`, `ActionTime` | Who and when (indexed time) |
| `Reason` | Required on rejection |

Carry no veteran names or other PII; receivers look up details by `ClaimId` where they are permitted to.

### Endpoints (SharePoint REST, relative to the site)

- Read: `_api/web/lists/getbytitle('<list>')/items?$filter=...&$select=...&$top=...`
- Create: `POST` to `.../items`
- Update: `POST` to `.../items(<id>)` with `X-HTTP-Method: MERGE` and `IF-MATCH: <etag>`
- Triggers: "When an item is created" (standard SharePoint connector)

These are not a public API: callers need SharePoint permission on the site.

## Shared glossary

Use these words in every app. Add a term here before using it in code.

| Term | Meaning |
|---|---|
| Claim (`ClaimId`) | One claim; the cross-app key |
| Assignment | One person's or queue's piece of work on a claim |
| Holder | Person an assignment is currently with |
| Actor | Person or flow that performed an action |
| GAP | Generate award and prepare (confirm official wording with teams) |
| AUTH | Authorization |
| Of record (`GAPerOfRecord`, `AuthOfRecord`) | First person assigned; rework routes back to them |
| Pick next | Request the highest-ordered eligible claim |
| Bucket | Priority group 1 to 6; lower is served first |
| Lease | Time a picked claim is held before release |
| Release | Claim returned to the queue (lease expired or idle) |
| Exclude | Claim removed from the queue, with a reason |
| Rework | Returned for correction |
| Card | A named action that changes status |
| Handoff | Transfer of a claim from one app to another |
| Station | Regional office running a deployment |

### Current PLEX statuses and cards

| Status | Cards that move it |
|---|---|
| `PendingAward` | `GapComplete` to `PendingAuth`; `ReturnToRVSR` to `RVSRCorrection` |
| `RVSRCorrection` | `CorrectionComplete` to `PendingAward` |
| `PendingAuth` | `Authorize` to `Closed` or `PendingConcur`; `ReturnToRVSR`; `ReturnForAwardCorrection` to `AwardCorrection`; `ContinueAtAuth` to `ContinuedAtAuth` (with concurrence: to `PendingConcur`, and `ConcurApproved` then gives `ContinuedAtAuth`) |
| `AwardCorrection` | `CorrectionComplete` to `PendingAuth` |
| `PendingConcur` | (unassigned pool until an assistant coach requests it) `ConcurApproved` to `Closed`; `ConcurDenied` to `PendingAuth`; `ReturnToRVSR`; `ReturnForAwardCorrection` |
| `ContinuedAtAuth`, `Closed` | End states |

`MarkSensitive` and `ExcludeClaim` are cards that are not ordinary status moves.

### Handoff events

To be agreed with the other teams. Name them `<Subject><PastTense>`, for example `RatingRequested`, `RatingCompleted`, `DevelopmentRequested`. Do not rename an event once an app sends it.

## Deploying to any station

Today these are fixed to one station and must become settings:

| Item | Where now | Target |
|---|---|---|
| Site URL | `flows/build.mjs` (`SITE`), app data sources, script `-SiteUrl` defaults, agent manifest | Build parameter or solution environment variable |
| Admin group ID | `powerapp/scrHome.pa.yaml` (`gGroupId`) | Per-station setting |
| Queue team and holders | `PLEX_Config` seeds `QueueTeam`, `QueueHolders` | Seed blank; station fills in |
| Time zone, heartbeat, pace finish time | `PLEX_Config` seeds | Station sets at deploy |
| SharePoint connection | Chosen at import | Same |

Principles: one site and group per station; one code base; national rules identical everywhere; local differences only in `PLEX_Config`; a `StationId` on anything that may be combined nationally.

## Limits and risks

- 5,000-item list view threshold: index filtered columns and archive old rows.
- Connector throttling and daily flow request limits: size for the busiest station.
- Lists are not a transactional database: use ETags and unique IDs.
- Sensitivity levels in app rules are not access control; set SharePoint permissions.
- Get records-management and privacy review before sharing data across apps or stations.

## Open questions

1. One site per station for all apps, or one site per app?
2. Which events pass between which apps, and who owns claim status at each point?
3. How are the other teams' terms different from the glossary?
4. Is national roll-up needed, and who may see it?
5. Are solution environment variables available in the target environments?

## Suggested order

1. Map the processes and agree the glossary and events.
2. Make PLEX station-configurable.
3. Add `PLEX_Handoff` and reconciliation.
4. Build the next app against that contract.
