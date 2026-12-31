# PLEX canvas app

Screen sources (`*.pa.yaml`) for a responsive app. They use the standard SharePoint connector and the imported flows only.

## Build it

1. **Create the app.** In https://make.gov.powerapps.us create a blank **Responsive** canvas app named `PLEXQueue`.
2. **Add data.** `PLEX_ClaimAssignments`, `PLEX_Claims` and `PLEX_Users` from `https://dvagov.sharepoint.com/sites/PLEX`.
3. **Add flows.** `PLEX - Pick Next Claim` and `PLEX - Transition Status`, then save.
4. **Pack the screens** (run from an empty folder; `pac auth create --cloud UsGov` first):

```
pac canvas download --name PLEXQueue --file-name PLEXQueue.msapp
pac canvas unpack --msapp PLEXQueue.msapp --sources src --layout SourceCode
Remove-Item src\Src\Screen1.pa.yaml
Copy-Item C:\m365\PLEX\solution\powerapp\*.pa.yaml src\Src -Force
pac canvas pack --sources src --msapp C:\m365\PLEX\solution\powerapp\dist\PLEXQueue.msapp --layout SourceCode --overwrite
```

5. **Open** `dist\PLEXQueue.msapp` in Power Apps Studio, check **App checker**, save and publish.

## How it calls the flows

Flow inputs are optional, so they are passed as a record.

- `'PLEX-PickNextClaim'.Run({text: email, text_1: displayName, text_2: "gap" | "auth"})` returns `found`, `claimId`, `assignmentId`, `bucket`, `bucketLabel`.
- `'PLEX-TransitionStatus'.Run({text: assignmentId, text_1: card, text_2: email, boolean: requiresConcurrence, text_3: excludeReason})` returns `success`, `message`, `newStatus`, `bucket`.
- Cards: `GapComplete`, `ReturnToRVSR`, `CorrectionComplete`, `ReturnForAwardCorrection`, `Authorize`, `ConcurApproved`, `ConcurDenied`, `ContinueAtAuth`, `ExcludeClaim`, `MarkSensitive`.
- `Authorize` and `ContinueAtAuth` both ask whether concurrence is required (`requiresConcurrence`). A concurred continue ends as `ContinuedAtAuth` and counts as continued, not closed.

Bucket labels: 1 ALS/Purple Heart/Terminal/Homeless, 2 Backlog, 3 BWN, 4 Award return, 5 Atty fee, 6 All other. The app holds them in `colBucketKey` (set in `scrHome` OnVisible).

## Import from the app

Flow `PLEX - Import Work Queue` loads a CSV export attached to a `PLEX_Imports` item.

1. Run `..\sharepoint\Provision-PlexSite.Graph.ps1` (adds `PLEX_Imports` and `PLEX_Users.CanImport`), then set `CanImport` = Yes for importers.
2. Import the flows solution and turn the new flow on.
3. In Studio, refresh `PLEX_Users`, add `PLEX_Imports`, and on a new screen `scrImport` insert an **Edit form** bound to it showing only `Title` and `Attachments`.

The flow starts when an item's `ImportStatus` is `Ready`, so the app sets it only after the form has saved the attachment. It writes the outcome to `ImportStatus` and `Result`.

- Every claim is added or updated in `PLEX_Claims`; only Awaiting Award/Authorization claims get new queue rows.
- Claims missing from a file are left open.
- Excluded claims are skipped. A Closed or Continued claim whose Lifecycle Phase changed is reset and unassigned.
- One import of about 220 claims uses a few thousand actions; check your daily Power Platform request limit before importing repeatedly.

## Assignment, leases and settings

- The import honors the export's `Assigned To`. A claim is available only if it sits in the `A&A Distribution` team unassigned or with a name in `QueueHolders`, or with an `RVSR` team and no individual. Names are matched to `PLEX_Users` by `ExportName`, else `first.last` of the email. Unmatched names stay held and are never released by the lease.
- `PLEX - Release Stale Claims` runs every 5 minutes. It releases `PendingAward`/`PendingAuth` claims not actioned within `LeaseMinutes`, and, from `HeartbeatStart` + `HeartbeatMinutes`, those of users idle for `HeartbeatMinutes`. Award returns are exempt.
- "My claims" shades from blue through orange to red as the lease runs out.
- Request buttons: **award**, **self-auth** (`IsSelfAuthorizer`; only self-auth awards), **authorization** and **concur** (`IsAssistantCoach`). A claim needing concurrence leaves the authorizer and waits in a pool; no one concurs on their own GAP or authorization. The lease applies to held concurrences.
- The home summary shows station closed against `StationTarget`, a pace target that rises evenly from `PaceStartTime` to `PaceGoalFinishTime`, and your own GAPs and closures with your share of your team's. **Team dashboard** lists every team found in `PLEX_Users`.
- `PLEX - Dashboard Stats` writes the counts to `PLEX_Stats` every 5 minutes. Only closures count toward the goal, credited to the authorizer. GAPs count the `GapComplete` card, plus an import moving a claim from `PendingAward` to `PendingAuth` when its GAPer is a PLEX user; claims already past award at first import are not counted. Anyone who can read `PLEX_Stats` can read every person's counts; give users Read only.
- Add `PLEX_Stats` as a data source and turn on the stats flow.
- `Closed`, `ContinuedAtAuth` and `RVSRCorrection` claims drop off "My claims" the day after the action. This is a display filter only; the data is unchanged. Excluded claims drop off at once. Until then `Closed` and `ContinuedAtAuth` claims sit at the bottom and are not in the "My claims" count.
- An `RVSRCorrection` claim starts over (no status, holder or "of record") when a later import shows its phase changed back to `Awaiting Award`. If the phase never changes, it does not return.
- Admin screens are tied to the Microsoft 365 group `5063e6b8-94be-4a54-a1cf-74f7a12303ec` (`gGroupId` in `scrHome`):
  - Members and owners get **Reports** (`scrReports`), **Audit log** (`scrAudit`) and **Station configuration** (`scrConfig`) and **Corrections** (`scrCorrections`). Each has a bottom bar with Home, Back and links to the others.
  - Only owners can edit `PLEX_Config`; members see it read only.
  - Membership is read once per session (first 999 members). Reopen the app after a change or a failed lookup.
- Add the standard **Office 365 Groups** connector in Studio.
- Hiding buttons is not security. On the `PLEX_Config` list, stop inheriting permissions, give the group's owners Edit and everyone else Read.
- History rows record the actor (`ChangedBy`), `ActionTime`, `Holder`, `ActorTeam`, `Bucket`, `MinutesInStatus`, `MinutesHeld`, `LeaseMinutesLeft` (negative if overdue), `ReworkCount`, `DaysPending`, `SelfAuth` and, for releases, `Reason`. Picks and releases are logged too. Minutes are clock time, not business hours. `PLEX - Archive History` runs daily: once the list exceeds `HistoryMaxRows`, the oldest rows are saved as CSV in the `PLEX_Archive` library and then deleted (at most 2000 per run).
- Add `PLEX_Config` as a data source and refresh `PLEX_Users` and `PLEX_ClaimAssignments` in Studio. Turn on the release and archive flows after importing the solution.

## Corrections and veteran groups

- `scrCorrections` (group members): search staff by name, email, team or coach; select a tile to change what work they receive (saved to `PLEX_Users`; list version history shows who). Held claims are not removed by a change.
- Selecting a held claim lets a coach reassign it with `PLEX - Reassign Claim`, which returns `success`, `message`. Add the flow to the app.
  - The veteran's other open claims at the same stage (GAP, authorization or concur) move with it. Closed and continued claims do not.
  - The new person must be qualified for every moved claim. Caps are not checked.
  - The stage's "assigned" and "of record" fields are replaced. `PL_ReassignedFrom` stops Pick Next offering the claim back to the previous holder until its status changes.
- Claims are grouped by `VeteranKey`, the export's `File Number`, filled by the next import. Pick Next also assigns the veteran's other unassigned claims the picker qualifies for, even past the caps. With **self-auth**, the first claim must be self-auth, but the veteran's other GAP claims come too, in case one is mislabeled in the source data. Each claim is still actioned separately and keeps its own lease.
- `File Number` can be a Social Security number. Anyone who can read `PLEX_ClaimAssignments` can see it.

## Reports and audit log

Both are for group members. Add `PLEX_Stats` and `PLEX_StatusHistory` as data sources.

- The stats flow also keeps one `PLEX_Stats` row per day (`d-yyyymmdd`): actions as type, employee, team, minutes held and days pending, plus a count list of open claims. No claim or veteran data. Reports cover only days since this version was turned on; the history list is trimmed, so reports read these rows instead.
- `scrReports`: Today, 7 days, 30 days or custom dates; tiles for EP Complete, claims per minute still needed, backlog, inventory and lease returns; tables for employees, teams, timeliness, rework and returns (RVSR, award, exclusions, reassigned), backlog (completions over `BacklogDays`) and current inventory by age. Refreshes every minute.
- `scrAudit`: search recent history by claim ID, by person, or for everyone matching a team or coach search (first 25 people, 100 actions each). Shows at most 500 rows per search. Older history is in `PLEX_Archive`.

## Not done yet

- `pac canvas pack` from YAML is a preview feature; the packed app is only validated by opening it in Studio.
- `scrClaim` shows only status, dates, EP, flash and special issues. Add labels for more.
- Share the app and the SharePoint site with your users. They need edit access to the lists because the flows run as the invoker.
