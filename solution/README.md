# PLEX Power Platform solution

Source for the PLEX work queue, built from [rulesv1.2.json](../buildDocuments/rulesv1.2.json) and [assignmentRulesv1.0.json](../buildDocuments/assignmentRulesv1.0.json).

| Piece | Path | Status |
|---|---|---|
| SharePoint lists | [sharepoint/Provision-PlexSite.ps1](sharepoint/Provision-PlexSite.ps1) | Lists provisioned with [the Graph script](sharepoint/Provision-PlexSite.Graph.ps1) |
| Enrich flow (flags + `PL_Bucket`) | [flows/EnrichClaim.flow.json](flows/EnrichClaim.flow.json) | Design spec |
| Pick-next-claim flow | [flows/PickNextClaim.flow.json](flows/PickNextClaim.flow.json) | Design spec |
| Status state machine flow | [flows/TransitionStatus.flow.json](flows/TransitionStatus.flow.json) | Design spec |
| Power App | [powerapp/README.md](powerapp/README.md) | Scaffold and Power Fx |
| Declarative Agent | [agent/](agent/) | Created, source validation passes. Not provisioned |
| Rules engine and tests | [engine/](engine) | Reference implementation of the rules; 16 tests pass (`node --test`) |

Run `node engine/simulate.mjs <WorkQueueExport.csv>` to see bucket counts and pick order for an export.

## Build requirement

No premium connectors. Use only standard ones (SharePoint, PowerApps (V2) trigger, Teams). This rules out "When an HTTP request is received", HTTP actions and custom connectors.

## How the rules map

- `PL_Bucket` (1 to 6) is computed once per claim by Enrich, first match wins, so a claim is in exactly one bucket.
- Pick-next orders by `PL_Bucket asc, DaysAssignedToRO desc, DateOfClaim asc, ClaimId asc`.
- Bucket 4 (`AwardCorrection`) is filtered to `PL_GAPerOfRecord` / `PL_AuthOfRecord`, and is open to anyone when both are empty.
- Bucket 5 AUTH is filtered to `PLEX_Users.IsAttyFeeAuthorizer`. Anyone can GAP.
- ALS and BWN claims go only to `IsALS` / `IsBWN` users.
- EP code 165 claims go only to `IsAccrued` users, who can also get other claims.
- Every claim starts at sensitivity 0. `MarkSensitive` raises it to 6, then 7. A user's `SensitiveLevel` covers that level and lower.
- Self-auth claims (`Self Auth Eligible` = Yes): an `IsSelfAuthorizer` GAPer keeps the claim for AUTH. Otherwise nobody authorizes their own GAP.
- These are assignment rules, not access control. Anyone with site access can read sensitive claims in the lists unless SharePoint permissions restrict them.
- No per-bucket caps: inventory can't be determined, so a higher bucket is always served first.
- GAP gets `PendingAward` and `AwardCorrection` (returned by an authorizer) claims. AUTH gets `PendingAuth` claims and also sees `AwardCorrection` claims. The GAPer and AUTHer of record are set on first assignment.
- GAP moves to AUTH with the `GapComplete` card (Power App button, or a confirmed chat command in the agent), or when ingestion reports Awaiting Authorization.
- A claim entering a queue is routed by `TransitionStatus`: Awaiting Award to the GAPer of record; award correction to the GAPer, else the AUTHer; Awaiting Authorization to the AUTHer. With no record it is up for grabs.

## Deploy steps

1. Run `.\sharepoint\Provision-PlexSite.Graph.ps1` against https://dvagov.sharepoint.com/sites/PLEX (done).
2. Build the flows from the specs and the app from the scaffold. `pac` is not installed here, so nothing is deployed.
3. Add users to `PLEX_Users` with `CanGap`, `CanAuth`, `IsALS`, `IsBWN`, `SensitiveLevel`, `IsSelfAuthorizer`, `IsAttyFeeAuthorizer`, `IsAccrued`, `EmployeeName` and `SupervisorName`.

## Open items

- The agent's API plugin ([agent/openapi/plex-flows.yaml](agent/openapi/plex-flows.yaml)) needs premium HTTP-triggered flows. It is parked unchanged until premium licences are available (possibly first in the pilot sandbox). Don't provision it for production until then; the current build is the Power App and standard flows.
- Copilot does not support `Action.Submit`/`Action.Execute`, so the agent asks for `requiresConcurrence` and the exclude reason in chat and uses cards to display results.
- The flow files are design specs, not importable packages.
