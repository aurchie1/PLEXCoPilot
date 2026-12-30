# PLEX API (draft for review)

**Status:** proposal. Nothing here is built or granted. See also `multi-app-roadmap.md`.

## Approach

PLEX has no custom HTTP API. A custom endpoint (HTTP-triggered flow or custom connector) needs premium licensing. The API is the SharePoint lists on the PLEX site, reached through the standard SharePoint connector. Its **Send an HTTP request to SharePoint** action calls SharePoint REST.

This covers PLEX and the planned Power Platform apps (Rating, Development, Priorities). No Microsoft Graph or app registration is needed by apps or flows; only the admin provisioning script uses Graph. Systems outside Power Platform are out of scope.

The existing flows are started by the app or by list triggers and timers. Other apps cannot call them.

**Rule: other apps read; they do not write claim or assignment rows.** A direct write skips the state machine, leases, qualifications and history. Requests for change go through `PLEX_Handoff` (roadmap), which a PLEX flow validates. That list and flow do not exist yet.

## Authentication

The connector signs in with Entra ID, and that account's SharePoint permissions apply.

| Flow started by | Runs as |
|---|---|
| A person, from an app | That person |
| A list trigger or timer | The account that owns the flow's connection |

- Another app's users need permission on each PLEX list their app reads.
- Read permission covers every column, including veteran names and `VeteranKey` (File Number). If a consumer must not see PII, publish a separate PII-free list.

## Authorization

| Role | How identified | Access |
|---|---|---|
| Employee | Row in `PLEX_Users` | Claim work allowed by their flags (`CanGap`, `CanAuth`, `IsSelfAuthorizer`, `IsAssistantCoach`, ...) |
| Importer | `PLEX_Users.CanImport` | Import screen |
| Manager screens | Member of the admin group | Reports, audit, configuration, corrections buttons |
| Configuration owner | Owner of the admin group | Change `PLEX_Config` (set as list permission: owners Edit, others Read) |
| Another app | SharePoint list permission of the signed-in account | Read |

App roles and hidden buttons control the user interface only. **List permissions are the security boundary**, so anyone with Edit on a list can change it outside the app. Review each list's permissions before release.

## Resources

Site Address: `https://dvagov.sharepoint.com/sites/PLEX`

| List | Contents | Key columns | Other apps |
|---|---|---|---|
| `PLEX_ClaimAssignments` | Current work (`Title` = assignment ID) | `ClaimId`, `PL_assignmentStatus`, `PL_Bucket`, `UserId`, `Team`, `PL_currentStatusTime` | Read |
| `PLEX_StatusHistory` | One row per action | `ClaimId`, `Card`, `FromStatus`, `ToStatus`, `ChangedBy`, `ActionTime`, `CreditTo`, `CreditTeam` | Read |
| `PLEX_Stats` | Today's counts; row `Title` = `today` | `StatsJson` | Read |
| `PLEX_Claims` | Claim details (**PII**) | `Title` = claim ID, `EPCode`, `DaysPending` | Only with privacy approval |
| `PLEX_Users`, `PLEX_Config`, `PLEX_TermLists`, `PLEX_Imports` | Administration | | None |

Older history is moved to CSV files in the `PLEX_Archive` library.

### Examples

```http
GET _api/web/lists/getbytitle('PLEX_ClaimAssignments')/items?$select=Title,ClaimId,PL_assignmentStatus,PL_Bucket&$filter=ClaimId eq '{claimId}'
GET _api/web/lists/getbytitle('PLEX_StatusHistory')/items?$filter=ActionTime ge datetime'2026-01-01T00:00:00Z'&$top=5000
GET _api/web/lists/getbytitle('PLEX_Stats')/items?$filter=Title eq 'today'
```

- Send the header `Accept: application/json;odata=nometadata`.
- Follow `odata.nextLink` for more pages.
- Filter on indexed columns. `Title` may need an index added.
- On `429` or `503`, wait for `Retry-After`.
- `StatsJson`: `{ day, asOf, totals{g,c,n}, available{award,selfauth,auth,concur}, teams[{t,g,c,n}], users[{e,g,c}] }` (g = GAPs, c = closed, n = continued). `users` is individual performance data.

Status values and the cards that move them are in the roadmap glossary.

## Versioning

Column names and status values are the contract. Add; do not rename or remove. Announce breaking changes to every consumer.

## Needed before build

1. Who are the consumers, and what do they need: claim status, history or counts?
2. Does any consumer need to write (create handoffs)?
3. Is PII required? Who approves it (privacy, records, ISSO)?
4. Which account owns the scheduled flows, and who grants other apps' users list access?
