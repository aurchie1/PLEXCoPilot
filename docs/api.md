# PLEX API (draft for review)

**Status:** proposal. Nothing here is built or granted. See also `multi-app-roadmap.md`.

## Approach

PLEX has no custom HTTP API. A custom endpoint (HTTP-triggered flow or custom connector) needs premium licensing. The API is therefore the SharePoint lists on the PLEX site:

| Caller | Uses |
|---|---|
| PLEX apps and flows | SharePoint standard connector (SharePoint REST) |
| Other systems outside Power Platform | Microsoft Graph, with an approved Entra app registration |

The existing flows are started by the app or by list triggers and timers. Other systems cannot call them.

**Rule: external callers read; they do not write claim or assignment rows.** A direct write skips the state machine, leases, qualifications and history. Requests for change go through `PLEX_Handoff` (roadmap), which a PLEX flow validates. That list and flow do not exist yet.

## Authentication

| Scenario | Method |
|---|---|
| A person, through an app | Entra ID sign-in (delegated). SharePoint permissions of that person apply. |
| A system, unattended | Entra app registration, client credentials, certificate preferred |

- Graph application permission: `Sites.Selected` only. An admin then grants that app `read` (or `write` for a future handoff producer) on the one site. Do not grant `Sites.Read.All` or wider.
- SharePoint REST app-only calls require a certificate; a client secret is not accepted.
- One registration per consuming system, with a named owner. Certificates are stored in an approved vault, never in source, and rotated.
- `Sites.Selected` is site-wide: the caller can read every list on the site, including veteran names in `PLEX_Claims`. If a consumer must not see PII, publish a separate PII-free feed on a different site.

## Authorization

| Role | How identified | Access |
|---|---|---|
| Employee | Row in `PLEX_Users` | Claim work allowed by their flags (`CanGap`, `CanAuth`, `IsSelfAuthorizer`, `IsAssistantCoach`, ...) |
| Importer | `PLEX_Users.CanImport` | Import screen |
| Manager screens | Member of the admin group | Reports, audit, configuration, corrections buttons |
| Configuration owner | Owner of the admin group | Change `PLEX_Config` (set as list permission: owners Edit, others Read) |
| External system | `Sites.Selected` grant | Read |

App roles and hidden buttons control the user interface only. **List permissions are the security boundary**, so anyone with Edit on a list can change it outside the app. Review each list's permissions before release.

## Resources

Base: `https://graph.microsoft.com/v1.0/sites/{siteId}`
Find the site: `GET https://graph.microsoft.com/v1.0/sites/dvagov.sharepoint.com:/sites/PLEX`

| List | Contents | Key columns | External use |
|---|---|---|---|
| `PLEX_ClaimAssignments` | Current work (`Title` = assignment ID) | `ClaimId`, `PL_assignmentStatus`, `PL_Bucket`, `UserId`, `Team`, `PL_currentStatusTime` | Read |
| `PLEX_StatusHistory` | One row per action | `ClaimId`, `Card`, `FromStatus`, `ToStatus`, `ChangedBy`, `ActionTime`, `CreditTo`, `CreditTeam` | Read |
| `PLEX_Stats` | Today's counts; row `Title` = `today` | `StatsJson` | Read |
| `PLEX_Claims` | Claim details (**PII**) | `Title` = claim ID, `EPCode`, `DaysPending` | Only with privacy approval |
| `PLEX_Users`, `PLEX_Config`, `PLEX_TermLists`, `PLEX_Imports` | Administration | | None |

Older history is moved to CSV files in the `PLEX_Archive` library.

### Examples

```http
GET /lists/PLEX_ClaimAssignments/items?$expand=fields($select=Title,ClaimId,PL_assignmentStatus,PL_Bucket)&$filter=fields/ClaimId eq '{claimId}'
GET /lists/PLEX_StatusHistory/items?$expand=fields&$filter=fields/ActionTime ge '2026-01-01T00:00:00Z'
GET /lists/PLEX_Stats/items?$expand=fields&$filter=fields/Title eq 'today'
```

- Follow `@odata.nextLink` for more pages.
- Filter on indexed columns. `Title` may need an index added.
- On `429` or `503`, wait for `Retry-After`.
- `StatsJson`: `{ day, asOf, totals{g,c,n}, available{award,selfauth,auth,concur}, teams[{t,g,c,n}], users[{e,g,c}] }` (g = GAPs, c = closed, n = continued). `users` is individual performance data.

Status values and the cards that move them are in the roadmap glossary.

## Versioning

Column names and status values are the contract. Add; do not rename or remove. Announce breaking changes to every registered consumer.

## Needed before build

1. Who are the consumers, and what do they need: claim status, history or counts?
2. Does any consumer need to write (create handoffs)?
3. Is PII required? Who approves it (privacy, records, ISSO)?
4. Can the tenant issue an app registration with `Sites.Selected`, and who grants the site access?
