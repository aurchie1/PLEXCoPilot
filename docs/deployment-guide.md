# PLEX Deployment Guide

For the administrator. Environment: GCC Power Platform, **standard connectors only**. Flows version 1.0.0.19.

## 1. Prerequisites

- SharePoint site `https://dvagov.sharepoint.com/sites/PLEX` (site owner). The URL is fixed in the flows and the app.
- Power Platform environment at https://make.gov.powerapps.us with rights to import solutions.
- A Microsoft 365 group for managers. Its ID is set as `gGroupId` in `scrHome` (currently `5063e6b8-94be-4a54-a1cf-74f7a12303ec`).
- PowerShell with `Microsoft.Graph.Authentication`; consent to `Sites.Manage.All`.
- Node.js (to build the flows) and Power Platform CLI `pac` (to pack the app).

## 2. SharePoint lists

```powershell
.\solution\sharepoint\Provision-PlexSite.Graph.ps1
```

Options: `-ClientId`, `-DeviceCode`. Safe to run again; it adds only what is missing and keeps existing settings.

## 3. Permissions

Flows started from the app run as the signed-in user.

| List | Employees | Admin group | Flow connection account |
|---|---|---|---|
| ClaimAssignments, Claims, Users, StatusHistory, Imports | Edit | Edit | Edit |
| TermLists | Read | Edit | Read |
| Config | Read | Members Read, owners Edit | Read |
| Stats | Read | Read | Edit |
| Archive (library) | None | Read | Edit |

Stop permission inheritance on lists that differ from the site.

**Known risk:** employees need Edit on `PLEX_Users` and claim lists for the flows to work, so they could change rows outside the app. Review version history, and get privacy approval: `VeteranKey` may be a Social Security number.

## 4. Data

1. Add each person to `PLEX_Users`: `Title` (name), `EmployeeName`, `UserEmail`, `Team`, `SupervisorName`, and `CanGap`, `CanAuth`, `IsSelfAuthorizer`, `IsAssistantCoach`, `IsAttyFeeAuthorizer`, `IsALS`, `IsBWN`, `IsAccrued`, `SensitiveLevel`.
   A blank `CanGap` or `CanAuth` counts as **yes**.
2. Set `CanImport` for importers, and `ExportName` where the export name differs from first.last of the email.
3. Review `PLEX_Config`, especially `StationTarget`.

## 5. Flows

```powershell
cd solution\flows
node --test build.test.mjs ..\engine\engine.test.mjs
node build.mjs
```

1. **Solutions > Import solution**: `solution\flows\dist\PLEXFlows_1_0_0_19.zip`.
2. Choose a SharePoint connection for a service or owner account that will stay active.
3. Turn on all eight flows: Enrich Claim, Import Work Queue, Pick Next Claim, Transition Status, Reassign Claim, Release Stale Claims, Archive History, Dashboard Stats.

## 6. App

For an existing `PLEXQueue` app, first download it and check for Studio edits that are not in the repo. Packing overwrites them.

```powershell
pac auth create --cloud UsGov
pac canvas download --name PLEXQueue --file-name live.msapp
pac canvas unpack --msapp live.msapp --sources src --layout SourceCode
Copy-Item C:\m365\PLEX\solution\powerapp\*.pa.yaml src\Src -Force
pac canvas pack --sources src --msapp C:\m365\PLEX\solution\powerapp\dist\PLEXQueue.msapp --layout SourceCode --overwrite
```

New app: first create a blank **Responsive** canvas app named `PLEXQueue`, save it, and delete `src\Src\Screen1.pa.yaml` after unpacking.

Then open the packed file in Power Apps Studio:

1. Add connections: SharePoint and **Office 365 Groups**.
2. Add data: `PLEX_ClaimAssignments`, `PLEX_Claims`, `PLEX_Users`, `PLEX_Config`, `PLEX_Imports`, `PLEX_StatusHistory`, `PLEX_Stats`. Refresh any that already exist.
3. Add flows: Pick Next Claim, Transition Status, Reassign Claim.
4. Run **App checker**, then save and publish.
5. Share the app with all users.

## 7. First import and smoke test

1. Import a CSV export; confirm **Done** and that claims get a bucket within a few minutes.
2. As a test employee: request a claim, complete it, check it in **Audit log**.
3. As a manager: change a work type, reassign a claim, open **Reports**.
4. As a non-member: confirm management buttons are hidden.
5. After 5 minutes, confirm `PLEX_Stats` has a `today` row and a `d-yyyymmdd` row.

## 8. Upgrades and rollback

- Upgrade: run provisioning, import the newer zip, confirm flows are on, repack and publish the app, repeat the smoke test.
- Keep the previous zip. Roll the app back with its version history. List columns are additive and can stay.

## 9. Troubleshooting

| Symptom | Check |
|---|---|
| Buttons or names missing | User row in `PLEX_Users`; `UserEmail` matches sign-in |
| No management buttons | Group membership; Office 365 Groups connection; reopen app |
| Empty lists or formula errors | Data sources added and refreshed |
| Counts not updating | Dashboard Stats flow run history |
| Claims never release | Release Stale Claims is on; holder is not an unmatched export name |
| Import stays Ready | Import Work Queue is on |
| Request limit errors | Daily Power Platform request limit; reduce repeat imports |
