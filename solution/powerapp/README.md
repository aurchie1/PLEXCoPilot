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

Bucket labels: 1 ALS/Purple Heart/Terminal/Homeless, 2 Backlog, 3 BWN, 4 Award return, 5 Atty fee, 6 All other.

## Not done yet

- `pac canvas pack` from YAML is a preview feature; the packed app is only validated by opening it in Studio.
- `scrClaim` shows only status, dates, EP, flash and special issues. Add labels for more.
- Share the app and the SharePoint site with your users. They need edit access to the lists because the flows run as the invoker.
