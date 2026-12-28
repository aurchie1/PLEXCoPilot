# PLEX canvas app

Ready-to-paste screens: `scrHome.pa.yaml`, `scrClaim.pa.yaml`, `scrExclude.pa.yaml`. They use the standard SharePoint connector and the three imported flows only.

## Build it (about 10 minutes)

1. **Create the app.** In https://make.gov.powerapps.us choose **Create > Blank app > Blank canvas app**, name it `PLEX`, format **Tablet**.
2. **Add data.** **Data > Add data > SharePoint**, site `https://dvagov.sharepoint.com/sites/PLEX`, then tick `PLEX_ClaimAssignments`, `PLEX_Claims` and `PLEX_Users`.
3. **Add flows.** **Power Automate** pane > **Add flow**, add `PLEX - Pick Next Claim` and `PLEX - Transition Status`. Studio names them `PickNextClaim` and `TransitionStatus`. If the names differ, rename them in the formulas.
4. **Add screens.** Insert two more screens and name them `scrClaim` and `scrExclude`; rename Screen1 to `scrHome`. Copy the full contents of the matching `.pa.yaml` file, select the screen in the tree view and press Ctrl+V.
5. **App.OnStart.** Set this on **App**, then run **OnStart** once:

```
Set(gUser, User());
Set(gMe, LookUp(PLEX_Users, Lower(UserEmail) = Lower(User().Email)));
```

6. **scrClaim variables.** Add `UpdateContext({showConcur: false, showSensitive: false})` to the start of `scrClaim.OnVisible`.
7. **Test.** Add yourself to `PLEX_Users` (`CanGap`, `CanAuth` set), load some claims, press **Get next claim (GAP)**.

If pasting a whole screen fails, paste the controls one at a time. The property values are what matter.

## How it calls the flows

- `PickNextClaim.Run(email, displayName, "gap" | "auth")` returns `found`, `claimId`, `assignmentId`, `bucket`, `bucketLabel`.
- `TransitionStatus.Run(assignmentId, card, email, requiresConcurrence, excludeReason)` returns `success`, `message`, `newStatus`, `bucket`. Always pass all five values: `false` and `""` when a card doesn't use them.
- Cards: `GapComplete`, `ReturnToRVSR`, `CorrectionComplete`, `ReturnForAwardCorrection`, `Authorize`, `ConcurApproved`, `ConcurDenied`, `ContinueAtAuth`, `ExcludeClaim`, `MarkSensitive`.

Bucket labels: 1 ALS/Purple Heart/Terminal/Homeless, 2 Backlog, 3 BWN, 4 Award return, 5 Atty fee, 6 All other.

## Not done yet

- No `.msapp`: `pac` isn't installed here and the format can't be hand-written safely.
- `scrClaim` shows only status, dates, EP, flash and special issues. Add labels for more.
- Share the app and the SharePoint site with your users. They need edit access to the lists because the flows run as the invoker.
