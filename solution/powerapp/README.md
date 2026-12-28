# PLEX canvas app scaffold

Data sources: `PLEX_ClaimAssignments`, `PLEX_Claims`, `PLEX_Users`. Flows: `PickNextClaim`, `TransitionStatus`.

## Screens
1. **scrHome**: queue counts per bucket, "Get next claim (GAP)" and "Get next claim (AUTH)" buttons, and a "My claims" gallery (`Filter(PLEX_ClaimAssignments, UserId = gUser.Email)`) so auto-returned claims are visible.
2. **scrClaim**: claim detail, bucket badge, rework count, action buttons for the cards in `TransitionStatus`, including "GAP complete".
3. **scrExclude**: reason entry that calls `TransitionStatus` with `ExcludeClaim`.

## Power Fx

App.OnStart:
```
Set(gUser, User());
Set(gRoles, LookUp(PLEX_Users, UserEmail = User().Email));
```

Bucket counts on scrHome:
```
ClearCollect(colBuckets,
  AddColumns(GroupBy(Filter(PLEX_ClaimAssignments, Not(PL_Excluded) && IsBlank(UserId)), "PL_Bucket", "rows"),
    "Cnt", CountRows(rows)));
```

Get next claim:
```
Set(gPick, PickNextClaim.Run(gUser.Email, gUser.FullName, "gap"));
If(gPick.found, Navigate(scrClaim), Notify("No claims available", NotificationType.Information));
```

"GAP complete" button on scrClaim (`gAssignmentId` is the selected claim's assignment id; match the argument order to the flow trigger):
```
Set(gResult, TransitionStatus.Run(gAssignmentId, "GapComplete", gUser.Email));
If(gResult.success, Navigate(scrHome), Notify(gResult.message, NotificationType.Error));
```
Set `Visible` to `ThisItem.PL_assignmentStatus.Value = "PendingAward"`.

"Mark sensitive" button on scrClaim (raises 0 to 6, then 6 to 7). Confirm first: the user can lose the claim.
```
Set(gResult, TransitionStatus.Run(gAssignmentId, "MarkSensitive", gUser.Email));
If(gResult.success, Navigate(scrHome), Notify(gResult.message, NotificationType.Error));
```

Optional `TransitionStatus` inputs go in a record: `TransitionStatus.Run(id, "Authorize", gUser.Email, {boolean: true})` and `TransitionStatus.Run(id, "ExcludeClaim", gUser.Email, {text_3: txtReason.Text})`. Power Apps may show the flow names with prefixes such as `'PLEX-PickNextClaim'`; use the names it offers.

Bucket labels: 1 ALS/Purple Heart/Terminal/Homeless, 2 Backlog, 3 BWN, 4 Award return, 5 Atty fee, 6 All other.

The app is not generated as a `.msapp`. Build it in Power Apps Studio from this scaffold, or unpack a created app with `pac canvas unpack`.
