# PLEX Manager SOP

**Purpose:** daily oversight of the PLEX queue.
**Applies to:** coaches and supervisors (members of the PLEX admin group) and group owners.
**Reference:** [Manager manual](manager-manual.md).

## Rules

1. Change roles and assignments only for a documented work reason.
2. Use PLEX screens, not direct list edits, wherever a screen exists.
3. Treat reports and history as sensitive personnel data.
4. Only group owners change station configuration.

## Start of day

1. Import the current export (**Import work queue**) and confirm **Done**. Check the counts are reasonable.
2. In **Configuration**, confirm station target, pace times and work-only settings.
3. In **Reports** > **Inventory**, review open claims by bucket and age.
4. Confirm the home screen time and counts are current. "No data for today" means the Dashboard Stats flow needs attention.

## During the day

- Watch **Needed per minute** against actual closures; shift people between GAP and authorization as needed.
- Check **Timeliness** for lease returns and long holds.
- Check **Rework and returns** for patterns that call for training.
- Reassign stuck claims from **Corrections**.

## Onboard or change an employee

1. New employee: the administrator adds them to `PLEX_Users` and gives them app and site access.
2. In **Corrections**, set their work types.
3. Ask them to reopen the app.
4. Departing employee: reassign held claims first, then remove access and their `PLEX_Users` row.

## Reassign a claim

1. **Corrections** > select the current holder.
2. Select the claim, then the new person.
3. Select **Reassign** and read the result. The veteran's other claims at the same stage move too.

## End of day

1. Review **Reports** for **Today**.
2. Reassign or follow up on claims that cannot wait.
3. Record anything unusual (import failures, missing data) and tell the administrator.

## Weekly

- Review **7 days** reports by team and employee.
- Confirm group membership and `PLEX_Users` rows are current.
- Ask the administrator to check flow run history for failures.
