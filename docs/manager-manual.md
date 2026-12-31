# PLEX Manager Manual

Covers the management screens. Claim work is in the [Employee manual](employee-manual.md); duties are in the [Manager SOP](manager-sop.md).

## Access

Members and owners of the PLEX admin group see **Reports**, **Audit log**, **Configuration** and **Corrections**. Owners can also edit configuration. Membership is read once per session; reopen the app after a change. Saving changes also needs Edit permission on the SharePoint list.

## Reports

Choose **Today**, **7 days**, **30 days**, or type dates as mm/dd/yyyy and select **Apply dates**. Data refreshes about every 5 minutes. History starts on the day reporting was deployed.

**Tiles** (current, regardless of period): EP Complete today, claims needed per minute and hour, backlog remaining, open inventory, unassigned claims, lease returns today.

| Tab | Shows |
|---|---|
| Employees | GAPs, closed, continued, backlog done, lease returns |
| Teams | The same by team. Teams come from `PLEX_Users` |
| Timeliness | Completions, average and longest minutes held, lease returns, picks |
| Rework and returns | RVSR returns, award returns, exclusions, reassignments |
| Backlog | Claims over the backlog age completed, remaining, and by whom |
| Inventory | Open claims now by bucket and days pending |

Reading the numbers:

- Only closures count toward the station goal, credited to the authorizer.
- Minutes are clock time, not business hours.
- Returns and exclusions are counted against the person who took the action, not necessarily who caused the error.
- Treat GAP counts as provisional until verified against your records.

## Audit log

- Enter a **claim ID** and select **Search claim** to see its full recent history.
- Search by name, email, team or coach, then select a person.
- **Show everyone listed** covers the first 25 matches, 100 actions each.
- Select any row to see that claim's history.
- A search shows at most 500 rows. Older history is in **Open archive files** (CSV).

## Corrections

**Search** by name, email, team or coach and select an employee.

**Work types** (select a tile to change it):

| Tile | Allows |
|---|---|
| GAP | Award work |
| Authorize | Authorization work |
| Self-auth | Self-authorization |
| Concur | Concurrence (assistant coach) |
| Attorney fee auth | Authorizing attorney fee claims |
| ALS | ALS claims |
| Blue Water Navy | BWN claims |
| Accrued | Accrued (EP 165) claims |
| Sensitive level | 0, 6 or 7; covers that level and lower |

Changes affect future requests only. They do not remove claims already held.

**Reassign:** select a held claim, search for the new person, select **Reassign to ...**. The veteran's other open claims at the same stage move together. The new person must qualify for all of them. Claim limits are not checked. The previous holder will not be offered the claim again until its status changes.

## Station configuration

Owners edit a value and select **Save** on that row.

| Setting | Default | Meaning |
|---|---|---|
| StationTarget | 0 | Closures goal for the day. **Set this** |
| PaceStartTime / PaceGoalFinishTime | 06:00 / 16:00 | Pace window |
| GapWorkOnly / AuthWorkOnly | No | Limit the station to one work type (not both) |
| GapCap / TotalCap | 3 / 5 | Claim limits |
| LeaseMinutes | 60 | Time to act before release |
| HeartbeatStart / HeartbeatMinutes | 14:30 / 30 | When idle release starts, and the idle time |
| BacklogDays | 125 | Days pending that count as backlog. Claims already queued update when next processed |
| StationTimeZone | Eastern Standard Time | Windows time zone name |
| QueueTeam | A&A Distribution | Export team treated as unassigned |
| QueueHolders | (names) | Export names also treated as unassigned |
| HistoryMaxRows | 4000 | History size before archiving (100 to 4999) |

## Import behavior

- Claims are added or updated; only Awaiting Award and Awaiting Authorization join the queue.
- The export's "Assigned To" is honored. Names match `PLEX_Users` by `ExportName`, else first.last of the email. Unmatched names stay held and are never released: set `ExportName`, then import again.
- Claims missing from a file stay open.
- Closed or continued claims reopen if their lifecycle phase changes.
- Large imports use many Power Platform requests; avoid repeated imports.

## Privacy

Claim lists include veteran names, and `VeteranKey` holds the File Number, which can be a Social Security number. Limit site access to people who need it. Hidden buttons are not security; SharePoint list permissions are.
