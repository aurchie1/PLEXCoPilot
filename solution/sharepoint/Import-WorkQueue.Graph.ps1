#Requires -Modules Microsoft.Graph.Authentication
<#
Loads a Work Queue CSV export into PLEX_Claims and PLEX_ClaimAssignments through Microsoft Graph. Idempotent:
claims and assignments already present (matched on Title) are skipped.
Every claim is loaded. Only claims whose Lifecycle Phase is in -AssignmentPhases get an assignment row (the work queue);
assignments are created unassigned (no UserId) so the Power App "get next" picks them up. Status and flags are set by the Enrich flow.
Usage: .\Import-WorkQueue.Graph.ps1 [-Path <csv>] [-AssignmentPhases 'Awaiting Award','Awaiting Authorization'] [-WhatIf]
Defaults to the newest WorkQueueExport_*.csv in ..\..\buildDocuments.
#>
param(
    [string]$Path,
    [string]$SiteUrl = 'https://dvagov.sharepoint.com/sites/PLEX',
    [string[]]$AssignmentPhases = @('Awaiting Award', 'Awaiting Authorization'),
    [string]$ClientId,
    [switch]$DeviceCode,
    [switch]$WhatIf
)

$ErrorActionPreference = 'Stop'

if (-not $Path) {
    $Path = (Get-ChildItem (Join-Path $PSScriptRoot '..\..\buildDocuments') -Filter 'WorkQueueExport_*.csv' |
        Sort-Object LastWriteTime -Descending | Select-Object -First 1).FullName
}
if (-not $Path -or -not (Test-Path $Path)) { throw "CSV not found: $Path" }
Write-Host "Source: $Path"

# Excel-safe export values look like ="123"; strip the wrapper and trim.
function Clean($v) {
    if ($null -eq $v) { return '' }
    $s = "$v".Trim()
    if ($s -match '^="(.*)"$') { $s = $Matches[1] }
    $s.Trim()
}
function ToNumber($v) {
    $s = Clean $v
    $n = 0.0
    if ([double]::TryParse($s, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { $n } else { $null }
}
function ToDate($v) {
    $s = Clean $v
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact($s, 'MM/dd/yyyy', [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$d)) {
        $d.ToString('yyyy-MM-ddT00:00:00Z')
    } else { $null }
}
function Put($h, $k, $v) { if ($null -ne $v -and "$v" -ne '') { $h[$k] = $v } }

$rows = Import-Csv $Path | Where-Object { (Clean $_.'Claim ID') -ne '' }
Write-Host "$($rows.Count) claims in CSV"

$u = [uri]$SiteUrl
$connect = @{ Scopes = 'Sites.ReadWrite.All'; NoWelcome = $true }
if ($ClientId) { $connect.ClientId = $ClientId }
if ($DeviceCode) { $connect.UseDeviceAuthentication = $true }
Connect-MgGraph @connect

$site = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/sites/$($u.Host):$($u.AbsolutePath)"
$siteId = $site.id

function Get-All($uri) {
    $items = @()
    while ($uri) {
        $r = Invoke-MgGraphRequest -Method GET -Uri $uri
        $items += $r.value
        $uri = $r.'@odata.nextLink'
    }
    $items
}
function Get-ListId($title) {
    $f = Get-All "https://graph.microsoft.com/v1.0/sites/$siteId/lists?`$select=id,displayName" | Where-Object displayName -eq $title
    if (-not $f) { throw "List $title not found. Run Provision-PlexSite.Graph.ps1 first." }
    $f.id
}
function Get-Titles($listId) {
    $set = @{}
    Get-All "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$listId/items?`$expand=fields(`$select=Title)&`$top=999" |
        ForEach-Object { $set[$_.fields.Title] = $true }
    $set
}
function Add-Item($listId, $fields) {
    $body = @{ fields = $fields } | ConvertTo-Json -Depth 5
    Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$listId/items" -Body $body -ContentType 'application/json' | Out-Null
}

$claimsList = Get-ListId 'PLEX_Claims'
$assignList = Get-ListId 'PLEX_ClaimAssignments'
$haveClaims = Get-Titles $claimsList
$haveAssign = Get-Titles $assignList

# Claims first so the Enrich flow finds the claim row when an assignment is created.
$addedClaims = 0
foreach ($r in $rows) {
    $id = Clean $r.'Claim ID'
    if ($haveClaims[$id]) { continue }
    $f = @{ Title = $id }
    Put $f DateOfClaim (ToDate $r.'Date of Claim')
    Put $f ClaimLevelStatus (Clean $r.'Claim Level Status')
    Put $f Contentions (ToNumber $r.Contentions)
    Put $f DaysPending (ToNumber $r.'Days Pending')
    Put $f EPCode (Clean $r.'EP Code')
    Put $f EPClaimLabel (Clean $r.'EP Claim Label')
    Put $f LifecyclePhase (Clean $r.'Lifecycle Phase')
    Put $f WorkType (Clean $r.'Work Type')
    Put $f SpecialMission (Clean $r.'Special Mission')
    Put $f SpecialIssues (Clean $r.'Special Issues')
    Put $f VeteranFlash (Clean $r.'Veteran Flash')
    Put $f RegionalOffice (Clean $r.'Regional Office')
    Put $f VeteranName (Clean $r.'Veteran Name')
    Put $f TerminalDigit (Clean $r.'Terminal Digit')
    Put $f PowerOfAttorney (Clean $r.'Power of Attorney')
    Put $f SelfAuthEligible (Clean $r.'Self Auth Eligible')
    if ($WhatIf) { Write-Host "Would add claim $id" } else { Add-Item $claimsList $f }
    $addedClaims++
    if ($addedClaims % 25 -eq 0) { Write-Host "  $addedClaims claims..." }
}
$verb = if ($WhatIf) { 'that would be added (dry run)' } else { 'added' }
Write-Host "Claims ${verb}: $addedClaims"

$addedAssign = 0
foreach ($r in $rows) {
    if ($AssignmentPhases -notcontains (Clean $r.'Lifecycle Phase')) { continue }
    $claimId = Clean $r.'Claim ID'
    $aid = "A-$claimId"
    if ($haveAssign[$aid]) { continue }
    $f = @{ Title = $aid; ClaimId = $claimId }
    Put $f Team (Clean $r.Team)
    Put $f WorkflowPosition (Clean $r.'Workflow Position')
    Put $f DaysAssignedToRO (ToNumber $r.'Days Assigned to RO')
    Put $f DateOfClaim (ToDate $r.'Date of Claim')
    Put $f DaysPending (ToNumber $r.'Days Pending')
    if ($WhatIf) { Write-Host "Would add assignment $aid" } else { Add-Item $assignList $f }
    $addedAssign++
}
Write-Host "Assignments ${verb}: $addedAssign (phases: $($AssignmentPhases -join ', '))"
if ($WhatIf) { Write-Host 'Dry run only: nothing was written. Run again without -WhatIf to load the data.' }
else { Write-Host 'Done. The Enrich flow runs within about a minute per assignment and sets status, flags and bucket.' }
