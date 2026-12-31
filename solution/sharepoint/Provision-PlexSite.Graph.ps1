#Requires -Modules Microsoft.Graph.Authentication
<#
Provisions the PLEX SharePoint lists through Microsoft Graph. Idempotent: existing lists/columns/items are skipped.
Usage: .\Provision-PlexSite.Graph.ps1 [-SiteUrl https://dvagov.sharepoint.com/sites/PLEX] [-ClientId <app id>]
Without -ClientId the Microsoft Graph Command Line Tools app is used (needs user consent to Sites.Manage.All).
#>
param(
    [string]$SiteUrl = 'https://dvagov.sharepoint.com/sites/PLEX',
    [string]$ClientId,
    [switch]$DeviceCode
)

$ErrorActionPreference = 'Stop'

$u = [uri]$SiteUrl
$connect = @{ Scopes = 'Sites.Manage.All'; NoWelcome = $true }
if ($ClientId) { $connect.ClientId = $ClientId }
if ($DeviceCode) { $connect.UseDeviceAuthentication = $true }
Connect-MgGraph @connect

$site = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/sites/$($u.Host):$($u.AbsolutePath)"
$siteId = $site.id
Write-Host "Site: $($site.webUrl)"

function Get-All($uri) {
    $items = @()
    while ($uri) {
        $r = Invoke-MgGraphRequest -Method GET -Uri $uri
        $items += $r.value
        $uri = $r.'@odata.nextLink'
    }
    $items
}

$script:listIds = @{}
function Ensure-List($title, $template = 'genericList') {
    $found = Get-All "https://graph.microsoft.com/v1.0/sites/$siteId/lists?`$select=id,displayName" | Where-Object displayName -eq $title
    if ($found) { $script:listIds[$title] = $found.id; return }
    $body = @{ displayName = $title; list = @{ template = $template } } | ConvertTo-Json -Depth 5
    $new = Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/sites/$siteId/lists" -Body $body -ContentType 'application/json'
    $script:listIds[$title] = $new.id
    Write-Host "Created list $title"
}

$script:colCache = @{}
function Ensure-Field($list, $name, $type, [string[]]$choices, [switch]$index) {
    $lid = $script:listIds[$list]
    if (-not $script:colCache[$list]) {
        $script:colCache[$list] = @(Get-All "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$lid/columns?`$select=name" | ForEach-Object name)
    }
    if ($script:colCache[$list] -contains $name) { return }
    $col = @{ name = $name; displayName = $name }
    switch ($type) {
        'Text'     { $col.text = @{} }
        'Note'     { $col.text = @{ allowMultipleLines = $true; textType = 'plain' } }
        'Number'   { $col.number = @{} }
        'DateTime' { $col.dateTime = @{ format = 'dateOnly' } }
        'Timestamp' { $col.dateTime = @{ format = 'dateTime' } }
        'Boolean'  { $col.boolean = @{} }
        'Choice'   { $col.choice = @{ allowTextEntry = $false; choices = $choices; displayAs = 'dropDown' } }
    }
    if ($index) { $col.indexed = $true }
    Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$lid/columns" -Body ($col | ConvertTo-Json -Depth 6) -ContentType 'application/json' | Out-Null
    $script:colCache[$list] += $name
}

function Get-Items($list) {
    Get-All "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$($script:listIds[$list])/items?`$expand=fields"
}

function Add-Item($list, $fields) {
    $body = @{ fields = $fields } | ConvertTo-Json -Depth 5
    Invoke-MgGraphRequest -Method POST -Uri "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$($script:listIds[$list])/items" -Body $body -ContentType 'application/json' | Out-Null
}

# ---- PLEX_Claims (one row per claim; Title = Claim ID) -------------------------------
$l = 'PLEX_Claims'; Ensure-List $l
Ensure-Field $l DateOfClaim DateTime -index
Ensure-Field $l ClaimLevelStatus Text
Ensure-Field $l Contentions Number
Ensure-Field $l DaysPending Number -index
Ensure-Field $l EPCode Text -index
Ensure-Field $l EPClaimLabel Text
Ensure-Field $l LifecyclePhase Text
Ensure-Field $l WorkType Text
Ensure-Field $l SpecialMission Text
Ensure-Field $l SpecialIssues Note
Ensure-Field $l VeteranFlash Note
Ensure-Field $l RegionalOffice Text
Ensure-Field $l VeteranName Text
Ensure-Field $l TerminalDigit Text
Ensure-Field $l PowerOfAttorney Text
Ensure-Field $l SelfAuthEligible Text

# ---- PLEX_ClaimAssignments (one row per assignment; Title = Assignment ID) -----------
$l = 'PLEX_ClaimAssignments'; Ensure-List $l
Ensure-Field $l ClaimId Text -index
Ensure-Field $l AssignedTo Text
Ensure-Field $l UserId Text -index
Ensure-Field $l Team Text
Ensure-Field $l WorkflowPosition Text
Ensure-Field $l DaysAssignedToRO Number -index
Ensure-Field $l DateOfClaim DateTime -index
Ensure-Field $l DaysPending Number
# PLEX fields (rulesv1.2 / assignmentRulesv1.0)
Ensure-Field $l PL_assignmentStatus Choice ('PendingAward','RVSRCorrection','PendingAuth','AwardCorrection','PendingConcur','ContinuedAtAuth','Closed') -index
Ensure-Field $l PL_currentStatusTime DateTime
Ensure-Field $l PL_GAPAssigned Text
Ensure-Field $l PL_AUTHAssigned Text
Ensure-Field $l PL_GAPerOfRecord Text -index
Ensure-Field $l PL_AuthOfRecord Text -index
Ensure-Field $l PL_GappedByTeam Text
Ensure-Field $l PL_AuthByTeam Text
Ensure-Field $l PL_BWN Boolean
Ensure-Field $l PL_ALS Boolean
Ensure-Field $l PL_Homeless Boolean
Ensure-Field $l PL_Backlog Boolean
Ensure-Field $l PL_Terminal Boolean
Ensure-Field $l PL_PurpleHeartOriginal Boolean
Ensure-Field $l PL_AttyFee Boolean
Ensure-Field $l PL_Excluded Boolean -index
Ensure-Field $l PL_ExcludedReason Text
Ensure-Field $l PL_reworkIndicated Boolean
Ensure-Field $l PL_reworkCount Number
Ensure-Field $l PL_Sensitive Choice ('0','6','7')
Ensure-Field $l PL_SelfAuth Boolean
Ensure-Field $l PL_Accrued Boolean
# Computed by the EnrichClaim flow: 1..6 per assignmentRulesv1.0 buckets
Ensure-Field $l PL_Bucket Number -index
Ensure-Field $l PL_LeaseStart Timestamp
Ensure-Field $l PL_Returned Boolean
Ensure-Field $l PL_ContinueRequested Boolean
Ensure-Field $l PL_ImportAssignee Text
Ensure-Field $l PL_ReassignedFrom Text
# The export's File Number; sensitive. Groups a veteran's claims.
Ensure-Field $l VeteranKey Text -index

# ---- PLEX_Users (roles) -------------------------------------------------------------
$l = 'PLEX_Users'; Ensure-List $l
Ensure-Field $l UserEmail Text -index
Ensure-Field $l Team Text
Ensure-Field $l CanGap Boolean
Ensure-Field $l CanAuth Boolean
Ensure-Field $l IsAttyFeeAuthorizer Boolean
Ensure-Field $l IsALS Boolean
Ensure-Field $l IsBWN Boolean
Ensure-Field $l SensitiveLevel Choice ('0','6','7')
Ensure-Field $l IsSelfAuthorizer Boolean
Ensure-Field $l IsAccrued Boolean
Ensure-Field $l EmployeeName Text
Ensure-Field $l SupervisorName Text
Ensure-Field $l CanImport Boolean
Ensure-Field $l IsAssistantCoach Boolean
Ensure-Field $l LastAction Timestamp
# Only needed when the export's "Assigned To" does not match first.last of the email.
Ensure-Field $l ExportName Text

# ---- PLEX_Imports (one row per upload; the CSV is its attachment) -------------------
$l = 'PLEX_Imports'; Ensure-List $l
Ensure-Field $l ImportStatus Text
Ensure-Field $l Result Note

# ---- PLEX_Config (tunable rule values) ----------------------------------------------
$l = 'PLEX_Config'; Ensure-List $l
Ensure-Field $l Value Text
$config = [ordered]@{
    BacklogDays        = '125'
    GapCap             = '3'
    TotalCap           = '5'
    LeaseMinutes       = '60'
    HeartbeatStart     = '14:30'
    HeartbeatMinutes   = '30'
    StationTarget      = '0'
    PaceStartTime      = '06:00'
    PaceGoalFinishTime = '16:00'
    GapWorkOnly        = 'No'
    AuthWorkOnly       = 'No'
    StationTimeZone    = 'Eastern Standard Time'
    QueueTeam          = 'A&A Distribution'
    QueueHolders       = 'jeffery herring,kerry chamberlain'
    HistoryMaxRows     = '4000'
}
$have = @(Get-Items $l | ForEach-Object { $_.fields.Title })
foreach ($k in $config.Keys) {
    if ($have -notcontains $k) { Add-Item $l @{ Title = $k; Value = $config[$k] } }
}

# ---- PLEX_TermLists (data-driven term lists) ----------------------------------------
$l = 'PLEX_TermLists'; Ensure-List $l
Ensure-Field $l ListName Text -index
$terms = @{
    als         = 'Amyotrophic Lateral Sclerosis','ALS'
    bwn         = 'Blue Water Navy','Blue Water Agent Orange','BWN','Nehmer'
    homeless    = 'Homeless'
    purpleHeart = 'Purple Heart'
    terminal    = 'Terminally Ill'
    attyFee     = 'Private Attorney - Fees Payable','Potential Attorney Fee'
}
$have = @(Get-Items $l | ForEach-Object { "$($_.fields.ListName)|$($_.fields.Title)" })
foreach ($list in $terms.Keys) {
    foreach ($t in $terms[$list]) {
        if ($have -notcontains "$list|$t") { Add-Item $l @{ Title = $t; ListName = $list } }
    }
}

# ---- PLEX_StatusHistory (appendHistory from state machine) --------------------------
$l = 'PLEX_StatusHistory'; Ensure-List $l
Ensure-Field $l ClaimId Text -index
Ensure-Field $l FromStatus Text
Ensure-Field $l ToStatus Text
Ensure-Field $l Card Text
Ensure-Field $l ChangedBy Text -index
Ensure-Field $l ActionTime Timestamp -index
# Performance measures; minutes are as of the action.
Ensure-Field $l Holder Text
Ensure-Field $l ActorTeam Text
Ensure-Field $l Bucket Number
Ensure-Field $l MinutesInStatus Number
Ensure-Field $l MinutesHeld Number
Ensure-Field $l LeaseMinutesLeft Number
Ensure-Field $l ReworkCount Number
Ensure-Field $l DaysPending Number
Ensure-Field $l SelfAuth Boolean
Ensure-Field $l Reason Text
Ensure-Field $l CreditTo Text
Ensure-Field $l CreditTeam Text

# ---- PLEX_Stats (one row of dashboard counts, written by the stats flow) ------------
$l = 'PLEX_Stats'; Ensure-List $l
Ensure-Field $l StatsJson Note
# Daily report rows (Title d-yyyymmdd).
Ensure-Field $l DayKey Number -index
Ensure-Field $l Inventory Note

# Older history rows are moved here as CSV files.
Ensure-List 'PLEX_Archive' 'documentLibrary'

Write-Host 'Done.'
