#Requires -Modules Microsoft.Graph.Authentication
<#
Removes leftover field_N columns (from an earlier CSV-created list) from the PLEX lists.
Preview only unless -Apply is given. Deleting a column permanently deletes the values stored in it.
Usage: .\Remove-LegacyColumns.Graph.ps1          # preview
       .\Remove-LegacyColumns.Graph.ps1 -Apply   # delete
#>
param(
    [string]$SiteUrl = 'https://dvagov.sharepoint.com/sites/PLEX',
    [string]$ClientId,
    [switch]$DeviceCode,
    [switch]$Apply
)

$ErrorActionPreference = 'Stop'

$u = [uri]$SiteUrl
$connect = @{ Scopes = 'Sites.Manage.All'; NoWelcome = $true }
if ($ClientId) { $connect.ClientId = $ClientId }
if ($DeviceCode) { $connect.UseDeviceAuthentication = $true }
Connect-MgGraph @connect

$site = Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/sites/$($u.Host):$($u.AbsolutePath)"
$base = "https://graph.microsoft.com/v1.0/sites/$($site.id)/lists"

function Get-All($uri) {
    $items = @()
    while ($uri) {
        $r = Invoke-MgGraphRequest -Method GET -Uri $uri
        $items += $r.value
        $uri = $r.'@odata.nextLink'
    }
    $items
}

$lists = Get-All "$base`?`$select=id,displayName"
foreach ($title in 'PLEX_Claims', 'PLEX_ClaimAssignments', 'PLEX_Users', 'PLEX_Config', 'PLEX_TermLists', 'PLEX_StatusHistory') {
    $list = $lists | Where-Object displayName -eq $title
    if (-not $list) { Write-Host "`n${title}: not found"; continue }

    $columns = @(Get-All "$base/$($list.id)/columns")
    $legacy = @($columns | Where-Object { $_.name -match '^field_\d+$' } | Sort-Object { [int]($_.name -replace 'field_') })
    $rows = @(Get-All "$base/$($list.id)/items?`$expand=fields&`$top=999")
    Write-Host "`n${title}: $($rows.Count) items, $($legacy.Count) legacy columns"

    foreach ($col in $legacy) {
        $filled = @($rows | Where-Object { "$($_.fields[$col.name])" -ne '' }).Count
        $twin = $columns | Where-Object { $_.displayName -eq $col.displayName -and $_.name -ne $col.name }
        $kept = if ($twin) { "kept column: $($twin[0].name)" } else { 'NO replacement column' }
        Write-Host ('  {0,-9} {1,-24} {2,4} items with a value; {3}' -f $col.name, $col.displayName, $filled, $kept)
        if ($Apply) { Invoke-MgGraphRequest -Method DELETE -Uri "$base/$($list.id)/columns/$($col.id)" | Out-Null }
    }
}

if ($Apply) { Write-Host "`nLegacy columns deleted." }
else { Write-Host "`nPreview only: nothing was changed. Run again with -Apply to delete the columns listed above." }
