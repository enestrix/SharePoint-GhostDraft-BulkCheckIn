# ============================================================
# BulkCheckIn-GhostDrafts.ps1
#
# Finds and checks in SharePoint Online "ghost draft" files —
# files uploaded but never initially checked in.
#
# Per file: TakeOverCheckOut → MajorCheckIn → Restore Editor/Author
#
# Use -WhatIf to list all ghost drafts without making changes.
# ============================================================

param(
    [Parameter(Mandatory)]
    [string]$SiteURL,

    [Parameter(Mandatory)]
    [string]$ListName,

    [Parameter(Mandatory)]
    [string]$ClientId,

    [string]$CheckInComment = "Bulk check-in by IT",

    [switch]$WhatIf
)

# --- Connect & load ghost drafts ---
Connect-PnPOnline -Url $SiteURL -ClientId $ClientId
$Ctx  = Get-PnPContext
$List = $Ctx.Web.Lists.GetByTitle($ListName)
$Drafts = $List.GetCheckedOutFiles()
$Ctx.Load($Drafts)
$Ctx.ExecuteQuery()

if ($Drafts.Count -eq 0) {
    Write-Host "No ghost drafts found." -ForegroundColor Green
    exit
}

# --- Resolve user IDs ---
$UserMap = @{}
$Drafts | ForEach-Object { [int]$_.CheckedOutById } | Select-Object -Unique | ForEach-Object {
    try {
        $U = Get-PnPUser -Identity $_
        $UserMap[$_] = @{ Name = $U.Title; Email = $U.Email }
    } catch {
        $UserMap[$_] = @{ Name = "Unknown (ID: $_)"; Email = $null }
    }
}

# --- Path normalization (API returns doubled site prefix) ---
$SitePath = ([Uri]$SiteURL).AbsolutePath.TrimEnd('/')

Write-Host "$($Drafts.Count) ghost draft(s) found.$(if($WhatIf){' (WhatIf mode — no changes)'})" -ForegroundColor Cyan
Write-Host ""

$ok = 0; $fail = 0

foreach ($Draft in $Drafts) {
    $RawPath  = $Draft.ServerRelativePath.DecodedUrl
    $Path     = $RawPath -replace "^$([regex]::Escape($SitePath)){2}", $SitePath
    $File     = Split-Path $Path -Leaf
    $UserId   = [int]$Draft.CheckedOutById
    $User     = $UserMap[$UserId]

    if ($WhatIf) {
        Write-Host "  $File  [$($User.Name)]" -ForegroundColor Gray
        Write-Host "    $Path" -ForegroundColor DarkGray
        $ok++
        continue
    }

    Write-Host "$File ($($User.Name))" -ForegroundColor Yellow -NoNewline
    try {
        # 1. Take ownership
        $Draft.TakeOverCheckOut()
        $Ctx.ExecuteQuery()

        # 2. Check in (content preserved!)
        Set-PnPFileCheckedIn -Url $Path -CheckinType MajorCheckIn -Comment $CheckInComment

        # 3. Restore original Editor/Author
        if ($User.Email) {
            $Item = Get-PnPFile -Url $Path -AsListItem
            Set-PnPListItem -List $ListName -Identity $Item.Id -Values @{
                "Editor" = $User.Email
                "Author" = $User.Email
            } -UpdateType UpdateOverwriteVersion | Out-Null
        }

        Write-Host " OK" -ForegroundColor Green
        $ok++
    }
    catch {
        Write-Host " FAILED: $($_.Exception.Message)" -ForegroundColor Red
        $fail++
    }
}

# --- Summary ---
Write-Host "`nDone. $ok succeeded, $fail failed." -ForegroundColor $(if($fail -eq 0){"Green"}else{"Yellow"})

if (-not $WhatIf -and $fail -lt $Drafts.Count) {
    $Remaining = $List.GetCheckedOutFiles()
    $Ctx.Load($Remaining)
    $Ctx.ExecuteQuery()
    Write-Host "Remaining ghost drafts: $($Remaining.Count)" -ForegroundColor $(if($Remaining.Count -eq 0){"Green"}else{"Red"})
}
