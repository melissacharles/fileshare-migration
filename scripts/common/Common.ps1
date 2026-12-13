# Shared helpers for the migration scripts. Dot-source it: . "$PSScriptRoot/common/Common.ps1"

function New-RunLog {
    , [System.Collections.Generic.List[object]]::new()
}

# One row per thing a script checked or changed.
# Action is what happened: Created, Updated, Exists, Skipped, WhatIf, Failed and so on.
function Add-LogEntry {
    param(
        [Parameter(Mandatory)] [AllowEmptyCollection()] [System.Collections.Generic.List[object]] $Log,
        [string] $Site,
        [string] $Object,
        [string] $Name,
        [string] $Action,
        [string] $Detail = ''
    )
    $Log.Add([pscustomobject]@{
        Time   = (Get-Date).ToString('s')
        Site   = $Site
        Object = $Object
        Name   = $Name
        Action = $Action
        Detail = $Detail
    })
    $color = switch -Wildcard ($Action) { 'Created' { 'Green' } 'Updated' { 'Green' } 'Uploaded' { 'Green' } 'Failed' { 'Red' } 'WhatIf*' { 'Cyan' } default { 'Gray' } }
    Write-Host ("{0,-10} {1,-14} {2}{3}" -f $Action, $Object, $Name, $(if ($Detail) { "  ($Detail)" } else { '' })) -ForegroundColor $color
}

# Writes the log even under -WhatIf, so a dry run leaves a record of what would have happened.
function Save-RunLog {
    param(
        [Parameter(Mandatory)] [AllowEmptyCollection()] [System.Collections.Generic.List[object]] $Log,
        [Parameter(Mandatory)] [string] $Folder,
        [Parameter(Mandatory)] [string] $Prefix
    )
    [System.IO.Directory]::CreateDirectory($Folder) | Out-Null
    $base = Join-Path $Folder ("{0}-{1:yyyyMMdd-HHmmss}" -f $Prefix, (Get-Date))
    $file = "$base.csv"
    $n = 1
    while (Test-Path -LiteralPath $file) { $n++; $file = "$base-$n.csv" }
    $Log | Export-Csv -LiteralPath $file -Encoding utf8 -WhatIf:$false
    $file
}

function Get-KitConfig {
    param([Parameter(Mandatory)] [string] $Path)
    if (-not (Test-Path -LiteralPath $Path)) { throw "Config not found: $Path" }
    Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json
}

function Assert-PnPModule {
    $m = Get-Module PnP.PowerShell -ListAvailable | Sort-Object Version -Descending | Select-Object -First 1
    if (-not $m) { throw 'PnP.PowerShell is not installed. Run: Install-Module PnP.PowerShell -Scope CurrentUser' }
    if ($m.Version.Major -lt 3) { throw "PnP.PowerShell 3.x is needed. Found $($m.Version)." }
    Import-Module PnP.PowerShell -ErrorAction Stop
}

# Interactive sign-in with the kit's app registration. Returns a connection object to pass to -Connection.
function Connect-KitSite {
    param(
        [Parameter(Mandatory)] [string] $Url,
        [Parameter(Mandatory)] [string] $ClientId
    )
    Connect-PnPOnline -Url $Url -ClientId $ClientId -Interactive -ReturnConnection -WarningAction SilentlyContinue
}
