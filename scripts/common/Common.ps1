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

# ---------- SharePoint name rules ----------
# Used by the migration script to decide what to skip and how to rename. Get-ShareInventory.ps1 flags the same things.

$script:BlockedCharsPattern = '["*:<>?|\\]'
$script:ReservedBasePattern = '^(CON|PRN|AUX|NUL|COM[0-9]|LPT[0-9])$'

# Returns why a file shouldn't be migrated, or nothing if it should.
function Get-SkipReason {
    param([Parameter(Mandatory)] [string] $Name)
    if ($Name.StartsWith('~$')) { return 'TempFile' }
    if (@('.DS_Store', 'Thumbs.db', 'desktop.ini') -contains $Name -or $Name.StartsWith('._')) { return 'SystemFile' }
}

# Returns a name SharePoint accepts. Blocked characters become an underscore, leading and trailing spaces
# are trimmed, _vti_ becomes vti_, and a reserved name gets an underscore added (AUX.csv -> AUX_.csv).
# A name that's already fine comes back unchanged.
function Repair-SharePointName {
    param(
        [Parameter(Mandatory)] [string] $Name,
        [switch] $IsFolder
    )
    $n = ($Name -replace $script:BlockedCharsPattern, '_').Trim()
    $n = $n -replace '_vti_', 'vti_'
    if ($n -eq '.lock') { return '_lock' }
    if ($IsFolder) {
        if ($n -match $script:ReservedBasePattern) { $n += '_' }
        return $n
    }
    $ext = [System.IO.Path]::GetExtension($n)
    $base = [System.IO.Path]::GetFileNameWithoutExtension($n).Trim()
    if ($base -match $script:ReservedBasePattern) { $base += '_' }
    "$base$ext"
}

# ---------- mapping and migration plan (used by Invoke-Migration.ps1 and Test-Migration.ps1) ----------

# Reads mapping.csv and checks it against sites.json. Stops with a list of problems if anything is wrong.
function Import-KitMapping {
    param(
        [Parameter(Mandatory)] [string] $Path,
        [Parameter(Mandatory)] $Config
    )
    $rows = @(Import-Csv -LiteralPath $Path)
    $docTypes = ($Config.columns | Where-Object internalName -eq 'fsmDocumentType').choices
    $problems = [System.Collections.Generic.List[string]]::new()
    $n = 1
    foreach ($r in $rows) {
        $n++
        $r.SourceFolder = $r.SourceFolder.Trim().Trim('/')
        $r.TargetFolder = "$($r.TargetFolder)".Trim().Trim('/')
        $site = $Config.departments | Where-Object { $_.url -eq $r.TargetSite }
        if (-not $r.SourceFolder) { $problems.Add("Line ${n}: SourceFolder is empty") }
        if ($r.Include -notin 'Yes', 'No') { $problems.Add("Line ${n}: Include must be Yes or No") }
        if (-not $site) { $problems.Add("Line ${n}: TargetSite $($r.TargetSite) isn't in sites.json"); continue }
        $lib = $site.libraries | Where-Object title -eq $r.TargetLibrary
        if (-not $lib) { $problems.Add("Line ${n}: library $($r.TargetLibrary) isn't on $($r.TargetSite) in sites.json") }
        if ($r.Department -notin $Config.departments.name) { $problems.Add("Line ${n}: Department $($r.Department) isn't in sites.json") }
        if ($r.DocumentType -and $docTypes -notcontains $r.DocumentType) { $problems.Add("Line ${n}: Document Type $($r.DocumentType) isn't one of the choices") }
        if ($r.RetainYears -and $r.RetainYears -notmatch '^\d+$') { $problems.Add("Line ${n}: RetainYears must be a whole number") }
        $r | Add-Member -NotePropertyName LibraryUrl -NotePropertyValue $lib.url -Force
    }
    if ($problems.Count) { throw "Mapping file has problems:`n  $($problems -join "`n  ")" }
    , $rows
}

# The row with the longest matching SourceFolder wins; within that, a matching FileNamePattern beats no pattern.
function Find-MappingRow {
    param($Rows, [string] $RelPath, [string] $Name)
    $Rows |
        Where-Object { $RelPath.StartsWith("$($_.SourceFolder)/", [System.StringComparison]::OrdinalIgnoreCase) -and (-not $_.FileNamePattern -or $Name -like $_.FileNamePattern) } |
        Sort-Object @{ Expression = { $_.SourceFolder.Length }; Descending = $true }, @{ Expression = { [bool]$_.FileNamePattern }; Descending = $true } |
        Select-Object -First 1
}

# Works out, for every file on the share, whether it migrates, where to, under what name and with what
# metadata. Action is Upload or Skipped. Detail lists renames, skip reasons and review dates.
function Get-MigrationPlan {
    param(
        [Parameter(Mandatory)] [string] $SharePath,
        [Parameter(Mandatory)] $Rows,
        [string[]] $Department,
        [int] $StaleYears = 5,
        [int] $ReviewAfterYears = 1,
        [int] $MaxPathLength = 400,
        [datetime] $AsOf = (Get-Date)
    )
    $share = [System.IO.DirectoryInfo]::new((Resolve-Path -LiteralPath $SharePath).ProviderPath)
    $opts = [System.IO.EnumerationOptions]::new()
    $opts.RecurseSubdirectories = $true
    $opts.AttributesToSkip = 0
    $opts.IgnoreInaccessible = $true

    $plan = [System.Collections.Generic.List[object]]::new()
    $taken = @{}
    foreach ($f in ($share.EnumerateFiles('*', $opts) | Sort-Object FullName)) {
        $rel = [System.IO.Path]::GetRelativePath($share.FullName, $f.FullName).Replace('\', '/')
        $row = Find-MappingRow $Rows $rel $f.Name
        $dept = if ($row) { $row.Department } else { $rel.Split('/')[0] }
        if ($Department -and $Department -notcontains $dept) { continue }

        $p = [pscustomobject]@{
            Department = $dept; SourcePath = $rel; FullName = $f.FullName; SizeBytes = $f.Length
            Modified = $f.LastWriteTime; Site = $row.TargetSite; Library = $row.TargetLibrary
            Folder = ''; FileName = ''; TargetPath = ''; DocumentType = $row.DocumentType
            RetainUntil = $null; Action = ''; Detail = [System.Collections.Generic.List[string]]::new()
        }
        $plan.Add($p)

        $skip = Get-SkipReason $f.Name
        if ($skip) { $p.Action = 'Skipped'; $p.Detail.Add($skip); continue }
        if (-not $row) { $p.Action = 'Skipped'; $p.Detail.Add('NotMapped'); continue }
        if ($row.Include -eq 'No') { $p.Action = 'Skipped'; $p.Detail.Add('Excluded in mapping'); continue }

        $below = $rel.Substring($row.SourceFolder.Length + 1).Split('/')
        $folders = @()
        if ($row.TargetFolder) { $folders += $row.TargetFolder.Split('/') }
        for ($i = 0; $i -lt $below.Count - 1; $i++) {
            $seg = $below[$i]
            $fixed = Repair-SharePointName $seg -IsFolder
            if ($fixed -ne $seg) { $p.Detail.Add("folder '$seg' renamed '$fixed'") }
            $folders += $fixed
        }
        $name = Repair-SharePointName $f.Name
        if ($name -ne $f.Name) { $p.Detail.Add("renamed from '$($f.Name)'") }

        $p.Folder = (@($row.LibraryUrl) + $folders) -join '/'
        $target = "$($row.TargetSite)/$($p.Folder)/$name"
        $k = 2
        while ($taken.ContainsKey($target.ToLowerInvariant())) {
            # Parentheses around -replace, or PowerShell reads its comma as a second method argument
            $base = [System.IO.Path]::GetFileNameWithoutExtension(($name -replace ' \(\d+\)(?=\.[^.]*$|$)', ''))
            $name = "$base ($k)$([System.IO.Path]::GetExtension($name))"
            $target = "$($row.TargetSite)/$($p.Folder)/$name"
            $k++
        }
        if ($k -gt 2) { $p.Detail.Add("name already used in the target, saved as '$name'") }
        $taken[$target.ToLowerInvariant()] = $true
        $p.FileName = $name
        $p.TargetPath = $target

        if ($target.Length -gt $MaxPathLength) {
            $p.Action = 'Skipped'
            $p.Detail.Add("PathTooLong ($($target.Length) characters, limit $MaxPathLength)")
            continue
        }

        $ageYears = ($AsOf - $f.LastWriteTime).TotalDays / 365.25
        if ($ageYears -gt $StaleYears) {
            $p.RetainUntil = $AsOf.Date.AddYears($ReviewAfterYears)
            $p.Detail.Add('stale, review date set')
        } elseif ($row.RetainYears) {
            $p.RetainUntil = $f.LastWriteTime.Date.AddYears([int]$row.RetainYears)
            if ($p.RetainUntil -lt $AsOf.Date) {
                $p.RetainUntil = $AsOf.Date.AddYears($ReviewAfterYears)
                $p.Detail.Add('retention date already passed, review date set')
            }
        }
        $p.Action = 'Upload'
    }
    , $plan
}

# SharePoint writes column values into Office files when it stores them, so their size in SharePoint
# never matches the source.
function Test-OfficeFile([string] $Name) {
    [System.IO.Path]::GetExtension($Name).ToLowerInvariant() -in '.docx', '.docm', '.xlsx', '.xlsm', '.pptx', '.pptm'
}

# The migration sets Modified to the source's last-modified date, so this tells an unchanged file from a changed one.
function Test-SameModified($SharePointValue, [datetime] $Source) {
    if (-not $SharePointValue) { return $false }
    $sp = [datetime]$SharePointValue
    if ($sp.Kind -eq [System.DateTimeKind]::Unspecified) { $sp = [datetime]::SpecifyKind($sp, [System.DateTimeKind]::Utc) }
    [math]::Abs(($sp.ToUniversalTime() - $Source.ToUniversalTime()).TotalSeconds) -lt 2
}
