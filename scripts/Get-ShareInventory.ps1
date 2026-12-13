<#
.SYNOPSIS
    Scans a file share and reports what's in it and what has to be fixed before migrating to SharePoint Online.

.DESCRIPTION
    Read only. Walks every folder and file under -Path (hidden and system files included) and writes three files to -OutputFolder:

      inventory-<time>.csv   one row per folder and file: department, path, size, type, age, path length, hash, issues, action
      issues-<time>.csv      the rows that need something done (Fix, Skip or Review)
      summary-<time>.md      totals by department, file type and age, and the issues grouped by type

    The department is the first folder under -Path.

    Each item gets one action:
      Fix     must be changed before it can go to SharePoint (blocked characters, leading or trailing spaces,
              reserved names, path too long)
      Skip    shouldn't be migrated (Office temp files, system files like Thumbs.db and .DS_Store)
      Review  can be migrated, but someone should decide (duplicates, files not changed in -StaleYears,
              empty files, paths long enough to trouble the OneDrive sync client)
      OK      nothing to do

    Path length is an estimate. In SharePoint the department folder becomes a site and the path below it sits
    under a site and library URL, so the estimate is -PathPrefixLength plus the length of the path below the
    department folder. The default of 60 allows for something like "/sites/operations/Operations Documents/".

.EXAMPLE
    ./scripts/Get-ShareInventory.ps1 -Path ./sample-share
#>
[CmdletBinding()]
param(
    [string] $Path = (Join-Path (Split-Path $PSScriptRoot -Parent) 'sample-share'),
    [string] $OutputFolder = (Join-Path (Split-Path $PSScriptRoot -Parent) 'output'),
    [int] $PathPrefixLength = 60,
    [int] $MaxPathLength = 400,
    [int] $SyncPathWarning = 260,
    [int] $StaleYears = 5,
    [datetime] $AsOf = (Get-Date)
)

$ErrorActionPreference = 'Stop'

$root = [System.IO.DirectoryInfo]::new((Resolve-Path -LiteralPath $Path).ProviderPath)
if (-not $root.Exists) { throw "Share not found: $Path" }

$blockedChars = '["*:<>?|\\]'
$reservedBase = '^(CON|PRN|AUX|NUL|COM[0-9]|LPT[0-9])$'
$systemNames = '.DS_Store', 'Thumbs.db', 'desktop.ini'

$opts = [System.IO.EnumerationOptions]::new()
$opts.RecurseSubdirectories = $true
$opts.AttributesToSkip = 0
$opts.IgnoreInaccessible = $true

$rows = [System.Collections.Generic.List[object]]::new()
foreach ($item in $root.EnumerateFileSystemInfos('*', $opts)) {
    $rel = [System.IO.Path]::GetRelativePath($root.FullName, $item.FullName).Replace('\', '/')
    $parts = $rel.Split('/')
    $isFile = $item -is [System.IO.FileInfo]
    $name = $item.Name
    $below = if ($parts.Count -gt 1) { ($parts[1..($parts.Count - 1)] -join '/') } else { '' }
    $estLength = $PathPrefixLength + $below.Length
    $age = [math]::Round(($AsOf - $item.LastWriteTime).TotalDays / 365.25, 1)

    $issues = [System.Collections.Generic.List[string]]::new()
    $skip = $false; $fix = $false; $review = $false

    if ($isFile -and ($name.StartsWith('~$'))) { $issues.Add('TempFile'); $skip = $true }
    if ($isFile -and ($systemNames -contains $name -or $name.StartsWith('._'))) { $issues.Add('SystemFile'); $skip = $true }
    if (-not $skip) {
        if ($name -match $blockedChars) { $issues.Add('BlockedCharacters'); $fix = $true }
        if ($name -ne $name.Trim()) { $issues.Add('LeadingOrTrailingSpace'); $fix = $true }
        $base = if ($isFile) { [System.IO.Path]::GetFileNameWithoutExtension($name) } else { $name }
        if ($base.Trim() -match $reservedBase -or $name -eq '.lock' -or $name -like '*_vti_*') { $issues.Add('ReservedName'); $fix = $true }
        if ($parts.Count -gt 1 -and $estLength -gt $MaxPathLength) { $issues.Add('PathTooLong'); $fix = $true }
        elseif ($parts.Count -gt 1 -and $estLength -gt $SyncPathWarning) { $issues.Add('LongPathForSync'); $review = $true }
        if ($isFile -and $item.Length -eq 0) { $issues.Add('EmptyFile'); $review = $true }
        if ($isFile -and $age -gt $StaleYears) { $issues.Add('Stale'); $review = $true }
    }

    $rows.Add([pscustomobject]@{
        Type          = if ($isFile) { 'File' } else { 'Folder' }
        Department    = $parts[0]
        RelativePath  = $rel
        Name          = $name
        Extension     = if ($isFile) { [System.IO.Path]::GetExtension($name).ToLowerInvariant() } else { '' }
        SizeBytes     = if ($isFile) { $item.Length } else { '' }
        Modified      = $item.LastWriteTime.ToString('yyyy-MM-dd HH:mm')
        AgeYears      = $age
        Depth         = $parts.Count
        EstTargetPathLength = $estLength
        Hash          = if ($isFile -and -not $skip -and $item.Length -gt 0) { (Get-FileHash -LiteralPath $item.FullName -Algorithm SHA256).Hash } else { '' }
        DuplicateGroup = ''
        Issues        = $issues -join ';'
        Action        = if ($skip) { 'Skip' } elseif ($fix) { 'Fix' } elseif ($review) { 'Review' } else { 'OK' }
    })
}

# Duplicates: files with the same content
$group = 0
foreach ($g in ($rows | Where-Object { $_.Hash } | Group-Object Hash | Where-Object Count -gt 1 | Sort-Object { $_.Group[0].RelativePath })) {
    $group++
    foreach ($r in $g.Group) {
        $r.DuplicateGroup = "D$group"
        $r.Issues = (@($r.Issues -split ';' | Where-Object { $_ }) + 'Duplicate') -join ';'
        if ($r.Action -eq 'OK') { $r.Action = 'Review' }
    }
}

$rows = $rows | Sort-Object RelativePath

# ---------- output ----------

[System.IO.Directory]::CreateDirectory($OutputFolder) | Out-Null
$stamp = '{0:yyyyMMdd-HHmmss}' -f (Get-Date)
$inventoryFile = Join-Path $OutputFolder "inventory-$stamp.csv"
$issuesFile = Join-Path $OutputFolder "issues-$stamp.csv"
$summaryFile = Join-Path $OutputFolder "summary-$stamp.md"

$rows | Export-Csv -LiteralPath $inventoryFile -Encoding utf8
$rows | Where-Object Action -ne 'OK' | Export-Csv -LiteralPath $issuesFile -Encoding utf8

function Format-Size([double] $Bytes) {
    if ($Bytes -ge 1GB) { '{0:N2} GB' -f ($Bytes / 1GB) }
    elseif ($Bytes -ge 1MB) { '{0:N1} MB' -f ($Bytes / 1MB) }
    elseif ($Bytes -ge 1KB) { '{0:N0} KB' -f ($Bytes / 1KB) }
    else { "$Bytes B" }
}
# Inside a code span only the pipe needs escaping, so it doesn't end the table cell.
function Format-Code([string] $Text) { '`' + $Text.Replace('|', '\|') + '`' }

$files = @($rows | Where-Object Type -eq 'File')
$folders = @($rows | Where-Object Type -eq 'Folder')
$md = [System.Collections.Generic.List[string]]::new()

$md.Add('# Share inventory')
$md.Add('')
$md.Add("Share: ``$($root.Name)``, scanned $($AsOf.ToString('yyyy-MM-dd'))")
$md.Add('')
$md.Add("Path length is estimated as $PathPrefixLength characters for the site and library plus the path below the department folder. Limits: $MaxPathLength for SharePoint, $SyncPathWarning for the OneDrive sync client. Files not changed in $StaleYears years are counted as stale.")
$md.Add('')
$md.Add('## Totals')
$md.Add('')
$md.Add('| | Count |')
$md.Add('|---|---|')
$md.Add("| Folders | $($folders.Count) |")
$md.Add("| Files | $($files.Count) |")
$md.Add("| Size | $(Format-Size (($files | Measure-Object SizeBytes -Sum).Sum)) |")
foreach ($a in 'Fix', 'Skip', 'Review') { $md.Add("| Items to $($a.ToLower()) | $(@($rows | Where-Object Action -eq $a).Count) |") }
$md.Add('')

$md.Add('## By department')
$md.Add('')
$md.Add('| Department | Folders | Files | Size | Oldest file | Newest file | Fix | Skip | Review |')
$md.Add('|---|---|---|---|---|---|---|---|---|')
foreach ($d in ($rows | Where-Object Depth -gt 1 | Group-Object Department | Sort-Object Name)) {
    $df = @($d.Group | Where-Object Type -eq 'File')
    $sorted = $df | Sort-Object Modified
    $md.Add("| $($d.Name) | $(@($d.Group | Where-Object Type -eq 'Folder').Count) | $($df.Count) | $(Format-Size (($df | Measure-Object SizeBytes -Sum).Sum)) | $(($sorted | Select-Object -First 1).Modified.Substring(0, 10)) | $(($sorted | Select-Object -Last 1).Modified.Substring(0, 10)) | $(@($d.Group | Where-Object Action -eq 'Fix').Count) | $(@($d.Group | Where-Object Action -eq 'Skip').Count) | $(@($d.Group | Where-Object Action -eq 'Review').Count) |")
}
$md.Add('')

$md.Add('## By file type')
$md.Add('')
$md.Add('| Type | Files | Size |')
$md.Add('|---|---|---|')
foreach ($t in ($files | Group-Object Extension | Sort-Object Count -Descending)) {
    $label = if ($t.Name) { $t.Name } else { '(none)' }
    $md.Add("| $label | $($t.Count) | $(Format-Size (($t.Group | Measure-Object SizeBytes -Sum).Sum)) |")
}
$md.Add('')

$md.Add('## By age (last modified)')
$md.Add('')
$md.Add('| Age | Files | Size |')
$md.Add('|---|---|---|')
$buckets = @(
    @{ Label = 'Under 1 year'; Min = 0; Max = 1 }, @{ Label = '1 to 3 years'; Min = 1; Max = 3 },
    @{ Label = '3 to 5 years'; Min = 3; Max = 5 }, @{ Label = '5 to 10 years'; Min = 5; Max = 10 },
    @{ Label = 'Over 10 years'; Min = 10; Max = 1000 }
)
foreach ($b in $buckets) {
    $bf = @($files | Where-Object { $_.AgeYears -ge $b.Min -and $_.AgeYears -lt $b.Max })
    $md.Add("| $($b.Label) | $($bf.Count) | $(Format-Size (($bf | Measure-Object SizeBytes -Sum).Sum)) |")
}
$md.Add('')

$labels = [ordered]@{
    BlockedCharacters      = 'Character SharePoint blocks'
    LeadingOrTrailingSpace = 'Name starts or ends with a space'
    ReservedName           = 'Reserved name (CON, AUX, .lock, _vti_ and similar)'
    PathTooLong            = "Estimated path over $MaxPathLength characters"
    TempFile               = 'Office temp file (~$)'
    SystemFile             = 'System file (Thumbs.db, desktop.ini, .DS_Store)'
    Duplicate              = 'Same content as another file'
    Stale                  = "Not changed in over $StaleYears years"
    EmptyFile              = 'Empty file'
    LongPathForSync        = "Estimated path over $SyncPathWarning characters (sync client)"
}

foreach ($section in @(
        @{ Title = 'Must fix before migrating'; Action = 'Fix'; Codes = 'BlockedCharacters', 'LeadingOrTrailingSpace', 'ReservedName', 'PathTooLong' },
        @{ Title = 'Will be skipped'; Action = 'Skip'; Codes = 'TempFile', 'SystemFile' })) {
    $md.Add("## $($section.Title)")
    $md.Add('')
    $sectionRows = @($rows | Where-Object Action -eq $section.Action)
    if (-not $sectionRows) { $md.Add('None.'); $md.Add(''); continue }
    $md.Add('| Issue | Detail | Type | Path |')
    $md.Add('|---|---|---|---|')
    foreach ($code in $section.Codes) {
        foreach ($r in ($sectionRows | Where-Object { ($_.Issues -split ';') -contains $code })) {
            $detail = switch ($code) {
                'BlockedCharacters' { (([regex]::Matches($r.Name, $blockedChars) | ForEach-Object Value | Select-Object -Unique) | ForEach-Object { Format-Code $_ }) -join ' ' }
                'PathTooLong' { "$($r.EstTargetPathLength) characters" }
                default { '' }
            }
            $md.Add("| $($labels[$code]) | $detail | $($r.Type) | $(Format-Code $r.RelativePath) |")
        }
    }
    $md.Add('')
}

$md.Add('## To review')
$md.Add('')
$md.Add('| Issue | Count |')
$md.Add('|---|---|')
foreach ($code in 'Duplicate', 'Stale', 'EmptyFile', 'LongPathForSync') {
    $md.Add("| $($labels[$code]) | $(@($rows | Where-Object { ($_.Issues -split ';') -contains $code }).Count) |")
}
$md.Add('')
$dupes = @($rows | Where-Object DuplicateGroup | Group-Object DuplicateGroup)
if ($dupes) {
    $md.Add('Duplicate groups:')
    $md.Add('')
    $md.Add('| Group | Path | Size | Modified |')
    $md.Add('|---|---|---|---|')
    foreach ($g in $dupes) { foreach ($r in $g.Group) { $md.Add("| $($g.Name) | $(Format-Code $r.RelativePath) | $(Format-Size $r.SizeBytes) | $($r.Modified) |") } }
    $md.Add('')
}
$sync = @($rows | Where-Object { ($_.Issues -split ';') -contains 'LongPathForSync' })
if ($sync) {
    $md.Add('Long paths for the sync client:')
    $md.Add('')
    foreach ($r in $sync) { $md.Add("- $(Format-Code $r.RelativePath) ($($r.EstTargetPathLength) characters)") }
    $md.Add('')
}
$md.Add("Stale files are listed in the issues CSV. Most are under $((@($rows | Where-Object { ($_.Issues -split ';') -contains 'Stale' } | ForEach-Object { ($_.RelativePath -split '/')[0..1] -join '/' } | Group-Object | Sort-Object Count -Descending | Select-Object -First 3 | ForEach-Object Name) -join ' and ')).")

$md | Set-Content -LiteralPath $summaryFile -Encoding utf8

Write-Host ("{0} folders, {1} files, {2}" -f $folders.Count, $files.Count, (Format-Size (($files | Measure-Object SizeBytes -Sum).Sum)))
Write-Host ("Fix: {0}  Skip: {1}  Review: {2}" -f @($rows | Where-Object Action -eq 'Fix').Count, @($rows | Where-Object Action -eq 'Skip').Count, @($rows | Where-Object Action -eq 'Review').Count)
Write-Host "Inventory: $inventoryFile"
Write-Host "Issues:    $issuesFile"
Write-Host "Summary:   $summaryFile"
