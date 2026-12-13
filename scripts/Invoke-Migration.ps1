<#
.SYNOPSIS
    Migrates files from a department share to SharePoint Online, using config/mapping.csv.

.DESCRIPTION
    For each file under -SharePath:

      1. Skips Office temp files (~$) and system files (Thumbs.db, desktop.ini, .DS_Store).
      2. Finds its mapping row. The row with the longest matching SourceFolder wins, and within that,
         a row whose FileNamePattern matches beats a row with no pattern. No row means the file is
         reported as NotMapped. Include = No means it's reported as Excluded.
      3. Builds the target path: the row's library, then its TargetFolder, then the folders below
         SourceFolder. Folder and file names SharePoint won't accept are renamed (see
         Repair-SharePointName in common/Common.ps1) and the rename is logged. If two files end up
         with the same target name, the second gets " (2)" added.
      4. Skips a file whose target path is longer than -MaxPathLength and reports it, so it can be
         shortened at the source.
      5. Sets the metadata: Department, Document Type, Source Path, and Retain Until. Retain Until is
         the file's last-modified date plus the row's RetainYears. A file not changed in -StaleYears
         gets a review date instead: -ReviewAfterYears from today. The file's last-modified date is
         kept as Modified in SharePoint.
      6. Uploads it, unless it's already there: same Source Path, and a Modified date in SharePoint that
         matches the file's last-modified date. Size isn't used for this, because SharePoint writes
         column values into Office files and changes their size. A file changed at the source has a new
         last-modified date and is uploaded again over the old copy. A file an earlier run uploaded but
         didn't finish (no Source Path, and the same size or an Office file) just gets its metadata set. If SharePoint is still
         processing a new file when the metadata is set, or changes Modified again just after, the update is
         checked and retried up to 3 times.

    Supports -WhatIf: signs in and reads what's already in each library, so it can say what would be
    uploaded, skipped or renamed, but uploads nothing. Every file is logged to output/migration-<time>.csv.

.EXAMPLE
    ./scripts/Invoke-Migration.ps1 -Department Finance -WhatIf

.EXAMPLE
    ./scripts/Invoke-Migration.ps1 -Department Finance
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string] $SharePath = (Join-Path (Split-Path $PSScriptRoot -Parent) 'sample-share'),
    [string] $MappingPath = (Join-Path (Split-Path $PSScriptRoot -Parent) 'config/mapping.csv'),
    [string] $ConfigPath = (Join-Path (Split-Path $PSScriptRoot -Parent) 'config/sites.json'),
    [string] $LogFolder = (Join-Path (Split-Path $PSScriptRoot -Parent) 'output'),
    # Only migrate these departments (the Department column in the mapping).
    [string[]] $Department,
    [int] $StaleYears = 5,
    [int] $ReviewAfterYears = 1,
    [int] $MaxPathLength = 400,
    [datetime] $AsOf = (Get-Date)
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'common/Common.ps1')

$cfg = Get-KitConfig $ConfigPath
$share = [System.IO.DirectoryInfo]::new((Resolve-Path -LiteralPath $SharePath).ProviderPath)

# ---------- read and check the mapping ----------

$rows = @(Import-Csv -LiteralPath $MappingPath)
$docTypes = ($cfg.columns | Where-Object internalName -eq 'fsmDocumentType').choices
$problems = [System.Collections.Generic.List[string]]::new()
$n = 1
foreach ($r in $rows) {
    $n++
    $r.SourceFolder = $r.SourceFolder.Trim().Trim('/')
    $r.TargetFolder = "$($r.TargetFolder)".Trim().Trim('/')
    $site = $cfg.departments | Where-Object { $_.url -eq $r.TargetSite }
    if (-not $r.SourceFolder) { $problems.Add("Line ${n}: SourceFolder is empty") }
    if ($r.Include -notin 'Yes', 'No') { $problems.Add("Line ${n}: Include must be Yes or No") }
    if (-not $site) { $problems.Add("Line ${n}: TargetSite $($r.TargetSite) isn't in sites.json"); continue }
    $lib = $site.libraries | Where-Object title -eq $r.TargetLibrary
    if (-not $lib) { $problems.Add("Line ${n}: library $($r.TargetLibrary) isn't on $($r.TargetSite) in sites.json") }
    if ($r.Department -notin $cfg.departments.name) { $problems.Add("Line ${n}: Department $($r.Department) isn't in sites.json") }
    if ($r.DocumentType -and $docTypes -notcontains $r.DocumentType) { $problems.Add("Line ${n}: Document Type $($r.DocumentType) isn't one of the choices") }
    if ($r.RetainYears -and $r.RetainYears -notmatch '^\d+$') { $problems.Add("Line ${n}: RetainYears must be a whole number") }
    $r | Add-Member -NotePropertyName LibraryUrl -NotePropertyValue $lib.url -Force
}
if ($problems.Count) { throw "Mapping file has problems:`n  $($problems -join "`n  ")" }
if ($Department) {
    $unknown = @($Department | Where-Object { $_ -notin $cfg.departments.name })
    if ($unknown) { throw "Unknown department: $($unknown -join ', ')" }
}

# Sets the metadata and the original modified date in one update, so the file keeps a single version.
# Right after an upload SharePoint can still be working on the file (it reads Office files' properties),
# and the update then fails with "has been modified by". Wait, read the item again and retry.
function Set-FileMetadata($Plan, [string] $Library, $Connection) {
    $values = @{
        fsmDepartment   = $Plan.Department
        fsmDocumentType = $Plan.DocumentType
        fsmSourcePath   = $Plan.SourcePath
        Modified        = $Plan.Modified
    }
    if ($Plan.RetainUntil) { $values['fsmRetainUntil'] = $Plan.RetainUntil }
    # SharePoint can also finish processing after the update and move Modified to the current time,
    # so read the item back and set it again if the date didn't stick.
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try {
            $item = Get-PnPFile -Url $Plan.TargetPath -AsListItem -Connection $Connection
            Set-PnPListItem -List $Library -Identity $item.Id -Values $values -UpdateType UpdateOverwriteVersion -Connection $Connection | Out-Null
            $check = Get-PnPFile -Url $Plan.TargetPath -AsListItem -Connection $Connection
            if (Test-SameModified $check['Modified'] $Plan.Modified) {
                if ($attempt -gt 1) { $Plan.Detail.Add("metadata set on try $attempt") }
                return
            }
            if ($attempt -eq 3) { throw "Modified date didn't stick after $attempt tries (SharePoint shows $($check['Modified']))" }
        }
        catch {
            if ($attempt -eq 3 -or $_.Exception.Message -notmatch 'has been modified by') { throw }
        }
        Start-Sleep -Seconds (3 * $attempt)
    }
}

# SharePoint writes column values into Office files when it stores them, so their size in SharePoint
# never matches the source. The script sets Modified to the source's last-modified date, so that's
# what tells an unchanged file from a changed one.
function Test-OfficeFile([string] $Name) {
    [System.IO.Path]::GetExtension($Name).ToLowerInvariant() -in '.docx', '.docm', '.xlsx', '.xlsm', '.pptx', '.pptm'
}
function Test-SameModified($SharePointValue, [datetime] $Source) {
    if (-not $SharePointValue) { return $false }
    $sp = [datetime]$SharePointValue
    if ($sp.Kind -eq [System.DateTimeKind]::Unspecified) { $sp = [datetime]::SpecifyKind($sp, [System.DateTimeKind]::Utc) }
    [math]::Abs(($sp.ToUniversalTime() - $Source.ToUniversalTime()).TotalSeconds) -lt 2
}

function Find-MappingRow([string] $RelPath, [string] $Name) {
    $rows |
        Where-Object { $RelPath.StartsWith("$($_.SourceFolder)/", [System.StringComparison]::OrdinalIgnoreCase) -and (-not $_.FileNamePattern -or $Name -like $_.FileNamePattern) } |
        Sort-Object @{ Expression = { $_.SourceFolder.Length }; Descending = $true }, @{ Expression = { [bool]$_.FileNamePattern }; Descending = $true } |
        Select-Object -First 1
}

# ---------- plan every file ----------

$opts = [System.IO.EnumerationOptions]::new()
$opts.RecurseSubdirectories = $true
$opts.AttributesToSkip = 0
$opts.IgnoreInaccessible = $true

$plan = [System.Collections.Generic.List[object]]::new()
$taken = @{}
foreach ($f in ($share.EnumerateFiles('*', $opts) | Sort-Object FullName)) {
    $rel = [System.IO.Path]::GetRelativePath($share.FullName, $f.FullName).Replace('\', '/')
    $row = Find-MappingRow $rel $f.Name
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
        $base = [System.IO.Path]::GetFileNameWithoutExtension($name -replace ' \(\d+\)(?=\.[^.]*$|$)', '')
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
        $p.Detail.Add("stale, review date set")
    } elseif ($row.RetainYears) {
        $p.RetainUntil = $f.LastWriteTime.Date.AddYears([int]$row.RetainYears)
        if ($p.RetainUntil -lt $AsOf.Date) {
            $p.RetainUntil = $AsOf.Date.AddYears($ReviewAfterYears)
            $p.Detail.Add('retention date already passed, review date set')
        }
    }
    $p.Action = 'Upload'
}

# ---------- upload ----------

if (-not ($plan | Where-Object Action -eq 'Upload')) {
    Write-Warning 'Nothing to upload.'
} else {
    Assert-PnPModule
}

$log = [System.Collections.Generic.List[object]]::new()
try {
    foreach ($siteGroup in ($plan | Where-Object Action -eq 'Upload' | Group-Object Site)) {
        $siteUrl = $cfg.tenantUrl + $siteGroup.Name
        Write-Host "`n$siteUrl"
        $conn = Connect-KitSite -Url $siteUrl -ClientId $cfg.clientId

        foreach ($libGroup in ($siteGroup.Group | Group-Object Library)) {
            $existing = @{}
            Get-PnPListItem -List $libGroup.Name -PageSize 500 -Fields FileRef, File_x0020_Size, fsmSourcePath, Modified -Connection $conn |
                Where-Object { $_.FileSystemObjectType -eq 'File' } |
                ForEach-Object { $existing[$_['FileRef'].ToLowerInvariant()] = $_ }
            Write-Host "  $($libGroup.Name): $($libGroup.Count) files to check, $($existing.Count) already in the library"

            foreach ($p in $libGroup.Group) {
                try {
                    $there = $existing[$p.TargetPath.ToLowerInvariant()]
                    if ($there) {
                        $sameSource = $there['fsmSourcePath'] -eq $p.SourcePath
                        $sameSize = [long]$there['File_x0020_Size'] -eq $p.SizeBytes
                        if ($sameSource -and (Test-SameModified $there['Modified'] $p.Modified)) {
                            $p.Action = 'Exists'; continue
                        }
                        if (-not $there['fsmSourcePath'] -and ($sameSize -or (Test-OfficeFile $p.FileName))) {
                            # Uploaded by an earlier run that stopped before the metadata was set
                            if (-not $PSCmdlet.ShouldProcess($p.TargetPath, 'Set metadata')) { $p.Action = 'WhatIf Update'; $p.Detail.Add('would set metadata'); continue }
                            Set-FileMetadata $p $libGroup.Name $conn
                            $p.Action = 'Updated'; $p.Detail.Add('file was already uploaded, metadata set')
                            continue
                        }
                        if (-not $sameSource) {
                            $p.Action = 'Failed'; $p.Detail.Add("target already has a different file (Source Path '$($there['fsmSourcePath'])')"); continue
                        }
                        $p.Detail.Add('changed at the source, uploading again')
                    }

                    if (-not $PSCmdlet.ShouldProcess($p.TargetPath, 'Upload')) { $p.Action = "WhatIf $(if ($there) { 'Update' } else { 'Upload' })"; continue }

                    Add-PnPFile -Path $p.FullName -Folder $p.Folder -NewFileName $p.FileName -Connection $conn | Out-Null
                    Set-FileMetadata $p $libGroup.Name $conn
                    $p.Action = if ($there) { 'Updated' } else { 'Uploaded' }
                }
                catch {
                    $p.Action = 'Failed'
                    $p.Detail.Add($_.Exception.Message)
                }
                finally {
                    if ($p.Action -in 'Uploaded', 'Updated', 'Failed' -or $p.Action -like 'WhatIf*') {
                        $color = switch -Wildcard ($p.Action) { 'Failed' { 'Red' } 'WhatIf*' { 'Cyan' } default { 'Green' } }
                        Write-Host ("  {0,-14} {1}" -f $p.Action, $p.TargetPath.Substring($siteGroup.Name.Length + 1)) -ForegroundColor $color
                    }
                }
            }
        }
    }
}
finally {
    foreach ($p in $plan) {
        if ($p.Action -eq 'Upload') { $p.Action = 'NotRun'; $p.Detail.Add('run stopped before this file') }
        $log.Add([pscustomobject]@{
            Time         = (Get-Date).ToString('s')
            Department   = $p.Department
            Action       = $p.Action
            SourcePath   = $p.SourcePath
            TargetPath   = $p.TargetPath
            SizeBytes    = $p.SizeBytes
            Modified     = $p.Modified.ToString('s')
            DocumentType = $p.DocumentType
            RetainUntil  = if ($p.RetainUntil) { $p.RetainUntil.ToString('yyyy-MM-dd') } else { '' }
            Detail       = $p.Detail -join '; '
        })
    }
    foreach ($p in ($plan | Where-Object { $_.Action -eq 'Skipped' -or ($_.Detail | Where-Object { $_ -like '*renamed*' -or $_ -like '*saved as*' }) })) {
        Write-Host ("  {0,-14} {1}  ({2})" -f $p.Action, $p.SourcePath, ($p.Detail -join '; ')) -ForegroundColor Yellow
    }
    $file = Save-RunLog -Log $log -Folder $LogFolder -Prefix 'migration'
    Write-Host "`n$(($log | Group-Object Action | Sort-Object Name | ForEach-Object { "$($_.Name): $($_.Count)" }) -join '  ')"
    Write-Host "Log: $file"
}
