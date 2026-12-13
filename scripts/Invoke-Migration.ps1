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

$rows = Import-KitMapping -Path $MappingPath -Config $cfg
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
            # Read the date back with Get-PnPListItem, the same call the existing-file check uses.
            # Get-PnPFile -AsListItem returns Modified without a time zone, which can't be compared reliably.
            $check = Get-PnPListItem -List $Library -Id $item.Id -Fields Modified -Connection $Connection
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

# ---------- plan every file ----------

$plan = Get-MigrationPlan -SharePath $SharePath -Rows $rows -Department $Department -StaleYears $StaleYears -ReviewAfterYears $ReviewAfterYears -MaxPathLength $MaxPathLength -AsOf $AsOf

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
