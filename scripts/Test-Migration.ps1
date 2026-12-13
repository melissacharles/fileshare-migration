<#
.SYNOPSIS
    Checks a migration: compares the share with what's in SharePoint, library by library, and writes a validation report.

.DESCRIPTION
    Read only. Works out what should have migrated from the same mapping and rules as Invoke-Migration.ps1,
    then reads every file in each department library and compares:

      Count       every file that should have migrated is in its library, and nothing else is there
      Size        non-Office files are the same size as the source
      Modified    Modified in SharePoint matches the source's last-modified date
      Metadata    Department, Document Type and Source Path are set, and match the mapping

    Office files (Word, Excel, PowerPoint) are counted but their size isn't compared: SharePoint writes
    column values into them when it stores them, so their size always differs from the source. Their
    size difference is reported for information.

    A library passes when nothing is missing or unexpected and every size, date and metadata check passes.

    Writes to -OutputFolder:
      validation-<time>.csv   one row per file with a problem, plus every file that was skipped on purpose
      validation-<time>.md    the report: a table per library, then skipped files, renames and problems

.EXAMPLE
    ./scripts/Test-Migration.ps1

.EXAMPLE
    ./scripts/Test-Migration.ps1 -Department Finance
#>
[CmdletBinding()]
param(
    [string] $SharePath = (Join-Path (Split-Path $PSScriptRoot -Parent) 'sample-share'),
    [string] $MappingPath = (Join-Path (Split-Path $PSScriptRoot -Parent) 'config/mapping.csv'),
    [string] $ConfigPath = (Join-Path (Split-Path $PSScriptRoot -Parent) 'config/sites.json'),
    [string] $OutputFolder = (Join-Path (Split-Path $PSScriptRoot -Parent) 'output'),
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
$departments = @($cfg.departments | Where-Object { -not $Department -or $Department -contains $_.name })
if ($Department -and $departments.Count -ne $Department.Count) { throw "Unknown department in -Department. Known: $(($cfg.departments.name) -join ', ')" }

$plan = Get-MigrationPlan -SharePath $SharePath -Rows $rows -Department $departments.name -StaleYears $StaleYears -ReviewAfterYears $ReviewAfterYears -MaxPathLength $MaxPathLength -AsOf $AsOf
$expected = @{}
foreach ($p in ($plan | Where-Object Action -eq 'Upload')) { $expected[$p.TargetPath.ToLowerInvariant()] = $p }

Assert-PnPModule

$results = [System.Collections.Generic.List[object]]::new()
$problems = [System.Collections.Generic.List[object]]::new()
function Add-Problem($Dept, $Library, $Check, $SourcePath, $TargetPath, $Detail) {
    $problems.Add([pscustomobject]@{ Department = $Dept; Library = $Library; Check = $Check; SourcePath = $SourcePath; TargetPath = $TargetPath; Detail = $Detail })
}

foreach ($d in $departments) {
    $siteUrl = $cfg.tenantUrl + $d.url
    Write-Host "`n$siteUrl"
    $conn = Connect-KitSite -Url $siteUrl -ClientId $cfg.clientId

    foreach ($lib in $d.libraries) {
        $want = @($plan | Where-Object { $_.Action -eq 'Upload' -and $_.Site -eq $d.url -and $_.Library -eq $lib.title })
        $items = @(Get-PnPListItem -List $lib.title -PageSize 500 -Fields FileRef, FileLeafRef, File_x0020_Size, Modified, fsmSourcePath, fsmDepartment, fsmDocumentType -Connection $conn |
            Where-Object { $_.FileSystemObjectType -eq 'File' })
        $found = @{}
        foreach ($i in $items) { $found[$i['FileRef'].ToLowerInvariant()] = $i }

        $r = [ordered]@{
            Department = $d.name; Library = $lib.title
            SourceFiles = $want.Count; TargetFiles = $items.Count
            SourceBytes = [long](($want | Measure-Object SizeBytes -Sum).Sum); TargetBytes = [long](($items | ForEach-Object { [long]$_['File_x0020_Size'] } | Measure-Object -Sum).Sum)
            Missing = 0; Unexpected = 0; SizeMismatch = 0; ModifiedMismatch = 0; MetadataMismatch = 0; OfficeSizeDiffBytes = [long]0
            Result = ''
        }

        foreach ($p in $want) {
            $i = $found[$p.TargetPath.ToLowerInvariant()]
            if (-not $i) { $r.Missing++; Add-Problem $d.name $lib.title 'Missing' $p.SourcePath $p.TargetPath 'not in the library'; continue }
            $size = [long]$i['File_x0020_Size']
            if (Test-OfficeFile $p.FileName) {
                $r.OfficeSizeDiffBytes += $size - $p.SizeBytes
            } elseif ($size -ne $p.SizeBytes) {
                $r.SizeMismatch++; Add-Problem $d.name $lib.title 'Size' $p.SourcePath $p.TargetPath "source $($p.SizeBytes) bytes, SharePoint $size bytes"
            }
            if (-not (Test-SameModified $i['Modified'] $p.Modified)) {
                $r.ModifiedMismatch++; Add-Problem $d.name $lib.title 'Modified' $p.SourcePath $p.TargetPath "source $($p.Modified.ToString('s')), SharePoint $(([datetime]$i['Modified']).ToLocalTime().ToString('s'))"
            }
            $bad = @()
            if ($i['fsmSourcePath'] -ne $p.SourcePath) { $bad += "Source Path '$($i['fsmSourcePath'])'" }
            if ($i['fsmDepartment'] -ne $p.Department) { $bad += "Department '$($i['fsmDepartment'])'" }
            if ($p.DocumentType -and $i['fsmDocumentType'] -ne $p.DocumentType) { $bad += "Document Type '$($i['fsmDocumentType'])' (mapping says $($p.DocumentType))" }
            if ($bad) { $r.MetadataMismatch++; Add-Problem $d.name $lib.title 'Metadata' $p.SourcePath $p.TargetPath ($bad -join '; ') }
        }
        $wantKeys = @{}
        foreach ($p in $want) { $wantKeys[$p.TargetPath.ToLowerInvariant()] = $true }
        foreach ($i in $items) {
            if (-not $wantKeys.ContainsKey($i['FileRef'].ToLowerInvariant())) {
                $r.Unexpected++; Add-Problem $d.name $lib.title 'Unexpected' $i['fsmSourcePath'] $i['FileRef'] 'in the library but not expected from the share'
            }
        }
        $r.Result = if ($r.Missing + $r.Unexpected + $r.SizeMismatch + $r.ModifiedMismatch + $r.MetadataMismatch -eq 0) { 'Pass' } else { 'Fail' }
        $results.Add([pscustomobject]$r)
        Write-Host ("  {0,-12} {1,4} source {2,4} SharePoint  {3}" -f $lib.title, $r.SourceFiles, $r.TargetFiles, $r.Result) -ForegroundColor $(if ($r.Result -eq 'Pass') { 'Green' } else { 'Red' })
    }
}

# ---------- output ----------

foreach ($p in ($plan | Where-Object Action -eq 'Skipped')) {
    Add-Problem $p.Department $p.Library 'Skipped' $p.SourcePath $p.TargetPath ($p.Detail -join '; ')
}

[System.IO.Directory]::CreateDirectory($OutputFolder) | Out-Null
$stamp = '{0:yyyyMMdd-HHmmss}' -f (Get-Date)
$csvFile = Join-Path $OutputFolder "validation-$stamp.csv"
$mdFile = Join-Path $OutputFolder "validation-$stamp.md"
$problems | Export-Csv -LiteralPath $csvFile -Encoding utf8

function Format-Size([double] $Bytes) {
    if ([math]::Abs($Bytes) -ge 1MB) { '{0:N1} MB' -f ($Bytes / 1MB) } elseif ([math]::Abs($Bytes) -ge 1KB) { '{0:N0} KB' -f ($Bytes / 1KB) } else { "$Bytes B" }
}
function Format-Code([string] $Text) { '`' + $Text.Replace('|', '\|') + '`' }

$allPass = -not ($results | Where-Object Result -eq 'Fail')
$skipped = @($plan | Where-Object Action -eq 'Skipped')
$renamed = @($plan | Where-Object { $_.Action -eq 'Upload' -and ($_.Detail | Where-Object { $_ -like '*renamed*' -or $_ -like '*saved as*' }) })

$md = [System.Collections.Generic.List[string]]::new()
$md.Add('# Migration validation')
$md.Add('')
$md.Add("Checked $($AsOf.ToString('yyyy-MM-dd HH:mm')) against ``$($cfg.tenantUrl)``. Result: **$(if ($allPass) { 'Pass' } else { 'Fail' })**")
$md.Add('')
$md.Add('| | Files |')
$md.Add('|---|---|')
$md.Add("| On the share | $($plan.Count) |")
$md.Add("| Expected in SharePoint | $(@($plan | Where-Object Action -eq 'Upload').Count) |")
$md.Add("| In SharePoint | $(($results | Measure-Object TargetFiles -Sum).Sum) |")
$md.Add("| Skipped on purpose | $($skipped.Count) |")
$md.Add("| Renamed | $($renamed.Count) |")
$md.Add('')
$md.Add('## By library')
$md.Add('')
$md.Add('| Department | Library | Source files | SharePoint files | Missing | Unexpected | Size | Modified | Metadata | Source size | SharePoint size | Result |')
$md.Add('|---|---|---|---|---|---|---|---|---|---|---|---|')
foreach ($r in $results) {
    $md.Add("| $($r.Department) | $($r.Library) | $($r.SourceFiles) | $($r.TargetFiles) | $($r.Missing) | $($r.Unexpected) | $($r.SizeMismatch) | $($r.ModifiedMismatch) | $($r.MetadataMismatch) | $(Format-Size $r.SourceBytes) | $(Format-Size $r.TargetBytes) | $($r.Result) |")
}
$md.Add('')
$md.Add('Size, Modified and Metadata are counts of files that failed that check. Sizes are compared for non-Office files only. SharePoint writes column values into Word, Excel and PowerPoint files when it stores them, which made them ' + (Format-Size (($results | Measure-Object OfficeSizeDiffBytes -Sum).Sum)) + ' larger in total. That difference is expected and isn''t counted as a failure.')
$md.Add('')

$md.Add('## Skipped on purpose')
$md.Add('')
if ($skipped) {
    $md.Add('| Reason | Path |')
    $md.Add('|---|---|')
    foreach ($p in $skipped) { $md.Add("| $($p.Detail -join '; ') | $(Format-Code $p.SourcePath) |") }
} else { $md.Add('None.') }
$md.Add('')

$md.Add('## Renamed')
$md.Add('')
if ($renamed) {
    $md.Add('| Source | SharePoint |')
    $md.Add('|---|---|')
    foreach ($p in $renamed) { $md.Add("| $(Format-Code $p.SourcePath) | $(Format-Code $p.TargetPath) |") }
} else { $md.Add('None.') }
$md.Add('')

$md.Add('## Problems')
$md.Add('')
$real = @($problems | Where-Object Check -ne 'Skipped')
if ($real) {
    $md.Add('| Check | Library | Path | Detail |')
    $md.Add('|---|---|---|---|')
    foreach ($x in $real) { $md.Add("| $($x.Check) | $($x.Department)/$($x.Library) | $(Format-Code $(if ($x.SourcePath) { $x.SourcePath } else { $x.TargetPath })) | $($x.Detail) |") }
} else { $md.Add('None.') }

$md | Set-Content -LiteralPath $mdFile -Encoding utf8

Write-Host "`nResult: $(if ($allPass) { 'Pass' } else { 'Fail' })  ($(@($real).Count) problems, $($skipped.Count) skipped on purpose)"
Write-Host "Report: $mdFile"
Write-Host "CSV:    $csvFile"
