<#
.SYNOPSIS
    Generates a sample department file share (Finance, HR, Operations) to test the migration kit.

.DESCRIPTION
    Builds nested folders with a few hundred small files: Word, Excel, PDF, PNG, CSV and text.
    The Word, Excel, PDF and PNG files are small but valid, so they open in their apps.

    On purpose, the share also includes the problems a real share has:
      - old files (last modified 9 to 12 years ago)
      - two paths that are too long for SharePoint or for the OneDrive sync client
      - names with characters SharePoint blocks, leading or trailing spaces, and reserved names
      - Office temp files and system files
      - an empty file
      - two pairs of duplicate files in different folders

    All names and content are made up. People are referred to by role or employee ID.

    The same -Seed always gives the same folders, file names, dates and text content, so the share can be
    rebuilt at any time. Word, Excel and PNG files are compressed, and their bytes can differ slightly
    between PowerShell versions. Last-modified dates are set relative to -AsOf (today by default).

    Every file it writes (or would write, with -WhatIf) is logged to a CSV in -LogFolder.

.EXAMPLE
    ./scripts/New-SampleShare.ps1 -WhatIf

.EXAMPLE
    ./scripts/New-SampleShare.ps1 -Path ./sample-share
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string] $Path = (Join-Path (Split-Path $PSScriptRoot -Parent) 'sample-share'),
    [string] $LogFolder = (Join-Path (Split-Path $PSScriptRoot -Parent) 'output'),
    [int] $Seed = 2026,
    [datetime] $AsOf = (Get-Date).Date,
    # Write over a share that already has files in it. Files are rewritten with the same content.
    [switch] $Force
)

$ErrorActionPreference = 'Stop'
$rand = [System.Random]::new($Seed)
$utf8 = [System.Text.UTF8Encoding]::new($false)

# ---------- helpers ----------

function Get-Pick([object[]] $Items) { $Items[$rand.Next($Items.Count)] }

function Get-DateBetween([double] $FromYearsAgo, [double] $ToYearsAgo) {
    $from = $AsOf.AddDays(-[int]($FromYearsAgo * 365))
    $to = $AsOf.AddDays(-[int]($ToYearsAgo * 365))
    $span = ($to - $from).TotalMinutes
    $from.AddMinutes([int]($rand.NextDouble() * $span))
}

function New-ZipBytes([hashtable] $Entries) {
    $ms = [System.IO.MemoryStream]::new()
    $zip = [System.IO.Compression.ZipArchive]::new($ms, [System.IO.Compression.ZipArchiveMode]::Create, $true)
    foreach ($name in ($Entries.Keys | Sort-Object)) {
        $entry = $zip.CreateEntry($name)
        $entry.LastWriteTime = [datetimeoffset]::new(2020, 1, 1, 0, 0, 0, [timespan]::Zero)
        $s = $entry.Open()
        $b = $utf8.GetBytes($Entries[$name])
        $s.Write($b, 0, $b.Length)
        $s.Dispose()
    }
    $zip.Dispose()
    $ms.ToArray()
}

function ConvertTo-XmlText([string] $Text) { [System.Security.SecurityElement]::Escape($Text) }

function New-DocxBytes([string] $Title, [string[]] $Paragraphs) {
    $body = "<w:p><w:pPr><w:pStyle w:val=`"Title`"/></w:pPr><w:r><w:t>$(ConvertTo-XmlText $Title)</w:t></w:r></w:p>"
    foreach ($p in $Paragraphs) { $body += "<w:p><w:r><w:t xml:space=`"preserve`">$(ConvertTo-XmlText $p)</w:t></w:r></w:p>" }
    New-ZipBytes @{
        '[Content_Types].xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
        '_rels/.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
        'word/document.xml' = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><w:document xmlns:w=`"http://schemas.openxmlformats.org/wordprocessingml/2006/main`"><w:body>$body</w:body></w:document>"
    }
}

function New-XlsxBytes([string[]] $Header, [object[][]] $Rows) {
    $cols = 'ABCDEFGHIJ'
    $all = @(, $Header) + $Rows
    $sheetRows = ''
    for ($r = 0; $r -lt $all.Count; $r++) {
        $cells = ''
        for ($c = 0; $c -lt $all[$r].Count; $c++) {
            $ref = "$($cols[$c])$($r + 1)"
            $v = $all[$r][$c]
            if ($v -is [int] -or $v -is [double] -or $v -is [decimal]) { $cells += "<c r=`"$ref`"><v>$v</v></c>" }
            else { $cells += "<c r=`"$ref`" t=`"inlineStr`"><is><t>$(ConvertTo-XmlText ([string]$v))</t></is></c>" }
        }
        $sheetRows += "<row r=`"$($r + 1)`">$cells</row>"
    }
    New-ZipBytes @{
        '[Content_Types].xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
        '_rels/.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
        'xl/workbook.xml' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
        'xl/_rels/workbook.xml.rels' = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
        'xl/worksheets/sheet1.xml' = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><worksheet xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`"><sheetData>$sheetRows</sheetData></worksheet>"
    }
}

function New-PdfBytes([string[]] $Lines) {
    $text = 'BT /F1 11 Tf 50 780 Td 14 TL'
    foreach ($l in $Lines) {
        $safe = ($l -replace '[^\x20-\x7E]', '?') -replace '([\\()])', '\$1'
        $text += " ($safe) Tj T*"
    }
    $text += ' ET'
    $objects = @(
        '<< /Type /Catalog /Pages 2 0 R >>'
        '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'
        '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>'
        "<< /Length $($text.Length) >>`nstream`n$text`nendstream"
        '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'
    )
    $sb = [System.Text.StringBuilder]::new("%PDF-1.4`n")
    $offsets = @()
    for ($i = 0; $i -lt $objects.Count; $i++) {
        $offsets += $sb.Length
        [void]$sb.Append("$($i + 1) 0 obj`n$($objects[$i])`nendobj`n")
    }
    $xref = $sb.Length
    [void]$sb.Append("xref`n0 $($objects.Count + 1)`n0000000000 65535 f `n")
    foreach ($o in $offsets) { [void]$sb.Append(("{0:D10} 00000 n `n" -f $o)) }
    [void]$sb.Append("trailer`n<< /Size $($objects.Count + 1) /Root 1 0 R >>`nstartxref`n$xref`n%%EOF`n")
    [System.Text.Encoding]::ASCII.GetBytes($sb.ToString())
}

$crcTable = [uint32[]]::new(256)
for ($n = 0; $n -lt 256; $n++) {
    $c = [uint32]$n
    for ($k = 0; $k -lt 8; $k++) { if ($c -band 1) { $c = ([uint32]3988292384 -bxor ($c -shr 1)) } else { $c = $c -shr 1 } }
    $crcTable[$n] = $c
}
function Get-Crc32([byte[]] $Bytes) {
    $c = [uint32]::MaxValue
    foreach ($b in $Bytes) { $c = [uint32]($crcTable[($c -bxor $b) -band 0xFF] -bxor ($c -shr 8)) }
    [uint32]($c -bxor [uint32]::MaxValue)
}
function New-PngChunk([string] $Type, [byte[]] $Data) {
    $typeBytes = [System.Text.Encoding]::ASCII.GetBytes($Type)
    $len = [byte[]][System.BitConverter]::GetBytes([uint32]$Data.Length); [array]::Reverse($len)
    $crc = [byte[]][System.BitConverter]::GetBytes((Get-Crc32 ($typeBytes + $Data))); [array]::Reverse($crc)
    $len + $typeBytes + $Data + $crc
}
function New-PngBytes([string] $Note, [int] $Width, [int] $Height, [byte[]] $Rgb) {
    $ihdr = [System.IO.MemoryStream]::new()
    foreach ($v in @($Width, $Height)) { $b = [System.BitConverter]::GetBytes([uint32]$v); [array]::Reverse($b); $ihdr.Write($b, 0, 4) }
    $ihdr.Write([byte[]](8, 2, 0, 0, 0), 0, 5)
    $raw = [System.IO.MemoryStream]::new()
    for ($y = 0; $y -lt $Height; $y++) {
        $raw.WriteByte(0)
        for ($x = 0; $x -lt $Width; $x++) {
            $shade = [byte](($x * 255) / [math]::Max(1, $Width - 1))
            $raw.WriteByte([byte](($Rgb[0] + $shade) / 2)); $raw.WriteByte($Rgb[1]); $raw.WriteByte([byte](($Rgb[2] + 255 - $shade) / 2))
        }
    }
    $z = [System.IO.MemoryStream]::new()
    $zs = [System.IO.Compression.ZLibStream]::new($z, [System.IO.Compression.CompressionLevel]::Optimal)
    $rawBytes = $raw.ToArray(); $zs.Write($rawBytes, 0, $rawBytes.Length); $zs.Dispose()
    $sig = [byte[]](137, 80, 78, 71, 13, 10, 26, 10)
    $sig + (New-PngChunk 'IHDR' $ihdr.ToArray()) + (New-PngChunk 'tEXt' ([System.Text.Encoding]::ASCII.GetBytes("Comment`0$Note"))) + (New-PngChunk 'IDAT' $z.ToArray()) + (New-PngChunk 'IEND' ([byte[]]@()))
}

# ---------- what to create ----------

$items = [System.Collections.Generic.List[object]]::new()
function Add-File([string] $RelPath, [string] $Kind, [datetime] $Modified, [string] $Note = '', [string] $Seed = '') {
    $items.Add([pscustomobject]@{ RelPath = $RelPath; Kind = $Kind; Modified = $Modified; Note = $Note; Seed = ($(if ($Seed) { $Seed } else { $RelPath })) })
}
function Get-Kind([string] $Name) {
    switch -Regex ([System.IO.Path]::GetExtension($Name).ToLowerInvariant()) {
        '\.docx' { 'docx' } '\.xlsx' { 'xlsx' } '\.pdf' { 'pdf' } '\.png' { 'png' } '\.csv' { 'csv' } default { 'txt' }
    }
}
function Add-Auto([string] $RelPath, [datetime] $Modified, [string] $Note = '') { Add-File $RelPath (Get-Kind $RelPath) $Modified $Note }

$months = 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'
$y0 = $AsOf.Year

# Finance
foreach ($fy in ($y0 - 3)..($y0 + 1)) {
    $age = [math]::Max(0.05, $y0 - $fy + 0.5)
    foreach ($team in 'Marketing', 'Sales', 'Operations', 'IT', 'HR', 'Facilities') {
        Add-Auto "Finance/Budgets/FY$fy/Budget FY$fy - $team.xlsx" (Get-DateBetween ($age + 0.4) ([math]::Max(0.01, $age - 0.4)))
    }
    Add-Auto "Finance/Budgets/FY$fy/Budget assumptions FY$fy.docx" (Get-DateBetween ($age + 0.4) ([math]::Max(0.01, $age - 0.4)))
    foreach ($q in 1..4) { Add-Auto "Finance/Budgets/FY$fy/Forecast Q$q FY$fy.xlsx" (Get-DateBetween ($age + 0.3) ([math]::Max(0.01, $age - 0.3))) }
}
$inv = 1000
foreach ($yr in ($y0 - 3)..$y0) {
    foreach ($q in 1..4) {
        $age = $y0 - $yr + (4 - $q) * 0.25
        if ($age -lt 0.05) { $age = 0.05 }
        foreach ($i in 1..3) { $inv++; Add-Auto "Finance/Invoices/$yr/Q$q/INV-$yr-$inv.pdf" (Get-DateBetween ($age + 0.2) ([math]::Max(0.01, $age - 0.05))) }
    }
}
foreach ($yr in ($y0 - 1)..$y0) {
    foreach ($m in 0..11) {
        $age = ($y0 - $yr) + (11 - $m) / 12
        Add-Auto "Finance/Reports/Monthly/Monthly close $($months[$m]) $yr.xlsx" (Get-DateBetween ($age + 0.05) ([math]::Max(0.01, $age - 0.05)))
    }
    foreach ($q in 1..4) { Add-Auto "Finance/Reports/Board/Board pack Q$q $yr.pdf" (Get-DateBetween ($y0 - $yr + 1) ($y0 - $yr + 0.05)) }
}
foreach ($yr in 2014, 2015, 2016) {
    foreach ($n in 'Audit findings', 'Sample selection', 'Management letter', 'Fixed asset register') {
        Add-Auto "Finance/Audit/$yr/$n $yr.$(if ($n -like '*register' -or $n -like 'Sample*') { 'xlsx' } else { 'docx' })" (Get-DateBetween ($y0 - $yr + 0.2) ($y0 - $yr - 0.1)) 'old file'
    }
}
foreach ($v in 'Northwind Supplies', 'Contoso Paper', 'Fabrikam Logistics', 'Tailspin Office', 'Adventure Works Print') {
    Add-Auto "Finance/Vendors/$v/Vendor agreement.pdf" (Get-DateBetween 4 1)
    Add-Auto "Finance/Vendors/$v/Rate card.xlsx" (Get-DateBetween 2 0.2)
    Add-Auto "Finance/Vendors/$v/Account contacts.csv" (Get-DateBetween 2 0.2)
}

# HR
foreach ($n in 'Leave policy', 'Remote work policy', 'Code of conduct', 'Travel policy', 'Equipment use policy', 'Grievance procedure') {
    Add-Auto "HR/Policies/$n.$(Get-Pick @('pdf','docx'))" (Get-DateBetween 3 0.3)
}
$roles = 'Analyst', 'Coordinator', 'Technician', 'Team Lead', 'Specialist', 'Administrator', 'Planner', 'Buyer'
foreach ($r in $roles) {
    Add-Auto "HR/Onboarding/Checklists/New hire checklist - $r.docx" (Get-DateBetween 3 0.2)
    Add-Auto "HR/Recruiting/Job Descriptions/$r job description.docx" (Get-DateBetween 4 0.3)
    Add-Auto "HR/Recruiting/Interview Guides/$r interview guide.docx" (Get-DateBetween 4 0.3)
}
foreach ($w in 1..4) { Add-Auto "HR/Onboarding/Orientation/Orientation week $w.pdf" (Get-DateBetween 2 0.5) }
$courses = 'Safety basics', 'Data privacy', 'Customer service', 'Systems access', 'Manual handling'
foreach ($c in $courses) {
    foreach ($m in 1..3) { Add-Auto "HR/Training/Materials/$c - module $m.pdf" (Get-DateBetween 3 0.5) }
    foreach ($k in 1..3) {
        $mi = $rand.Next(12); $yr = $y0 - $rand.Next(2)
        Add-Auto "HR/Training/Attendance/Attendance $c $($months[$mi]) $yr $k.csv" (Get-DateBetween 1.8 0.05)
    }
}
foreach ($t in 'Offer letter template', 'Performance review template', 'Exit checklist template', 'Reference check template', 'Probation review template') {
    Add-Auto "HR/Templates/$t.docx" (Get-DateBetween 5 1)
}
foreach ($yr in 2014, 2015, 2016) {
    foreach ($n in 'Employee handbook', 'Benefits summary', 'Org chart', 'Holiday calendar') {
        Add-Auto "HR/Archive/$yr/$n $yr.$(if ($n -eq 'Org chart') { 'png' } else { 'pdf' })" (Get-DateBetween ($y0 - $yr + 0.3) ($y0 - $yr - 0.1)) 'old file'
    }
}

# Operations
$sops = 'Receiving', 'Shipping', 'Cycle count', 'Returns', 'Equipment check', 'Key control', 'Visitor sign-in', 'Waste disposal', 'Forklift charging', 'Spill response', 'Pallet storage', 'Dock scheduling'
$i = 100
foreach ($s in $sops) { $i++; Add-Auto "Operations/Procedures/SOPs/SOP-$i $s.docx" (Get-DateBetween 4 0.2) }
foreach ($s in $sops[0..5]) { Add-Auto "Operations/Procedures/Checklists/$s checklist.pdf" (Get-DateBetween 3 0.2) }
foreach ($b in 'Building A', 'Building B', 'Warehouse') {
    Add-Auto "Operations/Facilities/$b/Floor plan.png" (Get-DateBetween 5 2)
    foreach ($yr in ($y0 - 2)..$y0) {
        Add-Auto "Operations/Facilities/$b/Maintenance log $yr.xlsx" (Get-DateBetween ($y0 - $yr + 0.1) ([math]::Max(0.01, $y0 - $yr - 0.8)))
        Add-Auto "Operations/Facilities/$b/Work orders $yr.csv" (Get-DateBetween ($y0 - $yr + 0.1) ([math]::Max(0.01, $y0 - $yr - 0.8)))
    }
}
foreach ($m in 0..11) { Add-Auto "Operations/Inventory/Counts/Inventory count $($months[$m]) $y0.xlsx" (Get-DateBetween ((11 - $m) / 12 + 0.06) ([math]::Max(0.01, (11 - $m) / 12))) }
foreach ($wk in 1..10) { Add-Auto "Operations/Inventory/Stock levels/Stock levels week $wk.csv" (Get-DateBetween 0.5 0.02) }
foreach ($p in 'Dock Upgrade', 'Lighting Retrofit', 'Warehouse Expansion', 'Racking Replacement') {
    Add-Auto "Operations/Projects/$p/Project charter.docx" (Get-DateBetween 2 1)
    Add-Auto "Operations/Projects/$p/Budget tracker.xlsx" (Get-DateBetween 1 0.05)
    foreach ($n in 1..4) { Add-Auto "Operations/Projects/$p/Status Reports/Status report $n.docx" (Get-DateBetween (1 - $n * 0.2) (0.95 - $n * 0.2)) }
    foreach ($n in 1..3) { Add-Auto "Operations/Projects/$p/Site Photos/Site photo $n.png" (Get-DateBetween 1 0.1) }
}
foreach ($yr in ($y0 - 2)..$y0) { Add-Auto "Operations/Safety/Incident log $yr.xlsx" (Get-DateBetween ($y0 - $yr + 0.1) ([math]::Max(0.01, $y0 - $yr - 0.8))) }
foreach ($m in 0..11) { Add-Auto "Operations/Safety/Inspections/Safety inspection $($months[$m]) $y0.pdf" (Get-DateBetween ((11 - $m) / 12 + 0.05) ([math]::Max(0.01, (11 - $m) / 12))) }

# ---------- edge cases ----------

# Characters SharePoint blocks: " * : < > ? / \ |  (slash and backslash can't be in a file name on a Mac)
Add-Auto 'Finance/Reports/Monthly/Q3 close: draft.xlsx' (Get-DateBetween 0.3 0.2) 'blocked character :'
Add-Auto 'Finance/Budgets/FY2026/Budget v2 <final>.xlsx' (Get-DateBetween 0.8 0.6) 'blocked characters < >'
Add-Auto 'Finance/Vendors/Vendor list *old*.csv' (Get-DateBetween 3 2) 'blocked character *'
Add-Auto 'HR/Policies/Leave policy "approved" copy.docx' (Get-DateBetween 1 0.5) 'blocked character "'
Add-Auto 'HR/Templates/Which template to use?.txt' (Get-DateBetween 1 0.5) 'blocked character ?'
Add-Auto 'Operations/Procedures/SOPs/Receiving|Shipping overview.docx' (Get-DateBetween 2 1) 'blocked character |'

# Leading and trailing spaces
Add-Auto 'Operations/Safety/ Incident notes.txt' (Get-DateBetween 0.5 0.1) 'leading space'
Add-Auto 'HR/Archive/Old scans /Scan 001.pdf' (Get-DateBetween 10 9) 'folder name ends with a space'
Add-Auto 'HR/Archive/Old scans /Scan 002.pdf' (Get-DateBetween 10 9) 'folder name ends with a space'

# Reserved names
Add-Auto 'Operations/Inventory/AUX.csv' (Get-DateBetween 1 0.5) 'reserved name'
Add-Auto 'Operations/Projects/Dock Upgrade/_vti_history/notes.txt' (Get-DateBetween 1 0.5) 'reserved _vti_'
Add-Auto 'Finance/Invoices/.lock' (Get-DateBetween 0.1 0.01) 'reserved name'

# Temp and system files
Add-Auto ('Finance/Budgets/FY' + ($y0 + 1) + '/~$Budget FY' + ($y0 + 1) + ' - IT.xlsx') (Get-DateBetween 0.1 0.01) 'Office temp file'
Add-Auto 'HR/Training/Materials/Thumbs.db' (Get-DateBetween 2 1) 'system file'
Add-Auto 'Operations/Facilities/Building B/desktop.ini' (Get-DateBetween 3 2) 'system file'

# Empty file
Add-File 'Operations/Inventory/Empty export.csv' 'empty' (Get-DateBetween 0.2 0.1) 'empty file'

# Duplicates: same content in two places
Add-File 'HR/Policies/Expense policy.pdf' 'pdf' (Get-DateBetween 1.5 1.4) 'duplicate' 'expense-policy'
Add-File 'Finance/Reports/Reference/Expense policy.pdf' 'pdf' (Get-DateBetween 1.2 1.1) 'duplicate' 'expense-policy'
Add-File 'Operations/Facilities/Building A/Evacuation map.png' 'png' (Get-DateBetween 2 1.9) 'duplicate' 'evacuation-map'
Add-File 'Operations/Safety/Evacuation map - Building A.png' 'png' (Get-DateBetween 1 0.9) 'duplicate' 'evacuation-map'

# Long paths. SharePoint allows 400 characters for the decoded path, including the site and library.
Add-Auto ('Operations/Projects/Warehouse Expansion/Design and Engineering/' +
    'Structural Engineering Review Package for the North Mezzanine Extension and Loading Dock Canopy/' +
    'Consultant Responses and Revised Calculations Following the Second Round of Comments/' +
    'Final Issued for Construction Drawings and Specifications Including All Addenda/' +
    'Mezzanine Steel Connection Details and Load Calculations Revision C.pdf') (Get-DateBetween 0.6 0.4) 'long path'
Add-Auto ('HR/Training/Materials/Leadership Development Program for First Time Supervisors/' +
    'Cohort Three Session Recordings Transcripts and Facilitator Notes/' +
    'Module Four Coaching Conversations and Giving Feedback Facilitator Guide.docx') (Get-DateBetween 0.6 0.4) 'long path for sync'

# ---------- write ----------

if ((Test-Path -LiteralPath $Path) -and (Get-ChildItem -LiteralPath $Path -Force | Select-Object -First 1) -and -not $Force -and -not $WhatIfPreference) {
    throw "$Path already has files in it. Use -Force to write over it, or pick a different -Path."
}

$log = [System.Collections.Generic.List[object]]::new()
$colors = @([byte[]](40, 90, 160), [byte[]](30, 140, 90), [byte[]](180, 100, 40), [byte[]](120, 60, 150))

foreach ($item in $items) {
    $full = [System.IO.Path]::Combine($Path, $item.RelPath)
    $exists = [System.IO.File]::Exists($full)
    $action = if ($exists) { 'Overwrite' } else { 'Create' }

    # Content is built from a per-file random generator, so it's the same on every run.
    $hash = [System.Security.Cryptography.SHA256]::HashData($utf8.GetBytes("$Seed|$($item.Seed)"))
    $r = [System.Random]::new([System.BitConverter]::ToInt32($hash, 0))
    $name = [System.IO.Path]::GetFileNameWithoutExtension($item.RelPath).Trim()
    $words = 'review', 'update', 'approved', 'draft', 'summary', 'pending', 'complete', 'scheduled', 'revised', 'final'

    $bytes = switch ($item.Kind) {
        'docx' {
            $paras = foreach ($n in 1..($r.Next(3, 25))) { "Section $n. This $($words[$r.Next($words.Count)]) covers $name. Reference $($r.Next(1000, 9999))." }
            New-DocxBytes $name $paras
        }
        'xlsx' {
            $rows = foreach ($n in 1..($r.Next(5, 120))) { , @("Line $n", "Cost centre $($r.Next(100, 999))", [int]$r.Next(100, 50000), $words[$r.Next($words.Count)]) }
            New-XlsxBytes @('Item', 'Cost centre', 'Amount', 'Status') $rows
        }
        'pdf' {
            $lines = @($name) + @(foreach ($n in 1..($r.Next(5, 45))) { "Line $n - $($words[$r.Next($words.Count)]) - ref $($r.Next(1000, 9999))" })
            New-PdfBytes $lines
        }
        'png' { New-PngBytes $item.Seed ($r.Next(40, 200)) ($r.Next(30, 150)) $colors[$r.Next($colors.Count)] }
        'csv' {
            $lines = @('Id,Date,Value,Status') + @(foreach ($n in 1..($r.Next(10, 400))) { "E$($r.Next(1000, 9999)),$($AsOf.AddDays(-$r.Next(1, 700)).ToString('yyyy-MM-dd')),$($r.Next(1, 5000)),$($words[$r.Next($words.Count)])" })
            $utf8.GetBytes(($lines -join "`n") + "`n")
        }
        'empty' { }
        default {
            $lines = foreach ($n in 1..($r.Next(3, 60))) { "$name note $n. Status: $($words[$r.Next($words.Count)])." }
            $utf8.GetBytes(($lines -join "`n") + "`n")
        }
    }

    $bytes = [byte[]]@($bytes)

    if ($PSCmdlet.ShouldProcess($item.RelPath, "$action file")) {
        [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($full)) | Out-Null
        [System.IO.File]::WriteAllBytes($full, [byte[]]$bytes)
        [System.IO.File]::SetLastWriteTime($full, $item.Modified)
    } else {
        $action = "WhatIf $action"
    }

    $log.Add([pscustomobject]@{
        Time         = (Get-Date).ToString('s')
        Action       = $action
        RelativePath = $item.RelPath
        SizeBytes    = $bytes.Length
        Modified     = $item.Modified.ToString('s')
        Note         = $item.Note
    })
}

[System.IO.Directory]::CreateDirectory($LogFolder) | Out-Null
$logFile = Join-Path $LogFolder ("sample-share-{0:yyyyMMdd-HHmmss}.csv" -f (Get-Date))
# The log is written with -WhatIf too, so a dry run leaves a record of what would be created.
$log | Export-Csv -LiteralPath $logFile -Encoding utf8 -WhatIf:$false

$done = @($log | Where-Object Action -notlike 'WhatIf*').Count
Write-Host ("{0} files {1} in {2}" -f $log.Count, $(if ($done) { 'written' } else { 'planned (WhatIf)' }), $Path)
Write-Host "Log: $logFile"
