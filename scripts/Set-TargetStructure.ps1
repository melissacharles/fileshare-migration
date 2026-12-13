<#
.SYNOPSIS
    Builds the SharePoint target structure from config/sites.json: hub site, department sites, site columns,
    content type and libraries.

.DESCRIPTION
    Safe to rerun. Each step checks what's already there and only creates or changes what's missing:

      1. Creates the hub site (communication site) and each department site (team site without a
         Microsoft 365 group) if they don't exist.
      2. Registers the hub and joins each department site to it.
      3. Adds a hub navigation link for each department.
      4. On each department site: creates the site columns, the content type with those columns,
         and the libraries. Each library gets the content type as its default and shows the
         Department, Document Type and Retain Until columns in its default view.

    Choice columns are kept in step with the config: a choice added to sites.json is added to the
    column on the next run. Choices are never removed.

    The column IDs and the content type ID are fixed in the config, so they're the same on every site.

    Supports -WhatIf. Under -WhatIf the script still signs in and reads, so it can say what exists,
    but changes nothing. Every step is logged to output/structure-<time>.csv.

    Needs PnP.PowerShell 3.x and the SharePoint admin role (to create sites and register the hub).
    Sign-in is interactive.

.EXAMPLE
    ./scripts/Set-TargetStructure.ps1 -WhatIf

.EXAMPLE
    ./scripts/Set-TargetStructure.ps1 -Department Finance
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string] $ConfigPath = (Join-Path (Split-Path $PSScriptRoot -Parent) 'config/sites.json'),
    [string] $LogFolder = (Join-Path (Split-Path $PSScriptRoot -Parent) 'output'),
    # Only build these departments (names from sites.json). The hub is always checked.
    [string[]] $Department
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'common/Common.ps1')

$cfg = Get-KitConfig $ConfigPath
Assert-PnPModule
$log = New-RunLog

$departments = @($cfg.departments | Where-Object { -not $Department -or $Department -contains $_.name })
if ($Department -and $departments.Count -ne $Department.Count) {
    throw "Unknown department in -Department. Known: $(($cfg.departments.name) -join ', ')"
}
$hubUrl = $cfg.tenantUrl + $cfg.hub.url

function Get-FieldXml($col) {
    $common = "ID=`"{$($col.id)}`" Name=`"$($col.internalName)`" StaticName=`"$($col.internalName)`" DisplayName=`"$($col.displayName)`" Group=`"$($cfg.columnGroup)`""
    switch ($col.type) {
        'Choice' {
            $choices = ($col.choices | ForEach-Object { "<CHOICE>$([System.Security.SecurityElement]::Escape($_))</CHOICE>" }) -join ''
            "<Field Type=`"Choice`" $common Format=`"Dropdown`" FillInChoice=`"FALSE`"><CHOICES>$choices</CHOICES></Field>"
        }
        'DateOnly' { "<Field Type=`"DateTime`" $common Format=`"DateOnly`" />" }
        'Note' { "<Field Type=`"Note`" $common NumLines=`"3`" RichText=`"FALSE`" UnlimitedLengthInDocumentLibrary=`"TRUE`" />" }
        default { throw "Unsupported column type $($col.type) for $($col.internalName)" }
    }
}

try {
    Write-Host "Signing in to $($cfg.adminUrl)"
    $admin = Connect-KitSite -Url $cfg.adminUrl -ClientId $cfg.clientId

    # ---------- 1. sites ----------
    $siteDefs = @([pscustomobject]@{ Title = $cfg.hub.title; Url = $hubUrl; Type = 'CommunicationSite' }) +
        @($departments | ForEach-Object { [pscustomobject]@{ Title = $_.title; Url = $cfg.tenantUrl + $_.url; Type = 'TeamSiteWithoutMicrosoft365Group' } })

    $missingSites = @()
    foreach ($s in $siteDefs) {
        $existing = $null
        try { $existing = Get-PnPTenantSite -Identity $s.Url -Connection $admin -ErrorAction Stop } catch { }
        if ($existing) {
            Add-LogEntry $log $s.Url 'Site' $s.Title 'Exists' $existing.Template
            continue
        }
        if ($PSCmdlet.ShouldProcess($s.Url, "Create $($s.Type) '$($s.Title)'")) {
            New-PnPSite -Type $s.Type -Title $s.Title -Url $s.Url -Owner $cfg.owner -Lcid 1033 -TimeZone $cfg.timeZone -Wait -Connection $admin | Out-Null
            Add-LogEntry $log $s.Url 'Site' $s.Title 'Created' $s.Type
        } else {
            Add-LogEntry $log $s.Url 'Site' $s.Title 'WhatIf' "would create $($s.Type)"
            $missingSites += $s.Url
        }
    }

    # ---------- 2. hub ----------
    $hub = Get-PnPHubSite -Connection $admin | Where-Object { $_.SiteUrl -eq $hubUrl }
    if ($hub) {
        Add-LogEntry $log $hubUrl 'Hub' $cfg.hub.title 'Exists'
    } elseif ($PSCmdlet.ShouldProcess($hubUrl, 'Register as hub site')) {
        Register-PnPHubSite -Site $hubUrl -Connection $admin | Out-Null
        $hub = Get-PnPHubSite -Connection $admin | Where-Object { $_.SiteUrl -eq $hubUrl }
        Add-LogEntry $log $hubUrl 'Hub' $cfg.hub.title 'Created' 'registered as hub site'
    } else {
        Add-LogEntry $log $hubUrl 'Hub' $cfg.hub.title 'WhatIf' 'would register as hub site'
    }

    foreach ($d in $departments) {
        $url = $cfg.tenantUrl + $d.url
        if ($missingSites -contains $url) { Add-LogEntry $log $url 'HubJoin' $d.title 'WhatIf' "would join $($cfg.hub.title)"; continue }
        $site = Get-PnPTenantSite -Identity $url -Connection $admin
        if ($hub -and $site.HubSiteId -eq $hub.ID) {
            Add-LogEntry $log $url 'HubJoin' $d.title 'Exists'
        } elseif ($PSCmdlet.ShouldProcess($url, "Join hub $($cfg.hub.title)")) {
            Add-PnPHubSiteAssociation -Site $url -HubSite $hubUrl -Connection $admin
            Add-LogEntry $log $url 'HubJoin' $d.title 'Updated' "joined $($cfg.hub.title)"
        } else {
            Add-LogEntry $log $url 'HubJoin' $d.title 'WhatIf' "would join $($cfg.hub.title)"
        }
    }

    # ---------- 3. hub navigation ----------
    if ($missingSites -contains $hubUrl) {
        Add-LogEntry $log $hubUrl 'HubNav' '' 'WhatIf' 'would add a link for each department'
    } else {
        $hubConn = Connect-KitSite -Url $hubUrl -ClientId $cfg.clientId
        $nodes = @(Get-PnPNavigationNode -Location TopNavigationBar -Connection $hubConn)
        foreach ($d in $departments) {
            if ($nodes | Where-Object Title -eq $d.title) {
                Add-LogEntry $log $hubUrl 'HubNav' $d.title 'Exists'
            } elseif ($PSCmdlet.ShouldProcess($hubUrl, "Add hub navigation link '$($d.title)'")) {
                Add-PnPNavigationNode -Location TopNavigationBar -Title $d.title -Url ($cfg.tenantUrl + $d.url) -Connection $hubConn | Out-Null
                Add-LogEntry $log $hubUrl 'HubNav' $d.title 'Created'
            } else {
                Add-LogEntry $log $hubUrl 'HubNav' $d.title 'WhatIf' 'would add link'
            }
        }
    }

    # ---------- 4. columns, content type, libraries ----------
    foreach ($d in $departments) {
        $url = $cfg.tenantUrl + $d.url
        if ($missingSites -contains $url) {
            Add-LogEntry $log $url 'Columns' '' 'WhatIf' "would add $($cfg.columns.Count) site columns"
            Add-LogEntry $log $url 'ContentType' $cfg.contentType.name 'WhatIf' 'would create'
            foreach ($lib in $d.libraries) { Add-LogEntry $log $url 'Library' $lib.title 'WhatIf' 'would create' }
            continue
        }
        Write-Host "`n$($d.title): $url"
        $c = Connect-KitSite -Url $url -ClientId $cfg.clientId

        foreach ($col in $cfg.columns) {
            $field = $null
            try { $field = Get-PnPField -Identity $col.internalName -Connection $c -ErrorAction Stop } catch { }
            if (-not $field) {
                if ($PSCmdlet.ShouldProcess($url, "Add site column $($col.displayName)")) {
                    Add-PnPFieldFromXml -FieldXml (Get-FieldXml $col) -Connection $c | Out-Null
                    Add-LogEntry $log $url 'Column' $col.displayName 'Created' $col.type
                } else { Add-LogEntry $log $url 'Column' $col.displayName 'WhatIf' "would create $($col.type)" }
                continue
            }
            if ($col.type -eq 'Choice') {
                $current = @(([xml]$field.SchemaXml).Field.CHOICES.CHOICE)
                $missing = @($col.choices | Where-Object { $current -notcontains $_ })
                if ($missing) {
                    if ($PSCmdlet.ShouldProcess($url, "Add choices to $($col.displayName): $($missing -join ', ')")) {
                        Set-PnPField -Identity $col.internalName -Values @{ Choices = [string[]]($current + $missing) } -UpdateExistingLists -Connection $c
                        Add-LogEntry $log $url 'Column' $col.displayName 'Updated' "added choices: $($missing -join ', ')"
                    } else { Add-LogEntry $log $url 'Column' $col.displayName 'WhatIf' "would add choices: $($missing -join ', ')" }
                    continue
                }
            }
            Add-LogEntry $log $url 'Column' $col.displayName 'Exists'
        }

        $ct = $null
        try { $ct = Get-PnPContentType -Identity $cfg.contentType.id -Connection $c -ErrorAction Stop } catch { }
        if (-not $ct) {
            if ($PSCmdlet.ShouldProcess($url, "Create content type $($cfg.contentType.name)")) {
                $ct = Add-PnPContentType -Name $cfg.contentType.name -Description $cfg.contentType.description -Group $cfg.columnGroup -ContentTypeId $cfg.contentType.id -Connection $c
                Add-LogEntry $log $url 'ContentType' $cfg.contentType.name 'Created'
            } else { Add-LogEntry $log $url 'ContentType' $cfg.contentType.name 'WhatIf' 'would create' }
        } else {
            Add-LogEntry $log $url 'ContentType' $cfg.contentType.name 'Exists'
        }
        if ($ct) {
            $ctFields = @((Get-PnPProperty -ClientObject $ct -Property Fields -Connection $c).InternalName)
            foreach ($col in $cfg.columns) {
                if ($ctFields -contains $col.internalName) { continue }
                if ($PSCmdlet.ShouldProcess($url, "Add $($col.displayName) to $($cfg.contentType.name)")) {
                    Add-PnPFieldToContentType -Field $col.internalName -ContentType $ct -Connection $c
                    Add-LogEntry $log $url 'ContentType' $cfg.contentType.name 'Updated' "added column $($col.displayName)"
                } else { Add-LogEntry $log $url 'ContentType' $cfg.contentType.name 'WhatIf' "would add column $($col.displayName)" }
            }
        }

        $viewColumns = @($cfg.columns | Where-Object type -ne 'Note' | ForEach-Object internalName)
        foreach ($lib in $d.libraries) {
            $list = Get-PnPList -Identity $lib.title -Connection $c -ErrorAction SilentlyContinue
            if (-not $list) {
                if ($PSCmdlet.ShouldProcess($url, "Create library $($lib.title)")) {
                    $list = New-PnPList -Title $lib.title -Url $lib.url -Template DocumentLibrary -OnQuickLaunch -Connection $c
                    Add-LogEntry $log $url 'Library' $lib.title 'Created'
                } else {
                    Add-LogEntry $log $url 'Library' $lib.title 'WhatIf' 'would create, add the content type and set the view'
                    continue
                }
            } else {
                Add-LogEntry $log $url 'Library' $lib.title 'Exists'
            }

            if (-not $list.ContentTypesEnabled) {
                if ($PSCmdlet.ShouldProcess("$url/$($lib.url)", 'Turn on content types')) {
                    Set-PnPList -Identity $list -EnableContentTypes $true -Connection $c | Out-Null
                }
            }
            $listCts = @(Get-PnPContentType -List $list -Connection $c)
            if (-not ($listCts | Where-Object { $_.Name -eq $cfg.contentType.name })) {
                if ($PSCmdlet.ShouldProcess("$url/$($lib.url)", "Add $($cfg.contentType.name) as the default content type")) {
                    Add-PnPContentTypeToList -List $list -ContentType $cfg.contentType.id -DefaultContentType -Connection $c
                    Add-LogEntry $log $url 'Library' $lib.title 'Updated' "added $($cfg.contentType.name) as default"
                } else { Add-LogEntry $log $url 'Library' $lib.title 'WhatIf' "would add $($cfg.contentType.name) as default" }
            } elseif ($listCts[0].Name -ne $cfg.contentType.name) {
                if ($PSCmdlet.ShouldProcess("$url/$($lib.url)", "Make $($cfg.contentType.name) the default content type")) {
                    Set-PnPDefaultContentTypeToList -List $list -ContentType $cfg.contentType.name -Connection $c
                    Add-LogEntry $log $url 'Library' $lib.title 'Updated' "made $($cfg.contentType.name) the default"
                }
            }

            $view = Get-PnPView -List $list -Connection $c | Where-Object DefaultView
            $missingCols = @($viewColumns | Where-Object { $view.ViewFields -notcontains $_ })
            if ($missingCols) {
                if ($PSCmdlet.ShouldProcess("$url/$($lib.url)", "Add columns to view $($view.Title)")) {
                    Set-PnPView -List $list -Identity $view.Id -Fields (@($view.ViewFields) + $missingCols) -Connection $c | Out-Null
                    Add-LogEntry $log $url 'View' "$($lib.title)/$($view.Title)" 'Updated' "added $($missingCols -join ', ')"
                } else { Add-LogEntry $log $url 'View' "$($lib.title)/$($view.Title)" 'WhatIf' "would add $($missingCols -join ', ')" }
            }
        }
    }
}
catch {
    Add-LogEntry $log '' 'Script' '' 'Failed' $_.Exception.Message
    throw
}
finally {
    $file = Save-RunLog -Log $log -Folder $LogFolder -Prefix 'structure'
    $counts = $log | Group-Object Action | ForEach-Object { "$($_.Name): $($_.Count)" }
    Write-Host "`n$($counts -join '  ')"
    Write-Host "Log: $file"
}
