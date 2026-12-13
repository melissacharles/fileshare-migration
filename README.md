# File share migration kit

A repeatable kit for moving a department file share into SharePoint Online: take an inventory of the share, map folders to sites and libraries, build the target structure, migrate with metadata, and check the result.

I'm building it against a Microsoft 365 trial tenant with a generated sample share (Finance, HR and Operations). Everything in it is sample data.

## Status

This is a work in progress. The table shows what's built so far.

| Step | What it covers | Status |
|---|---|---|
| Setup | Repo layout, target site config | Done |
| Sample share and inventory | `New-SampleShare.ps1`, `Get-ShareInventory.ps1` | Done |
| Target structure | Hub site, department sites, site columns, content type, libraries | Not started |
| Mapping and migration | Mapping CSV, `Invoke-Migration.ps1` | Not started |
| Validation | `Test-Migration.ps1` and a validation report | Not started |
| Edge case tests | Blocked names, long paths, rerun safety | Not started |
| Docs | Migration framework, runbook, permissions model, decision records | Not started |

## Target sites

From [config/sites.json](config/sites.json):

| Site | URL | Type |
|---|---|---|
| Departments (hub) | `/sites/departments` | Communication site |
| Finance | `/sites/finance` | Team site without a Microsoft 365 group |
| HR | `/sites/hr` | Team site without a Microsoft 365 group |
| Operations | `/sites/operations` | Team site without a Microsoft 365 group |

## Scripts

| Script | What it does | Changes |
|---|---|---|
| [New-SampleShare.ps1](scripts/New-SampleShare.ps1) | Builds a sample Finance, HR and Operations share: about 380 small files (Word, Excel, PDF, PNG, CSV, text) with old files, long paths, blocked characters, reserved names, temp and system files, an empty file and duplicates. The same seed always gives the same folders, names and dates | Local folder only. Supports `-WhatIf`, logs every file to a CSV |
| [Get-ShareInventory.ps1](scripts/Get-ShareInventory.ps1) | Scans a share and writes an inventory CSV, an issues CSV and a Markdown summary. Marks each item Fix, Skip, Review or OK | Read only |

```
./scripts/New-SampleShare.ps1
./scripts/Get-ShareInventory.ps1
```

## Requirements

- PowerShell 7
- PnP.PowerShell 3.x, with an Entra app registration for interactive sign-in that has the delegated SharePoint permission `AllSites.FullControl`
- SharePoint admin rights in the tenant, to register the hub site

The generated share (`sample-share/`) and run output (`output/`) are not committed.
