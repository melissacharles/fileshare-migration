# File share migration kit

A repeatable kit for moving a department file share into SharePoint Online: take an inventory of the share, map folders to sites and libraries, build the target structure, migrate with metadata, and check the result.

I'm building it against a Microsoft 365 trial tenant with a generated sample share (Finance, HR and Operations). Everything in it is sample data.

## Status

This is a work in progress. The table shows what's built so far.

| Step | What it covers | Status |
|---|---|---|
| Setup | Repo layout, target site config | Done |
| Sample share and inventory | `New-SampleShare.ps1`, `Get-ShareInventory.ps1` | Done |
| Target structure | Hub site, department sites, site columns, content type, libraries | Done |
| Mapping and migration | Mapping CSV, `Invoke-Migration.ps1` | Done |
| Validation | `Test-Migration.ps1` and a validation report | Done |
| Edge case tests | Blocked names, long paths, rerun safety | Done |
| Docs | Migration framework, runbook, permissions model, decision records | Not started |

## Target sites

From [config/sites.json](config/sites.json):

| Site | URL | Type |
|---|---|---|
| Departments (hub) | `/sites/departments` | Communication site |
| Finance | `/sites/finance` | Team site without a Microsoft 365 group |
| HR | `/sites/hr` | Team site without a Microsoft 365 group |
| Operations | `/sites/operations` | Team site without a Microsoft 365 group |

Each department site has these site columns, in a "Migration" group, and a **Department Document** content type (based on Document) that uses them:

| Column | Type | Notes |
|---|---|---|
| Department | Choice | Finance, HR, Operations. New departments in the config are added as choices on the next run |
| Document Type | Choice | Agreement, Budget, Checklist, Forecast, Invoice, Job Description, Log, Photo, Plan, Policy, Procedure, Record, Report, Template, Training Material, Other |
| Retain Until | Date | A date to review or delete by. It's only a column and doesn't enforce retention |
| Source Path | Multiple lines of text | Where the file came from on the share. Not shown in views |

Libraries, one for each second-level folder on the share:

| Site | Libraries |
|---|---|
| Finance | Budgets, Invoices, Reports, Vendors, Audit |
| HR | Policies, Onboarding, Training, Recruiting, Templates, Archive |
| Operations | Procedures, Facilities, Inventory, Projects, Safety |

The team sites also keep their default Documents library, which the migration doesn't use.

## Scripts

| Script | What it does | Changes |
|---|---|---|
| [New-SampleShare.ps1](scripts/New-SampleShare.ps1) | Builds a sample Finance, HR and Operations share: about 380 small files (Word, Excel, PDF, PNG, CSV, text) with old files, long paths, blocked characters, reserved names, temp and system files, an empty file and duplicates. The same seed always gives the same folders, names and dates | Local folder only. Supports `-WhatIf`, logs every file to a CSV |
| [Get-ShareInventory.ps1](scripts/Get-ShareInventory.ps1) | Scans a share and writes an inventory CSV, an issues CSV and a Markdown summary. Marks each item Fix, Skip, Review or OK | Read only |
| [Set-TargetStructure.ps1](scripts/Set-TargetStructure.ps1) | Builds the target from `config/sites.json`: hub site, department sites joined to it, hub navigation, site columns, the Department Document content type, and libraries that use it | Tenant. Only creates what's missing, supports `-WhatIf` and `-Department`, logs every step to a CSV |
| [Invoke-Migration.ps1](scripts/Invoke-Migration.ps1) | Reads [config/mapping.csv](config/mapping.csv) and uploads each file to its site and library with PnP PowerShell. Skips temp and system files, renames names SharePoint blocks, skips paths over 400 characters, sets Department, Document Type, Retain Until and Source Path, and keeps the last-modified date. A file already there with the same Source Path and modified date is left alone. Size isn't used for that, because SharePoint changes the size of Office files when it stores them | Tenant. Supports `-WhatIf` and `-Department`, logs every file to a CSV |
| [Test-Migration.ps1](scripts/Test-Migration.ps1) | Compares the share with SharePoint library by library: every expected file is there and nothing else, sizes match for non-Office files, Modified matches the source, and Department, Document Type and Source Path match the mapping. Writes a Markdown report and a CSV of problems and skips | Read only |

```
./scripts/New-SampleShare.ps1
./scripts/Get-ShareInventory.ps1
./scripts/Set-TargetStructure.ps1 -WhatIf
./scripts/Set-TargetStructure.ps1
./scripts/Invoke-Migration.ps1 -Department Finance -WhatIf
./scripts/Invoke-Migration.ps1 -Department Finance
./scripts/Test-Migration.ps1
```

The mapping file is explained in [docs/mapping-guide.md](docs/mapping-guide.md).

All three departments are migrated: 373 files at first, with 4 skipped on purpose (a temp file, two system files and one path that's too long). After the edge case tests, which fixed that path at the source and added a file, SharePoint has 375 files and 3 skipped. The latest validation report is in [docs/samples/validation-report.md](docs/samples/validation-report.md). What each run did, and what I changed along the way, is in [docs/test-log.md](docs/test-log.md).

## Requirements

- PowerShell 7
- PnP.PowerShell 3.x, with an Entra app registration for interactive sign-in that has the delegated SharePoint permission `AllSites.FullControl`
- SharePoint admin rights in the tenant, to register the hub site

The generated share (`sample-share/`) and run output (`output/`) are not committed.
