# File share migration kit

A repeatable kit for moving a department file share into SharePoint Online. It takes an inventory of the share, maps folders to sites and libraries, builds the target structure, migrates the files with metadata, and checks the result.

I built and ran it against a Microsoft 365 trial tenant, using a generated sample share with Finance, HR and Operations folders. Everything in it is sample data.

![Finance Audit library after the migration](docs/images/library-metadata.png)

## Result

| | Files |
|---|---|
| On the sample share | 377 |
| Migrated | 373 into 16 libraries on 3 department sites |
| Skipped on purpose | 4: an Office temp file, two system files, and one path over SharePoint's 400-character limit |
| Renamed on the way | 12, for characters SharePoint blocks, leading and trailing spaces and reserved names |
| Validation | Pass on every library: counts, modified dates and metadata |

Then I ran edge case tests against the migrated sites: a full rerun, a file changed at the source, two files that end up with the same name, a long path shortened at the source, and a bad mapping file. After them SharePoint has 375 files, 3 skipped on purpose, and validation still passes. Every run, and everything that didn't work the first time, is in the [test log](docs/test-log.md).

![Validation report](docs/images/validation-report.png)

## How it works

| Phase | Script | Output |
|---|---|---|
| Discover | [Get-ShareInventory.ps1](scripts/Get-ShareInventory.ps1) | Inventory and issues CSVs, and a summary that marks each item Fix, Skip, Review or OK |
| Plan | none | [config/sites.json](config/sites.json) and [config/mapping.csv](config/mapping.csv), filled in with the department owner |
| Prepare | [Set-TargetStructure.ps1](scripts/Set-TargetStructure.ps1) | Hub, department sites, site columns, content type and libraries |
| Migrate | [Invoke-Migration.ps1](scripts/Invoke-Migration.ps1) | Files uploaded with metadata, and a log row for every file |
| Validate | [Test-Migration.ps1](scripts/Test-Migration.ps1) | A validation report per library |
| Cut over | none | Steps in the [framework](docs/migration-framework.md#6-cut-over) |

![Inventory summary](docs/images/inventory-summary.png)

## Target structure

All from [config/sites.json](config/sites.json). Adding a department is a new entry there and new rows in the mapping file.

| Site | URL | Type | Libraries |
|---|---|---|---|
| Departments | `/sites/departments` | Communication site, registered as the hub | none |
| Finance | `/sites/finance` | Team site without a Microsoft 365 group, joined to the hub | Budgets, Invoices, Reports, Vendors, Audit |
| HR | `/sites/hr` | Same | Policies, Onboarding, Training, Recruiting, Templates, Archive |
| Operations | `/sites/operations` | Same | Procedures, Facilities, Inventory, Projects, Safety |

Each department site has four site columns and a **Department Document** content type (based on Document) that uses them. It's the default content type in every library.

| Column | Type | Notes |
|---|---|---|
| Department | Choice | Finance, HR, Operations. A new department in the config is added as a choice on the next run |
| Document Type | Choice | 16 types, from Agreement to Training Material, set from the mapping |
| Retain Until | Date | The file's last-modified date plus the mapping's retention years. Files not changed in 5 years get a review date one year from the migration instead. It's only a column and doesn't enforce retention |
| Source Path | Multiple lines of text | Where the file came from on the share. Used for reruns and validation, not shown in views |

The team sites also keep their default Documents library, which the migration doesn't use.

## Scripts

| Script | What it does | Changes |
|---|---|---|
| [New-SampleShare.ps1](scripts/New-SampleShare.ps1) | Builds the sample share: about 380 small Word, Excel, PDF, PNG, CSV and text files, with old files, long paths, blocked characters, reserved names, temp and system files, an empty file and duplicates. The same seed gives the same folders, names and dates | Local folder only. `-WhatIf`, CSV log |
| [Get-ShareInventory.ps1](scripts/Get-ShareInventory.ps1) | Inventory CSV, issues CSV and Markdown summary of a share | Read only |
| [Set-TargetStructure.ps1](scripts/Set-TargetStructure.ps1) | Hub, department sites, hub navigation, columns, content type and libraries. Only creates what's missing | Tenant. `-WhatIf`, `-Department`, CSV log |
| [Invoke-Migration.ps1](scripts/Invoke-Migration.ps1) | Uploads each file to the site and library in the mapping. Skips temp and system files and paths over 400 characters, renames names SharePoint blocks, sets the metadata and keeps the last-modified date. Files already migrated and unchanged are left alone | Tenant. `-WhatIf`, `-Department`, CSV log |
| [Test-Migration.ps1](scripts/Test-Migration.ps1) | Compares the share with SharePoint per library: missing and unexpected files, sizes for non-Office files, modified dates and metadata | Read only |

The mapping and rename rules are in [scripts/common/Common.ps1](scripts/common/Common.ps1), shared by the migration and the validation so they can't drift apart.

## Running it

```
./scripts/New-SampleShare.ps1
./scripts/Get-ShareInventory.ps1
./scripts/Set-TargetStructure.ps1 -WhatIf
./scripts/Set-TargetStructure.ps1
./scripts/Invoke-Migration.ps1 -Department Finance -WhatIf
./scripts/Invoke-Migration.ps1 -Department Finance
./scripts/Test-Migration.ps1
```

The [runbook](docs/runbook.md) goes through one department step by step, including what to do when a run reports a failure.

Requirements:

- PowerShell 7
- PnP.PowerShell 3.x, with an Entra app registration for interactive sign-in that has the delegated SharePoint permission `AllSites.FullControl`. Its client ID goes in `config/sites.json`
- SharePoint admin rights, to create sites and register the hub

The generated share (`sample-share/`) and run output (`output/`) aren't committed. Example outputs are in [docs/samples](docs/samples).

## Docs

| Doc | What's in it |
|---|---|
| [Migration framework](docs/migration-framework.md) | The six phases, what each one produces and the decisions in each |
| [Runbook](docs/runbook.md) | Step by step for one department |
| [Mapping guide](docs/mapping-guide.md) | How to fill in the mapping file, for department owners |
| [Permissions model](docs/permissions-model.md) | Who should get what on the hub and department sites. A design: it isn't applied in the trial tenant |
| [Test log](docs/test-log.md) | Every run, the edge case tests, what went wrong and what I changed, known limits |
| [0001 PnP PowerShell on a Mac](docs/decisions/0001-pnp-powershell-on-a-mac.md) | Why I used PnP PowerShell, and when I'd use the SharePoint Migration Tool or Migration Manager |
| [0002 Columns and content type per site](docs/decisions/0002-columns-and-content-type-per-site.md) | Why the script creates them on each site instead of using the content type gallery |
| [0003 Modified date, not size](docs/decisions/0003-modified-date-not-size-for-reruns.md) | How reruns tell a changed file from an unchanged one, and why size doesn't work |

## Limits

- Built for small shares. Files go up one at a time; for a large migration I'd use Migration Manager (see [decision 0001](docs/decisions/0001-pnp-powershell-on-a-mac.md)).
- Doesn't copy file share permissions or earlier versions. Modified By is the account that ran the migration, and Created is the upload time. Only Modified keeps the date from the share.
- Doesn't delete. A file moved or deleted on the share stays in SharePoint, and validation reports it as Unexpected.
- If a file added later would take a name already used by a migrated file, it's reported as Failed instead of overwriting, and needs a manual rename.
- Tested on macOS with sample files under 11 KB, not with large files.
