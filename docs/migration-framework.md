# Migration framework

This is the approach I use for moving a department file share into SharePoint Online. It has six phases. Each one ends with something you can check, so a department doesn't move forward on guesses. The scripts in this repo cover the parts that can be automated; the rest is decisions and communication.

| Phase | Question it answers | Output | Script |
|---|---|---|---|
| 1. Discover | What's on the share and what will cause trouble? | Inventory CSV, issues CSV, summary | `Get-ShareInventory.ps1` |
| 2. Plan | Where does each folder go, and how is it tagged? | `config/sites.json`, `config/mapping.csv` | none (department owner and me) |
| 3. Prepare | Is the target ready and are the problems handled? | Sites, columns, content type, libraries; fixes at the source | `Set-TargetStructure.ps1` |
| 4. Migrate | Did every file get there, with its metadata? | Migration log per run | `Invoke-Migration.ps1` |
| 5. Validate | Does SharePoint match the share? | Validation report | `Test-Migration.ps1` |
| 6. Cut over | Are people working in SharePoint now? | Share read-only, then retired | none (manual steps) |

## 1. Discover

Run the inventory against the share, read only. It counts folders, files and sizes by department, file type and age, and flags each item:

- **Fix:** characters SharePoint blocks, leading or trailing spaces, reserved names, paths over 400 characters
- **Skip:** Office temp files and system files
- **Review:** duplicates, files not changed in 5 years, empty files, paths long enough to trouble the sync client

![Inventory summary](images/inventory-summary.png)

The summary goes to the department owner along with the issues list. Most of the Review items are their call, not mine.

![Items to fix before migrating](images/inventory-fix-list.png)

## 2. Plan

The department owner and I fill in the mapping file together, using the inventory. Each row maps a share folder to a site, library and folder, with a Document Type and a retention period. The format is explained in [mapping-guide.md](mapping-guide.md).

Decisions to make in this phase:

- which folders to migrate and which to leave behind (`Include`)
- library structure: one library per top-level folder is the default; merge small folders where it helps
- what to do with stale files and duplicates (here: migrate both, stale files get a review date one year out)
- who needs access to what (see [permissions-model.md](permissions-model.md))
- when the cut-over happens and who tells the department

## 3. Prepare

- Build the target with `Set-TargetStructure.ps1`. It creates the sites, joins them to the hub, and adds the columns, content type and libraries from `config/sites.json`. It's safe to rerun and only adds what's missing.
- Fix what the migration can't fix for you. Names are renamed automatically, but a path over 400 characters is skipped, so shorten it at the source (test 4 in the [test log](test-log.md) did exactly this).
- Set up permissions on the target before anyone is pointed at it.

## 4. Migrate

Always a dry run first, then the real run, one department at a time:

```
./scripts/Invoke-Migration.ps1 -Department Finance -WhatIf
./scripts/Invoke-Migration.ps1 -Department Finance
```

Each run writes a log with one row per file: uploaded, updated, already there, skipped or failed, with the reason. A rerun only touches files that are new, changed at the source, or left half done, so the same command can be used for the final pass just before cut-over.

## 5. Validate

`Test-Migration.ps1` compares the share with SharePoint library by library: counts, sizes for non-Office files, modified dates, and Department, Document Type and Source Path. A library passes only if nothing is missing or unexpected and every check passes.

![Validation report](images/validation-report.png)

The report also lists every file skipped on purpose and every rename, so the department owner can see what changed and why.

## 6. Cut over

These steps aren't scripted. In order:

1. Agree a cut-over time with the department owner and announce it.
2. Make the share read-only for the department.
3. Run the migration one last time to pick up changes since the last run, then validate again.
4. Send people the new site link. Point out renamed files using the Renamed section of the validation report.
5. Keep the share read-only for an agreed period (30 days is a common choice), then archive or retire it.

For this project the cut-over is simulated: the share is a generated sample, so steps 1, 2, 4 and 5 weren't done.
