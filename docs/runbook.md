# Runbook: migrating one department

Step by step for one department, with the commands and what to look for. It assumes the department is already in `config/sites.json` and `config/mapping.csv`. The phases behind these steps are in [migration-framework.md](migration-framework.md).

Everything runs from the repo folder:

```
cd ~/fileshare-migration
```

## Before you start

- PowerShell 7 and PnP.PowerShell 3.x installed (`Get-Module PnP.PowerShell -ListAvailable`)
- The Entra app registration in `config/sites.json` (`clientId`), with the delegated SharePoint permission `AllSites.FullControl` and admin consent
- A SharePoint admin account to sign in with. Sign-in is interactive and opens a browser
- Read access to the share. `-SharePath` points at it; the default is `sample-share/`

## 1. Inventory the share

```
pwsh ./scripts/Get-ShareInventory.ps1 -Path <share>
```

Read only. Open the newest `output/summary-*.md`.

- **Fix:** names and paths. Names are fixed by the migration. Paths over 400 characters aren't, so shorten those folders at the source and rerun the inventory until none are left, or accept that those files stay behind.
- **Skip:** temp and system files. Nothing to do.
- **Review:** send to the department owner. Duplicates and stale files migrate unless the mapping excludes them.

## 2. Check the mapping

Open `config/mapping.csv` and make sure every top-level folder of the department has a row. The migration checks the file before it does anything and stops with the line numbers of any problem, such as a library that isn't in `sites.json` or a Document Type that isn't a choice.

## 3. Build or check the target

```
pwsh ./scripts/Set-TargetStructure.ps1 -Department <Name> -WhatIf
pwsh ./scripts/Set-TargetStructure.ps1 -Department <Name>
```

The first run for a department creates its site, joins it to the hub and adds the columns, content type and libraries. Later runs should show only `Exists`.

![Set-TargetStructure.ps1 on the first run](images/terminal-structure-run-1.png)

## 4. Dry run

```
pwsh ./scripts/Invoke-Migration.ps1 -Department <Name> -WhatIf
```

Signs in and reads each library, uploads nothing. Check the last lines:

- `WhatIf Upload` should be the number of files you expect
- every `Skipped` line has a reason you agree with
- the renamed files look sensible

![Finance dry run](images/terminal-finance-dry-run.png)

## 5. Migrate

```
pwsh ./scripts/Invoke-Migration.ps1 -Department <Name>
```

Each file is an upload plus a metadata update, so a department of a few hundred small files takes a few minutes. The log is in `output/migration-*.csv`.

## 6. Rerun until it's clean

Run the same command again. A clean run shows only `Exists` and `Skipped`. Anything else:

| You see | What it means | What to do |
|---|---|---|
| `Failed` with "has been modified by" | SharePoint was still processing a new file. The script retries 3 times | Rerun. The file is finished on the next run |
| `Failed` with "target already has a different file" | Another file is already at that path in SharePoint, with a different Source Path | Look at both files. Rename one at the source or move the one in SharePoint, then rerun |
| `Updated` with "changed at the source" | The source file's last-modified date changed since the last run | Expected after people keep working on the share |
| `NotRun` | The run was stopped before that file | Rerun |
| A sign-in error | Token expired or wrong account | Sign in again with a SharePoint admin account |

## 7. Validate

```
pwsh ./scripts/Test-Migration.ps1 -Department <Name>
```

Read only. Every library should say `Pass`. If one fails, the Problems section of the newest `output/validation-*.md` lists each file and why.

![Validation in the terminal](images/terminal-validation-pass.png)

## 8. Cut over

See step 6 of the [framework](migration-framework.md#6-cut-over). Before you make the share read-only, run steps 5 to 7 one last time.

## If you need to undo

The scripts don't delete anything. To start a department over, delete its migrated files in SharePoint by hand (they all have a Source Path), then run the migration again. To remove a site, delete it in the SharePoint admin center. Deleted sites stay in the recycle bin for 93 days, and the URL can't be reused until the site is removed from there.
