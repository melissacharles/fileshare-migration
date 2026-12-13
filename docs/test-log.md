# Test log

All runs were against the howdypower trial tenant with the generated sample share, on December 13, 2026. Times are US Eastern. Each run's CSV log is in `output/`, which isn't committed.

## Sample share and inventory

| Run | Result |
|---|---|
| `New-SampleShare.ps1 -WhatIf` | 377 files planned, nothing written |
| `New-SampleShare.ps1` | 377 files in 92 folders |
| `Get-ShareInventory.ps1` | Fix 12, Skip 3, Review 34. Same paths and results as a test run on Linux. Word, Excel and PNG files were a few bytes different, because PowerShell versions compress them differently |

## Target structure

| Run | Result |
|---|---|
| `Set-TargetStructure.ps1 -WhatIf` | 31 planned changes, nothing created |
| `Set-TargetStructure.ps1` | Created 39, Updated 47, nothing failed. 4 sites, hub registration and joins, hub navigation, 12 columns, 3 content types, 16 libraries |
| `Set-TargetStructure.ps1` (rerun) | Exists 42, nothing changed |

![First run of Set-TargetStructure.ps1](images/terminal-structure-run-1.png)

## Migration: Finance

| Time | Run | Result |
|---|---|---|
| 17:08 | `-Department Finance -WhatIf` | WhatIf Upload 167, Skipped 1 (the `~$` temp file). Four files renamed |
| 17:16 | `-Department Finance` | Uploaded 166, Skipped 1, Failed 1 |
| 17:21 | `-Department Finance` | Exists 69, Updated 97, Failed 1, Skipped 1 |
| 17:35 | `-Department Finance` | Exists 165, Updated 2, Skipped 1 |
| 17:37 | `-Department Finance` | Exists 167, Skipped 1 |

Checked in SharePoint after the 17:16 run: the files in `Audit/2014` show their original 2014 and 2015 modified dates, Department Finance, Document Type Record, and Retain Until 12/13/2027 (the review date for stale files).

![Finance Audit library after the migration](images/library-metadata.png)

### What went wrong and what I changed

**1. Save conflict right after upload (17:16).** `Monthly close Jun 2026.xlsx` uploaded, but setting its metadata failed with "The file ... has been modified by ...". SharePoint was still processing the new Office file when the script updated it.
Change: the metadata update now retries up to 3 times when it gets that error.

**2. Office files never match their source size (17:21).** On the rerun, all 97 Word and Excel files looked changed and were uploaded again, while every PDF, CSV and text file matched. SharePoint writes column values into an Office file's properties when it stores it, so the stored file is a different size from the source. The content is the same, but the 97 files are now at version 2.
Change: a file now counts as already migrated when its Source Path matches and its Modified date in SharePoint matches the source's last-modified date (the script sets that date itself). Size is no longer used for that.

**3. A half-done file was reported as a different file (17:21).** The rerun found `Monthly close Jun 2026.xlsx` with no Source Path and reported a conflict instead of finishing it.
Change: a file with no Source Path that's the same size, or is an Office file, just gets its metadata set. That happened at 17:35.

**4. One Modified date didn't stick (17:35).** `Audit/2014/Audit findings 2014.docx` was uploaded again although the source hadn't changed. Its Modified date in SharePoint no longer matched, most likely because SharePoint updated the file again after the script set the date.
Change: after setting the metadata, the script reads the file back. If Modified isn't the source date, it waits and sets it again, up to 3 tries. The 17:37 run found all 167 files unchanged.

## Migration: HR and Operations

| Time | Run | Result |
|---|---|---|
| 17:50 | `-Department HR` (meant as a dry run, run without `-WhatIf`) | Failed 2, then stopped with Ctrl+C. 85 marked NotRun, Skipped 1 |
| 17:55 | `-Department HR -WhatIf` | Exists 3, WhatIf Upload 84, Skipped 1 |
| 18:00 | `-Department HR` | Exists 3, Uploaded 84, Skipped 1 |
| 18:02 | `-Department Operations -WhatIf` | WhatIf Upload 119, Skipped 2 |
| 18:07 | `-Department Operations` | Uploaded 119, Skipped 2 |

Skipped in HR: `Thumbs.db`. Skipped in Operations: `desktop.ini`, and the Warehouse Expansion PDF, whose SharePoint path would be 402 characters. That file stays on the share until someone shortens its folder names.

### What went wrong and what I changed

**5. False "date didn't stick" failures (17:50).** The two files reported as failed had been uploaded with the right metadata and dates. The check that reads the date back used `Get-PnPFile -AsListItem`, which returns Modified with no time zone. The script treated it as UTC, so it looked 4 hours off. The listing used to find existing files (`Get-PnPListItem`) returns the date with its time zone, which is why the 17:55 dry run saw all three files as already there.
Change: the read-back now uses `Get-PnPListItem` too. The 18:00 and 18:07 runs had no failures.

## Validation

| Time | Run | Result |
|---|---|---|
| 18:09 | `Test-Migration.ps1` | Pass. All 16 libraries: 373 files expected and found, nothing missing or unexpected, no size, date or metadata problems. 4 files skipped on purpose |

![Validation run](images/terminal-validation-pass.png)

The report is in [samples/validation-report.md](samples/validation-report.md). The Word and Excel files are 1.6 MB larger in SharePoint than on the share in total, from the column values SharePoint writes into them. Their sizes aren't compared for that reason.

## Edge case tests

After the three departments were migrated and validated, I tested the cases most likely to go wrong in a real migration: reruns, changes at the source, name collisions, a long path fixed at the source, and a bad mapping file.

| # | Test | What I did | Result |
|---|---|---|---|
| 1 | Full rerun | `Invoke-Migration.ps1` for all departments, nothing changed (18:12) | Pass. Exists 373, Skipped 4. Nothing uploaded |
| 2 | Changed at the source | Added a line to `Operations/Inventory/Stock levels/Stock levels week 1.csv` | Pass. That file was uploaded again ("changed at the source"). Nothing else was touched |
| 3 | Rename collision | Copied `Q3 close: draft.xlsx` to `Q3 close? draft.xlsx`. Both become `Q3 close_ draft.xlsx` in SharePoint | Pass after a fix (see below). The new file was saved as `Q3 close_ draft (2).xlsx` and the existing file was left alone |
| 4 | Long path fixed at the source | Renamed the folder `Final Issued for Construction Drawings and Specifications Including All Addenda` to `Final IFC Drawings` | Pass. The inventory no longer flags the path as too long, only as long for the sync client. The Mezzanine PDF migrated |
| 5 | Bad mapping file | A copy of the mapping with a library that doesn't exist, a Document Type that isn't a choice, `Include` set to Maybe and `RetainYears` set to seven. Run locally | Pass. The script listed all four problems with their line numbers and stopped before signing in. No log written, nothing changed |
| 6 | Validation after the changes | `Test-Migration.ps1` (18:16) | Pass. 375 files expected and found, 3 skipped on purpose |

Runs for tests 2 to 4, after the share changes:

| Time | Run | Result |
|---|---|---|
| 18:14 | `Get-ShareInventory.ps1` | 378 files. Fix 12, Skip 3, Review 35 |
| 18:15 | `Invoke-Migration.ps1 -WhatIf` | Exists 372, WhatIf Update 1, WhatIf Upload 2, Skipped 3 |
| 18:15 | `Invoke-Migration.ps1` | Exists 372, Updated 1, Uploaded 2, Skipped 3 |
| 18:16 | `Test-Migration.ps1` | Pass |

![Migration run after the share changes](images/terminal-edge-case-migration.png)

![Validation after the share changes](images/terminal-edge-case-validation.png)

### What went wrong and what I changed

**6. The collision code had never run (test 3).** The first dry run after adding the second Q3 file stopped with "Cannot find an overload for GetFileNameWithoutExtension". Inside a method call, PowerShell read the comma in a `-replace` as a second argument. The sample share had no name collisions before this, so that line had never run. Nothing was uploaded, because the plan is built before signing in.
Change: wrapped the `-replace` in parentheses. I also checked four names that all become `Q3 close_ draft.xlsx`: they get `(2)`, `(3)` and `(4)` in order.

The sample share on my Mac still has these changes. Running `New-SampleShare.ps1 -Force` rewrites the original files, including the long folder and the original CSV, but it doesn't remove `Q3 close? draft.xlsx` or the `Final IFC Drawings` folder.

### Known limits

- **Collision numbers follow the sort order of the source paths.** If a file added later sorts before one already migrated with the plain name, the new file is planned for the plain name. The script won't overwrite a file that has a different Source Path, so it reports that file as Failed, and it needs a manual rename. Nothing is lost or overwritten.
- **A file deleted or moved on the share isn't removed from SharePoint.** After a source folder is renamed, the old copy stays where it was, and the validation reports it as Unexpected. In test 4 that didn't come up, because the file had never migrated under its long path.
