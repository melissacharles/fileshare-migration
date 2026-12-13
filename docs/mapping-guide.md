# Filling in the mapping file

The mapping file, [config/mapping.csv](../config/mapping.csv), tells the migration where each folder on the share goes in SharePoint and what to tag the files with. Department owners fill it in during the plan phase, with the inventory summary in front of them. One row covers a folder and everything below it.

Open it in Excel or any spreadsheet tool and save it as CSV.

## Columns

| Column | Required | What to put in it |
|---|---|---|
| SourceFolder | Yes | The folder on the share, starting with the department folder, with `/` between folders. For example `Finance/Invoices` |
| FileNamePattern | No | Leave blank to cover every file in the folder. To give some files different tags, add another row for the same folder with a pattern, using `*` as a wildcard. For example `Forecast*` or `*.csv` |
| Include | Yes | `Yes` to migrate, `No` to leave the files on the share |
| Department | Yes | The department to tag the files with. Must be a department in `config/sites.json` |
| TargetSite | Yes | The site, for example `/sites/finance`. Must be a department site in `config/sites.json` |
| TargetLibrary | Yes | The library on that site, for example `Invoices`. Must be listed for that site in `config/sites.json` |
| TargetFolder | No | A folder inside the library to put the files in. Leave blank to put them at the top of the library |
| DocumentType | No | One of the Document Type choices: Agreement, Budget, Checklist, Forecast, Invoice, Job Description, Log, Photo, Plan, Policy, Procedure, Record, Report, Template, Training Material, Other |
| RetainYears | No | How many years to keep the files, counted from each file's last-modified date. This sets the Retain Until date. Leave blank if there's no rule |
| Notes | No | Anything that explains the row |

## How a file finds its row

1. Only rows whose SourceFolder contains the file count.
2. The row with the deepest SourceFolder wins. A row for `Finance/Reports/Reference` beats a row for `Finance/Reports`.
3. If two rows have the same SourceFolder, a row whose FileNamePattern matches the file name beats a row with no pattern. Don't give one folder two patterns that could match the same file. Which of them wins isn't defined.
4. A file with no matching row isn't migrated and shows up as `NotMapped` in the migration log.

## Where the file ends up

The target is: site, then library, then TargetFolder, then the folders below SourceFolder, then the file.

For example, with this row:

| SourceFolder | TargetSite | TargetLibrary | TargetFolder |
|---|---|---|---|
| `Finance/Invoices` | `/sites/finance` | `Invoices` | |

`Finance/Invoices/2026/Q1/INV-2026-1037.pdf` goes to `/sites/finance/Invoices/2026/Q1/INV-2026-1037.pdf`.

A deeper row usually needs a TargetFolder, or its files land at the top of the library. For example, `HR/Training/Attendance` uses TargetFolder `Attendance` so its files stay in an Attendance folder in the Training library.

## Retain Until

- A file with RetainYears gets its last-modified date plus that many years.
- A file not changed in over 5 years gets a review date one year from the migration instead, whatever the row says. Someone then decides whether to keep it.
- If RetainYears gives a date that has already passed, the file gets the same one-year review date.

Retain Until is a column for reporting and review. It doesn't delete anything or apply a retention label.

## What the migration does on its own

You don't need to rename anything in the mapping. The migration script:

- skips Office temp files (`~$...`) and system files (`Thumbs.db`, `desktop.ini`, `.DS_Store`);
- replaces characters SharePoint blocks (`" * : < > ? | \`) with `_`, trims leading and trailing spaces, and renames reserved names such as `AUX.csv` (to `AUX_.csv`);
- adds ` (2)` if two files would end up with the same name;
- skips files whose SharePoint path would be over 400 characters, so they can be moved or shortened at the source.

Every rename and skip is in the migration log.

## Checking the file

The migration script checks the mapping before it does anything and stops with a list of problems if:

- a site, library, department or Document Type isn't in the config;
- Include isn't Yes or No;
- RetainYears isn't a whole number.

Run it with `-WhatIf` to see where every file would go without uploading anything.
