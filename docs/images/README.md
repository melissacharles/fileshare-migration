# Screenshots

All from the trial tenant and the generated sample share, December 13, 2026.

| File | What it shows | Used in |
|---|---|---|
| `inventory-summary.png` | Top of the inventory summary: totals and the breakdown by department | README, migration framework |
| `inventory-fix-list.png` | The first items the inventory says to fix before migrating: blocked characters and names with spaces | Migration framework |
| `library-metadata.png` | The Finance Audit library, 2014 folder, after the migration: original modified dates, Department, Document Type and the Retain Until review date | README, test log |
| `validation-report.png` | The validation report after the edge case tests: all 16 libraries pass | README, migration framework |
| `terminal-structure-run-1.png` | First run of `Set-TargetStructure.ps1`: sites, hub, columns, content type and Finance libraries created | Runbook, test log |
| `terminal-finance-dry-run.png` | Start of the Finance dry run (`-WhatIf`) | Runbook |
| `terminal-validation-pass.png` | `Test-Migration.ps1` after all three departments were migrated | Runbook, test log |
| `terminal-edge-case-migration.png` | Migration run after the share changes in the edge case tests | Test log |
| `terminal-edge-case-validation.png` | Validation after the edge case tests | Test log |

The inventory and validation screenshots are the Markdown reports in `docs/samples/` as rendered on GitHub. In the SharePoint screenshot, the side navigation is hidden in the browser so all the columns fit.
