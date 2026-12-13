# Migration validation

Checked 2026-12-13 18:16 against `https://howdypower.sharepoint.com`. Result: **Pass**

| | Files |
|---|---|
| On the share | 378 |
| Expected in SharePoint | 375 |
| In SharePoint | 375 |
| Skipped on purpose | 3 |
| Renamed | 13 |

## By library

| Department | Library | Source files | SharePoint files | Missing | Unexpected | Size | Modified | Metadata | Source size | SharePoint size | Result |
|---|---|---|---|---|---|---|---|---|---|---|---|
| Finance | Budgets | 56 | 56 | 0 | 0 | 0 | 0 | 0 | 169 KB | 614 KB | Pass |
| Finance | Invoices | 49 | 49 | 0 | 0 | 0 | 0 | 0 | 71 KB | 71 KB | Pass |
| Finance | Reports | 35 | 35 | 0 | 0 | 0 | 0 | 0 | 95 KB | 303 KB | Pass |
| Finance | Vendors | 16 | 16 | 0 | 0 | 0 | 0 | 0 | 59 KB | 99 KB | Pass |
| Finance | Audit | 12 | 12 | 0 | 0 | 0 | 0 | 0 | 25 KB | 120 KB | Pass |
| HR | Policies | 8 | 8 | 0 | 0 | 0 | 0 | 0 | 9 KB | 60 KB | Pass |
| HR | Onboarding | 12 | 12 | 0 | 0 | 0 | 0 | 0 | 14 KB | 82 KB | Pass |
| HR | Training | 31 | 31 | 0 | 0 | 0 | 0 | 0 | 109 KB | 117 KB | Pass |
| HR | Recruiting | 16 | 16 | 0 | 0 | 0 | 0 | 0 | 18 KB | 149 KB | Pass |
| HR | Templates | 6 | 6 | 0 | 0 | 0 | 0 | 0 | 7 KB | 48 KB | Pass |
| HR | Archive | 14 | 14 | 0 | 0 | 0 | 0 | 0 | 18 KB | 18 KB | Pass |
| Operations | Procedures | 19 | 19 | 0 | 0 | 0 | 0 | 0 | 22 KB | 129 KB | Pass |
| Operations | Facilities | 22 | 22 | 0 | 0 | 0 | 0 | 0 | 74 KB | 163 KB | Pass |
| Operations | Inventory | 24 | 24 | 0 | 0 | 0 | 0 | 0 | 98 KB | 198 KB | Pass |
| Operations | Projects | 38 | 38 | 0 | 0 | 0 | 0 | 0 | 45 KB | 267 KB | Pass |
| Operations | Safety | 17 | 17 | 0 | 0 | 0 | 0 | 0 | 35 KB | 63 KB | Pass |

Size, Modified and Metadata are counts of files that failed that check. Sizes are compared for non-Office files only. SharePoint writes column values into Word, Excel and PowerPoint files when it stores them, which made them 1.6 MB larger in total. That difference is expected and isn't counted as a failure.

## Skipped on purpose

| Reason | Path |
|---|---|
| TempFile | `Finance/Budgets/FY2027/~$Budget FY2027 - IT.xlsx` |
| SystemFile | `HR/Training/Materials/Thumbs.db` |
| SystemFile | `Operations/Facilities/Building B/desktop.ini` |

## Renamed

| Source | SharePoint |
|---|---|
| `Finance/Budgets/FY2026/Budget v2 <final>.xlsx` | `/sites/finance/Budgets/FY2026/Budget v2 _final_.xlsx` |
| `Finance/Invoices/.lock` | `/sites/finance/Invoices/_lock` |
| `Finance/Reports/Monthly/Q3 close: draft.xlsx` | `/sites/finance/Reports/Monthly/Q3 close_ draft.xlsx` |
| `Finance/Reports/Monthly/Q3 close? draft.xlsx` | `/sites/finance/Reports/Monthly/Q3 close_ draft (2).xlsx` |
| `Finance/Vendors/Vendor list *old*.csv` | `/sites/finance/Vendors/Vendor list _old_.csv` |
| `HR/Archive/Old scans /Scan 001.pdf` | `/sites/hr/Archive/Old scans/Scan 001.pdf` |
| `HR/Archive/Old scans /Scan 002.pdf` | `/sites/hr/Archive/Old scans/Scan 002.pdf` |
| `HR/Policies/Leave policy "approved" copy.docx` | `/sites/hr/Policies/Leave policy _approved_ copy.docx` |
| `HR/Templates/Which template to use?.txt` | `/sites/hr/Templates/Which template to use_.txt` |
| `Operations/Inventory/AUX.csv` | `/sites/operations/Inventory/AUX_.csv` |
| `Operations/Procedures/SOPs/Receiving\|Shipping overview.docx` | `/sites/operations/Procedures/SOPs/Receiving_Shipping overview.docx` |
| `Operations/Projects/Dock Upgrade/_vti_history/notes.txt` | `/sites/operations/Projects/Dock Upgrade/vti_history/notes.txt` |
| `Operations/Safety/ Incident notes.txt` | `/sites/operations/Safety/Incident notes.txt` |

## Problems

None.
