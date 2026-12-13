# Share inventory

Share: `sample-share`, scanned 2026-12-13

Path length is estimated as 60 characters for the site and library plus the path below the department folder. Limits: 400 for SharePoint, 260 for the OneDrive sync client. Files not changed in 5 years are counted as stale.

## Totals

| | Count |
|---|---|
| Folders | 92 |
| Files | 377 |
| Size | 873 KB |
| Items to fix | 12 |
| Items to skip | 3 |
| Items to review | 34 |

## By department

| Department | Folders | Files | Size | Oldest file | Newest file | Fix | Skip | Review |
|---|---|---|---|---|---|---|---|---|
| Finance | 41 | 168 | 422 KB | 2014-10-26 | 2026-12-08 | 4 | 1 | 13 |
| HR | 18 | 88 | 176 KB | 2014-08-30 | 2026-11-08 | 3 | 1 | 16 |
| Operations | 30 | 121 | 275 KB | 2022-06-14 | 2026-12-05 | 5 | 1 | 5 |

## By file type

| Type | Files | Size |
|---|---|---|
| .xlsx | 116 | 378 KB |
| .pdf | 113 | 163 KB |
| .docx | 80 | 89 KB |
| .csv | 42 | 225 KB |
| .png | 20 | 11 KB |
| .txt | 3 | 4 KB |
| .db | 1 | 716 B |
| .ini | 1 | 169 B |
| .lock | 1 | 1 KB |

## By age (last modified)

| Age | Files | Size |
|---|---|---|
| Under 1 year | 162 | 420 KB |
| 1 to 3 years | 145 | 331 KB |
| 3 to 5 years | 44 | 78 KB |
| 5 to 10 years | 3 | 5 KB |
| Over 10 years | 23 | 38 KB |

## Must fix before migrating

| Issue | Detail | Type | Path |
|---|---|---|---|
| Character SharePoint blocks | `<` `>` | File | `Finance/Budgets/FY2026/Budget v2 <final>.xlsx` |
| Character SharePoint blocks | `:` | File | `Finance/Reports/Monthly/Q3 close: draft.xlsx` |
| Character SharePoint blocks | `*` | File | `Finance/Vendors/Vendor list *old*.csv` |
| Character SharePoint blocks | `"` | File | `HR/Policies/Leave policy "approved" copy.docx` |
| Character SharePoint blocks | `?` | File | `HR/Templates/Which template to use?.txt` |
| Character SharePoint blocks | `\|` | File | `Operations/Procedures/SOPs/Receiving\|Shipping overview.docx` |
| Name starts or ends with a space |  | Folder | `HR/Archive/Old scans ` |
| Name starts or ends with a space |  | File | `Operations/Safety/ Incident notes.txt` |
| Reserved name (CON, AUX, .lock, _vti_ and similar) |  | File | `Finance/Invoices/.lock` |
| Reserved name (CON, AUX, .lock, _vti_ and similar) |  | File | `Operations/Inventory/AUX.csv` |
| Reserved name (CON, AUX, .lock, _vti_ and similar) |  | Folder | `Operations/Projects/Dock Upgrade/_vti_history` |
| Estimated path over 400 characters | 444 characters | File | `Operations/Projects/Warehouse Expansion/Design and Engineering/Structural Engineering Review Package for the North Mezzanine Extension and Loading Dock Canopy/Consultant Responses and Revised Calculations Following the Second Round of Comments/Final Issued for Construction Drawings and Specifications Including All Addenda/Mezzanine Steel Connection Details and Load Calculations Revision C.pdf` |

## Will be skipped

| Issue | Detail | Type | Path |
|---|---|---|---|
| Office temp file (~$) |  | File | `Finance/Budgets/FY2027/~$Budget FY2027 - IT.xlsx` |
| System file (Thumbs.db, desktop.ini, .DS_Store) |  | File | `HR/Training/Materials/Thumbs.db` |
| System file (Thumbs.db, desktop.ini, .DS_Store) |  | File | `Operations/Facilities/Building B/desktop.ini` |

## To review

| Issue | Count |
|---|---|
| Same content as another file | 4 |
| Not changed in over 5 years | 26 |
| Empty file | 1 |
| Estimated path over 260 characters (sync client) | 3 |

Duplicate groups:

| Group | Path | Size | Modified |
|---|---|---|---|
| D1 | `Finance/Reports/Reference/Expense policy.pdf` | 1 KB | 2025-10-25 08:54 |
| D1 | `HR/Policies/Expense policy.pdf` | 1 KB | 2025-07-12 19:42 |
| D2 | `Operations/Facilities/Building A/Evacuation map.png` | 531 B | 2024-12-21 16:30 |
| D2 | `Operations/Safety/Evacuation map - Building A.png` | 531 B | 2025-12-17 08:36 |

Long paths for the sync client:

- `HR/Training/Materials/Leadership Development Program for First Time Supervisors/Cohort Three Session Recordings Transcripts and Facilitator Notes/Module Four Coaching Conversations and Giving Feedback Facilitator Guide.docx` (280 characters)
- `Operations/Projects/Warehouse Expansion/Design and Engineering/Structural Engineering Review Package for the North Mezzanine Extension and Loading Dock Canopy/Consultant Responses and Revised Calculations Following the Second Round of Comments` (292 characters)
- `Operations/Projects/Warehouse Expansion/Design and Engineering/Structural Engineering Review Package for the North Mezzanine Extension and Loading Dock Canopy/Consultant Responses and Revised Calculations Following the Second Round of Comments/Final Issued for Construction Drawings and Specifications Including All Addenda` (372 characters)

Stale files are listed in the issues CSV. Most are under HR/Archive and Finance/Audit.
