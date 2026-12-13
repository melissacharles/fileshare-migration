# File share migration kit

A repeatable kit for moving a department file share into SharePoint Online: take an inventory of the share, map folders to sites and libraries, build the target structure, migrate with metadata, and check the result.

I'm building it against a Microsoft 365 trial tenant with a generated sample share (Finance, HR and Operations). Everything in it is sample data.

## Status

This is a work in progress. The table shows what's built so far.

| Step | What it covers | Status |
|---|---|---|
| Setup | Repo layout, target site config | Done |
| Sample share and inventory | `New-SampleShare.ps1`, `Get-ShareInventory.ps1` | Not started |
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

## Requirements

- PowerShell 7
- PnP.PowerShell 3.x, with an Entra app registration for interactive sign-in that has the delegated SharePoint permission `AllSites.FullControl`
- SharePoint admin rights in the tenant, to register the hub site

The generated share (`sample-share/`) and run output (`output/`) are not committed.
