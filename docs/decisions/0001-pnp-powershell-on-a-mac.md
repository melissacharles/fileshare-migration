# 0001. Migrate with PnP PowerShell, not the SharePoint Migration Tool or Migration Manager

**Status:** Accepted

## Context

Microsoft has two free tools for moving file shares into SharePoint Online:

- **SharePoint Migration Tool (SPMT).** A desktop app (with PowerShell cmdlets) for file shares and SharePoint Server. It runs on Windows 10 or Windows Server, and Microsoft recommends 16 GB of RAM and a fast disk. It can keep file share permissions and versions, skip invalid file names, and run incremental passes.
- **Migration Manager.** Part of the SharePoint admin center. You install agents on one or more Windows computers or VMs that can reach the share, then create and monitor migration tasks centrally. It handles many shares in parallel and reports on every task.

I build on a Mac, and neither tool runs on macOS. I also wanted the migration to put files into my own content type with metadata from a mapping file. Microsoft's FAQ says Migration Manager puts migrated files into the library with the default Document content type, whatever the library is set up with.

## Decision

The kit migrates with PnP PowerShell (`Add-PnPFile` and `Set-PnPListItem`), driven by `config/mapping.csv`. It runs anywhere PowerShell 7 runs, including macOS.

## Consequences

What this gives me:

- One script per phase, all in the repo, that I can read, test and rerun.
- Metadata set during the migration: Department, Document Type, Retain Until and Source Path, plus the original modified date.
- My own rules for names, skips, stale files and reruns, written down and tested (see [test-log.md](../test-log.md)).

What it doesn't do, which SPMT and Migration Manager do:

- **Scale.** Files go up one at a time. Fine for a few thousand files, too slow for terabytes. Both Microsoft tools use the Migration API, which moves data in bulk through Azure storage.
- **Permissions.** The kit doesn't copy file share permissions. Here that's on purpose (see [permissions-model.md](../permissions-model.md)), but it is a gap if a department needs its existing access kept.
- **Versions.** Only the current file is migrated, not earlier versions.
- **Large files.** I didn't test them. Every sample file is under 11 KB, so how the upload behaves with files in the hundreds of MB is unknown.
- **Author.** Modified By is the account that ran the migration, not the person who last changed the file on the share.

## When I'd use the Microsoft tools instead

| Situation | Tool |
|---|---|
| A real migration of more than a few GB, or many shares | Migration Manager, with agents near the shares |
| One or two shares, run by one person on a Windows PC | SPMT |
| Permissions or version history have to come across | SPMT or Migration Manager |
| Small share, metadata matters, done from a Mac | This kit |

The parts of the kit that don't upload still apply with either tool: the inventory, the mapping (as a planning document), the target structure, and the validation, which checks SharePoint against the share no matter how the files got there. With Migration Manager, the content type and metadata would have to be set after the migration, for example with a script that reads the mapping and updates the migrated files.
