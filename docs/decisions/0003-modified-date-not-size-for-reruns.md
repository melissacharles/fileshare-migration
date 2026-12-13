# 0003. Use the modified date, not the size, to tell whether a file needs uploading again

**Status:** Accepted (changed during the Finance migration)

## Context

The migration has to be safe to rerun: only files that are new, changed at the source, or left half done should be uploaded. My first version treated a file as already migrated when SharePoint had a file at the same path with the same Source Path and the same size.

On the second Finance run, all 97 Word and Excel files were uploaded again while every PDF, CSV and text file matched. SharePoint writes column values into an Office file's properties when it stores it, so the stored file is never the same size as the source. In the validation run, the Office files were 1.6 MB larger in total than on the share.

## Decision

A file is already migrated when its Source Path matches and its Modified date in SharePoint matches the source's last-modified date, within 2 seconds. The script sets Modified to that date itself on every upload, and reads it back afterwards to make sure it stuck.

The validation compares sizes for non-Office files only. For Office files it compares count, Modified date and metadata, and reports the size difference for information.

## Consequences

- Reruns upload nothing when nothing changed. The 17:37 Finance run and the 18:12 full run confirmed it.
- A file edited at the source gets a new last-modified date and is uploaded again (edge case test 2).
- A file whose content changed but whose last-modified date was set back to the old value wouldn't be noticed. That's unlikely on a share, where people save files rather than set dates.
- The check depends on SharePoint keeping the date the script sets. During the Finance runs that went wrong twice: once SharePoint was still processing a new file and rejected the update, and once a date moved after it was set. The script now retries and checks, and the [test log](../test-log.md) has the details.
