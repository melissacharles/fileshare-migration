# 0002. Create the columns and content type on each site by script

**Status:** Accepted

## Context

Every department site needs the same four columns (Department, Document Type, Retain Until, Source Path) and the same Department Document content type. Two ways to do that:

- **Content type gallery** in the SharePoint admin center. Content types published from there are available to every site in the tenant. Publishing isn't instant, and a change to a published content type reaches every site that uses it.
- **Per site, by script.** `Set-TargetStructure.ps1` creates the columns and content type on each department site from `config/sites.json`.

## Decision

Per site, by script. The column IDs and the content type ID are fixed in `config/sites.json`, so they're identical on every site and anything that queries them (search, views, a future script) sees one definition.

## Consequences

- A new department gets the same setup in the same run that creates its site, with nothing to wait for.
- A new choice in the config (for example a new department in the Department column) is added on the next run. Choices are never removed, so existing values stay valid.
- The setup lives in the repo, not in tenant settings, so it's reviewed like code.
- Changing a column in a way the script doesn't handle (a new type, a removed choice) has to be done on every site. With a few sites that's acceptable. With dozens, the content type gallery would be the better choice, and the script would only add the published content type to the libraries.
