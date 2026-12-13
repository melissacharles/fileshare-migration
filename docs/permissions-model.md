# Permissions model

How access should work on the department sites once people use them. This is a design. It isn't applied in the trial tenant: there are no real department users, so each site still has only its default Owners, Members and Visitors groups, and I'm the owner of every site. None of the scripts set permissions.

## Principles

- **The site is the boundary.** Each department has its own site, and access is granted on the site, not on folders or files. Breaking inheritance on folders is what makes file share permissions hard to follow, and the point of the move is to stop doing that.
- **Groups, not people.** Access goes to Microsoft Entra security groups (or Microsoft 365 groups where they already exist), added to the site's SharePoint groups. Joiners and leavers are then handled in one place.
- **The hub doesn't grant access.** Joining a site to the Departments hub shares navigation and search scope, not permissions. People only see hub content they already have access to.
- **The migration account isn't a member.** Migration runs as a SharePoint admin, which shows as Modified By on every migrated file. That account gets no ongoing role in the sites.

## Roles

| Role | Who | Departments hub | Own department site | Other department sites |
|---|---|---|---|---|
| Platform admin | IT (me in this project) | Owner | Owner (site admin) | Owner (site admin) |
| Department owner | The person who signs off the mapping | Visitor | Owner | none |
| Department member | Staff in the department | Visitor | Member (edit) | none, except where listed below |
| Everyone else | All staff | Visitor | none | none, except where listed below |

## Per department

| Site | Owners | Members | Visitors | Exceptions |
|---|---|---|---|---|
| Finance | Finance owner, IT | Finance staff | none | **Audit** library: members read only. **Budgets**: department heads read access, so budget holders can see their own budgets |
| HR | HR owner, IT | HR staff | none | **Policies** and **Templates**: everyone read. These are company-wide documents. The other HR libraries hold personal data and stay HR only |
| Operations | Operations owner, IT | Operations staff | All staff | **Safety**: everyone read, so procedures and evacuation maps are easy to find |

Exceptions are set at the library level only, never on folders or files.

## From the file share

On the share, access is usually set by NTFS groups per folder. In the plan phase:

1. Export the share's permissions (for example with `Get-Acl` on Windows) and list the groups on each top-level folder.
2. Match each group to a role above. A group that only had access to one subfolder is a sign that folder needs its own library, or that the access isn't needed any more.
3. Leave out individual user entries on the share. They become group memberships or go away.

The SharePoint Migration Tool and Migration Manager can copy file share permissions across. This kit doesn't, on purpose: copying the share's permissions would also copy its exceptions. See [decision 0001](decisions/0001-pnp-powershell-on-a-mac.md).

## Check before cut-over

- Each department site has the right Owners and Members groups, and no individual users except the site admins.
- Library exceptions match the table above.
- External sharing on the department sites is off unless the department needs it. HR stays off.
- Someone outside the department can't open the site, checked by signing in as a test user.
