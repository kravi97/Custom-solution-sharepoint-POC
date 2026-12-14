# Invite Client: pending automation and open items

Status of the Invite Client solution and what is still manual or not yet built.

## What already works (automatic)

1. Manager sends an invitation from the Invite Client web part (name + email).
2. Microsoft sends the invitation email. After accepting, the client lands on
   `<site>/SitePages/Invoices-and-documents.aspx`.
3. A timer function (every 5 minutes) finds accepted invites, creates the Entra security group
   `<SiteName>-Customer` if needed, and adds the client to it.
4. A welcome email is sent from the manager's mailbox with the same landing page link.

## Requirement clarified: scoped permission, not whole-site access

The `<SiteName>-Customer` group is for the client-facing portal. Clients must get **limited access (Contribute) only on the
items the portal needs**, shown in the Invoices and Documents page. They must **not** get access to the whole site.

### Current state (a gap to close)

- `ClientMgmtPortal1-Customer` was added by hand to the site and **Check Permissions shows Contribute on the whole site**
  through that group. This is broader than intended.
- `GRANT_SITE_ACCESS` is `false`, so the function does not touch SharePoint permissions. Every new client site needs the
  same manual step today.

### Target behaviour

After a client is added to the Entra group, the function sets up permissions on the site automatically:

| Item | Role for `<SiteName>-Customer` | Why |
| --- | --- | --- |
| `SitePages/Invoices-and-documents.aspx` (the landing page) | Read | Client can open the page |
| Invoices and documents library | Client Contributor (Contribute without delete) | Client can view, add and edit documents |
| Invoice Entries list | Client Contributor | The Invoice web part on the landing page reads and writes it |
| Everything else (home page, other libraries, Timesheets, settings) | No access | Not part of the client portal |

How it works in SharePoint:

1. Resolve the Entra group in SharePoint (`ensureuser` with `c:0t.c|tenant|<group object id>`).
2. For each item above: if it still inherits permissions, break inheritance and **keep** the existing permissions
   (`breakroleinheritance(copyRoleAssignments=true, clearSubscopes=false)`), so owners, members and visitors keep their access.
3. Add the group with the role (`roleassignments/addroleassignment`).
4. SharePoint adds Limited Access on the parent site and library automatically so the client can reach those items.
5. Record that it was done for the site so it is not repeated. The step is safe to repeat.

The list of items and roles is a Function App setting, so a new client site works without code changes. Proposed format:

```json
[
  { "type": "item", "library": "SitePages", "file": "Invoices-and-documents.aspx", "role": "Read" },
  { "type": "list", "title": "Invoices and documents", "role": "Client Contributor" },
  { "type": "list", "title": "Invoice Entries", "role": "Client Contributor" }
]
```

## Pending items

| # | Item | Notes | Owner |
| --- | --- | --- | --- |
| 1 | Give the function an identity SharePoint accepts | A client secret is rejected by SharePoint's API. Use a managed identity (recommended) or a certificate. Then set `GRANT_SITE_ACCESS=true` | Admin + code |
| 2 | Scoped permission step (table above) | Replaces "add group to Visitors/Members". New code in `functions/src/shared/sharepoint.ts` and a setting for the item list | Code |
| 3 | Per-site one-time admin grant | `Grant-PnPAzureADAppSitePermission` with FullControl for the function's identity on each client site. Needed so the function may change permissions | Admin |
| 4 | Remove the whole-site Contribute entry for `ClientMgmtPortal1-Customer` | Do after item 2 is working so the group ends up with scoped access only | Admin |
| 5 | Make Invoice, Dashboard and Timesheet web parts safe for client users | These web parts try to create lists and columns when they load. A user without manage rights gets "Access is denied". They should only read and write items | Code |
| 6 | Home page and navigation for clients | Clients with scoped access still see links to areas they cannot open. Decide whether to security-trim the navigation or use a dedicated client page | Decision |
| 7 | Backfill existing clients | Reset the access flag for already completed invites, so they get the scoped permission too | Code |
| 8 | Test each new client site end to end | See test cases below | You |

## Other open items (security and housekeeping)

- Rotate the client secret that was shared in chat. Store the new one only in Function App settings or Key Vault.
- Restrict `Mail.Send` to the managers group in Exchange (Application Access Policy or RBAC for Applications).
- Set `ALLOWED_MANAGERS_GROUP_ID` so only managers can call the API.
- Reject the stray `Microsoft Graph / User.Invite.All` request from "Document Upload" in SharePoint admin center, API access.
- Update the package short and long description to mention Invite Client.
- Commit and push the latest changes on `users/ravindra/task/client-invite` and raise the pull request.
- Decide between a client secret and a managed identity for the Function's Graph calls (the managed identity needs no secret).

## Decisions made

1. Items used by the client page: the **Invoices and documents** library (Contribute). The landing page itself gets Read.
2. Clients **cannot delete** items. Standard Contribute includes delete, so a custom permission level is needed
   (for example "Client Contributor": a copy of Contribute without Delete Items and Delete Versions). The function creates
   it once per site if it does not exist, then uses it instead of Contribute.
3. Clients see **only the landing page**. The home page and other links must be hidden or blocked (item 6).

4. **Invoice Entries list** also gets the same access (Client Contributor). The Invoice web part on the landing page reads
   and writes that list, so without it the invoices section shows "Access is denied". If you later want standard
   Contribute (with delete) on it, change the role in the setting.
5. **Identity for the function: managed identity** (recommended). No secret or certificate to store or rotate.
   Short setup: turn on the identity, grant it `Sites.Selected` on SharePoint, run one grant command per client site.
   If SharePoint rejects the managed identity token for this call (not tested yet), switch to a certificate on the
   existing app registration. Only the credential code changes.
   Not chosen: "manager adds the group from the web part". It only runs when an owner opens the page, so a client can wait
   for access.

**Code status (implemented):** scoped grant + Client Contributor + own-items-only (`ReadSecurity`/`WriteSecurity=2`)
live in `functions/src/shared/sharepoint.ts`. Default `SITE_ACCESS_MODE=scoped`. Hourly timer
`syncCustomerPortalAccess` re-applies for existing Completed sites. Set `GRANT_SITE_ACCESS=true` and ensure the
Function identity has FullControl on each client site. Legacy whole-site Visitors/Members: `SITE_ACCESS_MODE=site`.

## How the Entra group is added in SharePoint

The Entra security group is not a SharePoint group. SharePoint does not know it until something resolves it on the site.
The function does this with the SharePoint REST API, as the identity from item 1:

1. **Resolve the Entra group on the site.**
   `POST {site}/_api/web/ensureuser` with `{ "logonName": "c:0t.c|tenant|<Entra group object id>" }`.
   `c:0t.c|tenant|` is how SharePoint names an Entra security group. SharePoint adds an entry for the group in the site's
   hidden user list and returns its numeric principal id. If the entry exists, it returns the existing one.
2. **Find the permission level to give.**
   `GET {site}/_api/web/roledefinitions/getbyname('Client Contributor')` (created once per site if missing, as a copy of
   Contribute without Delete Items and Delete Versions). The landing page uses the built-in `Read`.
3. **Make sure the item has its own permissions.**
   Read `HasUniqueRoleAssignments` on the library, the list and the page. If it is false, call
   `breakroleinheritance(copyRoleAssignments=true, clearSubscopes=false)`. Copying keeps owners, members and visitors
   with their current access. No one loses access.
4. **Assign the role to the group on each item.**
   `POST .../roleassignments/addroleassignment(principalid=<id from step 1>, roledefid=<id from step 2>)`
   on the Invoices and documents library, the Invoice Entries list and the landing page.
5. SharePoint adds **Limited Access** for the group on the site and parent library automatically, which is what lets the
   client reach those items. It does not give access to anything else.

Important points:

- The Entra group is assigned permissions **directly on those items**. It is not placed inside the site's Visitors, Members
  or Owners group, so it does not get site-wide access.
- Individual clients are **not** added in SharePoint. SharePoint reads their membership of the Entra group when they sign
  in. Adding a client to the Entra group is enough.
- An alternative is to create one SharePoint group per site (for example "Client Portal"), put the Entra group inside it
  (`sitegroups/getbyid(<id>)/users` with the same login name), and give that SharePoint group the roles. It gives one place
  in the SharePoint UI to see client access, at the cost of one more object to create. Direct assignment is the plan for now.
- Every step is safe to run again.
- The identity needs FullControl on the site for these calls (the per-site grant in item 3).

## Test cases once item 2 is built

1. New client on `ClientMgmtPortal1`: after the welcome email, they can open the landing page, see invoices, add an invoice.
2. The same client cannot open other libraries (for example Tax) or site settings.
3. Second client on the same site: reuses the group and gets the same access.
4. A client on a second site gets that site's group and scoped access there.
5. Owners and members of the site keep their existing access to the items that now have unique permissions.
6. Running the step twice does nothing the second time (no duplicate entries, no errors).

## Related files

- `functions/src/shared/sharepoint.ts`: current group to Visitors step (to be replaced)
- `functions/src/functions/processAcceptedInvites.ts`: where it runs
- `docs/invite-client-commands.md`: daily commands
- `README.md`, section "Invite Client (external users)": setup
