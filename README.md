# Custom Solution (SharePoint site plugin)

SPFx custom solution you install on a SharePoint site like an app/plugin. Installing it:

1. Activates **Dashboard**, **Timesheet**, and **Invoice** web parts
2. Creates **Timesheets** and **Invoice Entries** lists dynamically on first use
3. Dashboard summarizes hours, projects, invoice totals, status, and recent activity
4. Adds **Document Transfer** on the Client Documents library (move or copy files to Tax, Permanent, Integra, A&A, Uncategorized, or Consulting, with metadata)
5. Adds an **Invite Client** web part that invites external clients and adds them to a per-site `<SiteName>-Customer` Entra group (needs the Azure Function in `functions/`, see [Invite Client](#invite-client-external-users))

**SPFx version:** 1.24.2 (Heft toolchain, React 18)

**SharePoint REST client:** [PnPjs](https://pnp.github.io/pnpjs/) `@pnp/sp` **4.14.0** (used by the Document Upload command set)

> Full setup commands and prerequisites: see **[SETUP.md](SETUP.md)**.

## Prerequisites

- Node.js 22.14+, 24.x, or 26.x
- SharePoint Online site
- Tenant or site-collection **App Catalog** access
- Global tooling (once per machine):

```bash
npm install -g yo @microsoft/generator-sharepoint@latest @rushstack/heft
```

```bash
npm install
npm start          # local workbench
npm run build      # creates sharepoint/solution/document-upload.sppkg
```

## Install as a site plugin

### 1. Build the package

```bash
cd timesheet
npm install
npm run build
```

Package output: `sharepoint/solution/document-upload.sppkg`

> SPFx 1.24 uses **Heft**, not gulp. `npm run build` replaces:
> `npx gulp bundle --ship` and `npx gulp package-solution --ship`.

### 2. Deploy to App Catalog (PnP command - recommended)

Same pattern as your other projects (`Connect-PnPOnline` + `Add-PnPApp`):

1. Copy config and fill App Catalog URL + Entra app + certificate thumbprint:

```powershell
cd "C:\Custom solution for Sharepoint\timesheet"
Copy-Item .\scripts\deploy.config.ps1.example .\scripts\deploy.config.ps1
notepad .\scripts\deploy.config.ps1
```

2. Build and upload in one step:

```powershell
npm run deploy
```

Or only upload an already-built package:

```powershell
npm run deploy:skip-build
```

Equivalent manual PnP commands:

```powershell
npm run build

Connect-PnPOnline -Url "https://waii.sharepoint.com/sites/apps" `
  -ClientId "<your-client-id>" `
  -Tenant "<your-tenant-id>" `
  -Thumbprint "<your-cert-thumbprint>"

Add-PnPApp -Path ".\sharepoint\solution\document-upload.sppkg" -Publish -Overwrite
```

**Site-level only (recommended):** set `AppCatalogScope = "Site"` and point `AppCatalogUrl` at the site  
(`https://waii.sharepoint.com/sites/ClientMgmtPortal1`). That uses the **site collection App Catalog**, so the package is not published to the whole tenant.

A SharePoint admin must enable the site collection App Catalog once (see below).

### 2b. Deploy manually in the browser (optional)

1. Open the **App Catalog** site.
2. Go to **Apps for SharePoint**.
3. Upload `document-upload.sppkg` and deploy/trust it.

`skipFeatureDeployment` is **false**, so this behaves as a normal site app: you add it to each site where you want it.

**A&A Document Upload button after an update:** SharePoint only registers a command-set button when an app is first added to a site, not when an installed app is updated. To cover that, the Dashboard, Timesheet and Invoice web parts call `src/common/registerDocumentUploadAction.ts`: when a site owner opens a page containing one of them, the button's site custom action is created once (no-op if it already exists or the person cannot manage the site). After deploying a new build, a site owner opens the Home page once, then refreshes the A&A library.

### 3. Add the app to your SharePoint site

1. Open the target site.
2. Go to **Site contents** → **New** → **App** (or **Add an app**).
3. Select **Document Upload**.
4. Wait until installation finishes.

On install, SharePoint activates the solution feature and provisions:

| Asset | Details |
| --- | --- |
| List | **Timesheets** at `Lists/Timesheets` |
| Columns | Work Date, Hours, Project, Notes (+ Title) |
| Content type | Timesheet Entry |
| Web part | **Timesheet** (group: Timesheet Solution) |

### 4. Place the web part on a page

1. Edit a site page (or create a new one, e.g. “Timesheet”).
2. **Add a web part** → find **Timesheet** under **Timesheet Solution**.
3. Publish the page.

Users can now fill **Date / Hours / Project / Notes**; entries are stored in the site’s **Timesheets** list. **Created By** records the submitter.

## What gets provisioned

Defined in `sharepoint/assets/`:

- `elements.xml` - site columns, content type, list instance
- `schema.xml` - Timesheets list views/forms

You do **not** need to create the list manually when installing via the app.

## Local development

```bash
cd timesheet
npm install
npm start
```

Use a SharePoint-hosted workbench or configure `config/serve.json` against your site so list API calls work. For first-time list creation during local testing, either install the package on a test site once, or create a list named **Timesheets** with matching internal column names (`WorkDate`, `Hours`, `Project`, `Notes`).

## Form behavior

- Required: date, hours (greater than 0 and ≤ 24), project
- Optional: notes
- On success: form clears and recent entries refresh
- On failure: SharePoint error is shown (including missing-list guidance)

## PnPjs (`@pnp/sp`)

This solution talks to SharePoint through **PnPjs** (`@pnp/sp` 4.14.0), not through raw REST from the command set.

`npm install` already installs it from `package.json`. The Document Upload list-view command set (`src/extensions/documentUpload/`) uses it to:

- Read the current library, permissions, and current user
- Upload files and apply metadata
- Copy or move documents between libraries (Transfer Documents)

The client is created from the SPFx context:

```ts
import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/files';
import '@pnp/sp/folders';
import '@pnp/sp/items';

const sp = spfi().using(SPFx(this.context));
```

Only the modules you import are bundled. This project also uses `@pnp/sp/fields`, `@pnp/sp/views`, `@pnp/sp/security`, `@pnp/sp/site-users/web`, and `@pnp/sp/site-groups/web`.

The Dashboard, Timesheet, and Invoice web parts use `@microsoft/sp-http` (`SPHttpClient`) instead of PnPjs.

This is not the same as **PnP PowerShell** (`Connect-PnPOnline`, `Add-PnPApp`) used later in this README to upload the `.sppkg` to the App Catalog.

## Document Transfer flow

**Document Transfer** is the list-view command on the **Client Documents** library (`Document` / `Documents` / `Shared Documents` / `Client Documents`). Site collection admins and members of the site **Owners** group see a **Document Transfer** button in the command bar. Everyone else does not.

Uploads on that library use SharePoint’s native **Create / upload**. Metadata is applied later, during Transfer.

Code: `src/extensions/documentUpload/DocumentUploadCommandSet.ts` (button) and `SubmitDocumentDialog.ts` (wizard). SharePoint calls go through `@pnp/sp`.

### Where it runs

| | |
| --- | --- |
| Source library | Client Documents only |
| Destinations | Tax, Permanent, Integra, A&A, Uncategorized, Consulting |
| Hidden from the list | Style Library, Site Assets, Form Templates, Site Pages, and other system libraries, plus the current library |
| Who can transfer | Site collection admin **or** Owners group. The check fails closed (button hidden) if it cannot complete |
| What can be selected | Files only. Folders (`FSObjType = 1`) are skipped |

### End-to-end

```mermaid
flowchart TD
  A[User opens Client Documents] --> B{Site admin or Owner?}
  B -->|No| Z[Transfer button hidden]
  B -->|Yes| C[Document Transfer button on the command bar]
  C --> D{At least one file selected?}
  D -->|No| E[Prompt: select files first]
  D -->|Yes| F[Open Transfer Documents wizard]
  F --> S1[Step 1: pick destination library]
  S1 --> S2[Step 2: Move or Copy]
  S2 --> S3[Step 3: metadata]
  S3 --> S4[Step 4: confirm]
  S4 --> G[Ensure destination columns exist]
  G --> H[For each file: check in if needed, then moveByPath or copyByPath]
  H --> I[Apply Title + metadata on the destination]
  I --> J[Close dialog]
  J --> K[Open the destination library in-page]
```

### Wizard steps

**Step 1 — Select Library**

1. The user ticks one or more files and clicks **Document Transfer**.
2. The dialog lists those files as chips. A chip can be removed if a file was selected by mistake. Folders are never included.
3. PnPjs loads document libraries on the site (`BaseTemplate eq 101`, not hidden), then keeps only the six allowed destinations and drops the current library.
4. The user must pick a destination. **Submit** stays disabled until they do.

**Step 2 — Move / Copy**

- **Move** — file goes to the destination and is removed from Client Documents (`moveByPath`).
- **Copy** — file is duplicated; the original stays (`copyByPath`).

**Step 3 — Metadata**

The same fields as Document Upload: Document Type, Service, Month, Year, Visibility, Source, Project, Notes.

- Service is set to the destination library name and locked (for example Tax → Service = Tax).
- Document Type options are filtered to that library when prefixed types exist (for example `A&A : Financial Statements`).
- Visibility defaults to **Internal**; Source defaults to **Uploaded (to the DMS)**.
- Values already on the selected files are prefilled. If every selected file has the same value, that value is used. If they differ, the field is left blank and a warning lists the conflicting columns.
- Prefixed document types such as `A&A : Financial Statements` are stored as `Financial Statements`.
- Required before Next: Document Type, Year, Document Visibility.

**Step 4 — Confirm**

The user sees the action (Move or Copy), destination, file list, and metadata. They tick the confirmation checkbox, then **Confirm**. Until then the button stays disabled.

### What happens on Confirm

1. Progress overlay shows while files are processed one at a time.
2. Destination metadata columns and the default view are ensured (`ensureLibraryColumnsAndView`).
3. Field values are mapped onto the destination columns (`buildMetadataValues`). Values the destination cannot take are skipped and logged.
4. For each file:
   1. If a file with the same name already exists, the copy is renamed (`name_2.ext`, and so on).
   2. If the source is checked out to the current user, it is checked in first.
   3. **Move:** `moveByPath` with `ShouldBypassSharedLocks`. **Copy:** `copyByPath` with `ResetAuthorAndCreatedOnCopy: false`.
   4. Transient errors (404, timeout, 429, lock, checkout, name conflict) are retried up to four times with backoff.
   5. Metadata (Title from the file name, plus Step 3 fields) is applied with `validateUpdateListItem`. Editor is tried first; if that fails, fields are applied without Editor, then one field at a time. A metadata failure does not undo a successful move or copy.
   6. If the destination file is still checked out, it is checked in.
5. When every file has been attempted, the dialog reports success / partial failure and closes after a short delay.
6. The command set opens the destination library by clicking its left-navigation link so SharePoint swaps the library **inside the page** (no full reload). If that link is missing, or the library has not opened after about 3 seconds, it falls back to a normal `window.location` navigation.

A failed file is logged and skipped; remaining files still run. Metadata is best-effort after the file is already in the destination.

## Invite Client (external users)

The **Invite Client** web part lets a site owner invite a client (name + email) as an external (guest) user.

Day-to-day commands (invite table, groups, deploy, logs): **[docs/invite-client-commands.md](docs/invite-client-commands.md)**.
Pending automation and open items (scoped client permissions): **[docs/pending-automation.md](docs/pending-automation.md)**.

```mermaid
flowchart TD
  M[Owner on a site page] --> WP[Invite Client web part]
  WP -->|AadHttpClient| F1[Function: POST /api/invite]
  F1 -->|Graph POST /invitations| E[Entra sends the invitation email]
  F1 --> TS[(Table Storage: Pending)]
  E --> C[Client accepts]
  T[Timer function, every 5 min] --> TS
  T -->|externalUserState = Accepted| G{Group SiteName-Customer exists?}
  G -->|No| GC[Create security group]
  G -->|Yes| GA[Reuse it]
  GC --> AM[Add guest to group]
  GA --> AM
  AM --> SA[Add group to the site Visitors group]
  SA --> W[Welcome email sent as the owner, with the site link]
  W --> TS2[(Completed)]
```

- **Group name** comes from the site URL: `https://waii.sharepoint.com/sites/ClientMgmtPortal1/...` gives `ClientMgmtPortal1-Customer` (Entra security group). It is created after the first invited person accepts; later invites from the same site only add the user to it.
- **Invitation email** is the standard Microsoft Entra invitation (no mailbox setup). After redeeming, the guest lands on the page the owner invited from.
- **Welcome email** is sent after acceptance, from the mailbox of the owner who submitted the form, and contains that page/site link. Wording: `functions/src/shared/welcomeEmail.ts`.
- **Who sees it:** site collection admins and members of the site Owners group (same rule as Document Transfer). Everyone else sees nothing. Set `ALLOWED_MANAGERS_GROUP_ID` on the Function to enforce the same on the server.
- Existing web parts and Document Transfer are not touched; this adds one web part, the `functions/` backend, and one `webApiPermissionRequests` entry.

Code: `src/webparts/inviteClient/` (web part) and `functions/` (Azure Functions, Node 20+/TypeScript).

### One-time Azure and Entra setup

1. **Function App**: Node 20 or 22, Linux. Enable the **system-assigned managed identity**. Application Insights on.
2. **API app registration** named exactly `ClientInvite-API` (the name in `config/package-solution.json`):
   Expose an API, Application ID URI `api://<client-id>`, add scope `access_as_user` (admins and users can consent).
3. **Easy Auth** on the Function App: Authentication > Add identity provider > Microsoft, use the `ClientInvite-API` registration, tenant only, "Require authentication", HTTP 401 for unauthenticated requests. This is what protects the API.
4. **CORS** on the Function App: allow `https://waii.sharepoint.com`.
5. **Graph application permissions for the managed identity** (admin consent): `User.Invite.All`, `User.Read.All`, `Group.ReadWrite.All`, `Mail.Send`, and `GroupMember.Read.All` if you use `ALLOWED_MANAGERS_GROUP_ID`.

   ```powershell
   Connect-MgGraph -Scopes "AppRoleAssignment.ReadWrite.All","Application.Read.All"
   $mi    = Get-MgServicePrincipal -Filter "displayName eq '<function-app-name>'"
   $graph = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'"
   foreach ($perm in "User.Invite.All","User.Read.All","Group.ReadWrite.All","Mail.Send","GroupMember.Read.All") {
     $role = $graph.AppRoles | Where-Object { $_.Value -eq $perm -and $_.AllowedMemberTypes -contains "Application" }
     New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $mi.Id -PrincipalId $mi.Id `
       -ResourceId $graph.Id -AppRoleId $role.Id
   }
   ```

6. **Limit `Mail.Send`**: by default it allows sending as any mailbox. In Exchange Online create a mail-enabled security group of your managers and restrict the app to it (Application Access Policy or RBAC for Applications).
7. **Tenant settings**: SharePoint external sharing enabled (tenant and the site), and Entra External collaboration settings allow inviting guests.
8. **Let the Function add the group to the site's Visitors group** (an Entra group alone gives no SharePoint access). Do this once for the managed identity, then once per client site:

   ```powershell
   # Once: give the managed identity the Sites.Selected role on SharePoint (not Graph)
   Connect-MgGraph -Scopes "AppRoleAssignment.ReadWrite.All","Application.Read.All"
   $mi = Get-MgServicePrincipal -Filter "displayName eq '<function-app-name>'"
   $spo = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0ff1-ce00-000000000000'"
   $role = $spo.AppRoles | Where-Object { $_.Value -eq "Sites.Selected" }
   New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $mi.Id -PrincipalId $mi.Id -ResourceId $spo.Id -AppRoleId $role.Id

   # Per site (needs a SharePoint/Global admin): allow the identity to manage that site's groups
   Connect-PnPOnline -Url "https://waii-admin.sharepoint.com" -Interactive
   Grant-PnPAzureADAppSitePermission -AppId "<managed identity application (client) id>" `
     -DisplayName "<function-app-name>" `
     -Site "https://waii.sharepoint.com/sites/ClientMgmtPortal1" -Permissions FullControl
   ```

   Replace `waii-admin` with your tenant's SharePoint admin host. If this step is missing for a site, the invite stays "Awaiting acceptance" and later shows Failed with the SharePoint error in the Function logs. No welcome email is sent until the group has site access, so clients never get a login link they cannot use. Set `GRANT_SITE_ACCESS=false` to skip this step and grant access yourself.

### Function app settings

| Setting | Purpose |
| --- | --- |
| `ALLOWED_SHAREPOINT_HOST` | Required. `waii.sharepoint.com`. Site URLs on other hosts are rejected. |
| `ALLOWED_MANAGERS_GROUP_ID` | Optional but recommended. Entra group object id of people allowed to call the API. |
| `FALLBACK_SENDER_UPN` | Optional. Mailbox used for the welcome email if the owner's mailbox cannot send. |
| `GRANT_SITE_ACCESS` | Optional, default `true`. Adds the Entra group to the site's Visitors group after acceptance. `false` skips it. |
| `SITE_ACCESS_LEVEL` | Optional, default `visitors` (read). Use `members` for edit access. |
| `LANDING_PAGE_PATH` | Optional, default `/SitePages/Invoices-and-documents.aspx`. Page of each client site that the invitation redirects to after acceptance and that the welcome email links to. Set it to an empty value to use the page the manager invited from instead. |
| `PENDING_EXPIRY_DAYS` | Optional, default 30. Pending invites older than this become Expired. |
| `MAX_ATTEMPTS` | Optional, default 5. After this many failures an invite becomes Failed. |
| `AzureWebJobsStorage` | Already set on the Function App. Invite state is stored in the `ClientInvites` table of that storage account. |

### Build and deploy the Function

```powershell
cd functions
npm install
npm run build
func azure functionapp publish <function-app-name>
```

Local run: copy `functions/local.settings.json.example` to `local.settings.json`, fill it in, start Azurite, run `npm start`. Locally the caller comes from the `DEV_USER_*` settings; Graph calls use your `az login` identity.

### Connect the web part

1. `npm run build`, upload the `.sppkg` to the App Catalog, and update the app on the site.
2. SharePoint admin center > Advanced > **API access**: approve `ClientInvite-API` / `access_as_user`.
3. Edit the page (for example `Invoices-and-documents.aspx`), add **Invite Client** under **Custom Solution**, open its properties and enter:
   - **API base URL**: `https://<function-app-name>.azurewebsites.net`
   - **API application ID URI**: `api://<client-id>`
4. Publish the page.

### Checks after setup

1. Invite a test address from `ClientMgmtPortal1`; the invitation email arrives and the row shows "Awaiting acceptance".
2. Accept the invitation. Within about 5 minutes the group `ClientMgmtPortal1-Customer` exists, the guest is a member, the welcome email arrives from the owner, and the row shows Completed.
3. Invite a second person from the same site: the same group is reused.
4. Invite from another site: a new `<OtherSite>-Customer` group is created.

## Project layout

```
timesheet/
  config/package-solution.json          # App/plugin package metadata
  sharepoint/assets/elements.xml        # Columns + content type + list
  sharepoint/assets/schema.xml          # List schema
  sharepoint/solution/document-upload.sppkg   # Deployable plugin package
  src/extensions/documentUpload/        # Document Upload + Transfer Documents (PnPjs)
  src/webparts/timesheet/
    TimesheetWebPart.ts
    components/Timesheet.tsx
    services/TimesheetService.ts        # SPHttpClient, not PnPjs
```

## Upgrade

After changing assets or code, bump `solution.version` and the feature `version` in `config/package-solution.json`, rebuild, then upload the new `.sppkg` to the App Catalog and update the app on the site.

## References

- [Provision SharePoint assets with your solution package](https://learn.microsoft.com/sharepoint/dev/spfx/toolchain/provision-sharepoint-assets)
- [Set up your SPFx development environment](https://learn.microsoft.com/sharepoint/dev/spfx/set-up-your-development-environment)
- [PnPjs `@pnp/sp` (v4)](https://pnp.github.io/pnpjs/sp/)
- [PnPjs in SPFx](https://pnp.github.io/pnpjs/getting-started/#in-sharepoint-framework)
