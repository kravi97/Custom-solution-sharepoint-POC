# Custom Solution (SharePoint site plugin)

SPFx custom solution you install on a SharePoint site like an app/plugin. Installing it:

1. Activates **Dashboard**, **Timesheet**, and **Invoice** web parts
2. Creates **Timesheets** and **Invoice Entries** lists dynamically on first use
3. Dashboard summarizes hours, projects, invoice totals, status, and recent activity
4. Adds **Document Transfer** on the Client Documents library (move or copy files to Tax, Permanent, Integra, A&A, Uncategorized, or Consulting, with metadata)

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
