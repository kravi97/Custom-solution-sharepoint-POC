# Custom Solution (SharePoint site plugin)

SPFx custom solution you install on a SharePoint site like an app/plugin. Installing it:

1. Activates **Dashboard**, **Timesheet**, and **Invoice** web parts
2. Creates **Timesheets** and **Invoice Entries** lists dynamically on first use
3. Dashboard summarizes hours, projects, invoice totals, status, and recent activity

**SPFx version:** 1.24.2 (Heft toolchain, React 18)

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

### 2. Deploy to App Catalog (PnP command — recommended)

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

- `elements.xml` — site columns, content type, list instance
- `schema.xml` — Timesheets list views/forms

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

## Project layout

```
timesheet/
  config/package-solution.json          # App/plugin package metadata
  sharepoint/assets/elements.xml        # Columns + content type + list
  sharepoint/assets/schema.xml          # List schema
  sharepoint/solution/document-upload.sppkg   # Deployable plugin package
  src/webparts/timesheet/
    TimesheetWebPart.ts
    components/Timesheet.tsx
    services/TimesheetService.ts
```

## Upgrade

After changing assets or code, bump `solution.version` and the feature `version` in `config/package-solution.json`, rebuild, then upload the new `.sppkg` to the App Catalog and update the app on the site.

## References

- [Provision SharePoint assets with your solution package](https://learn.microsoft.com/sharepoint/dev/spfx/toolchain/provision-sharepoint-assets)
- [Set up your SPFx development environment](https://learn.microsoft.com/sharepoint/dev/spfx/set-up-your-development-environment)
