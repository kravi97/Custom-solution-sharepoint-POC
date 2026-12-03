# Project setup

Setup guide for the Timesheet SPFx custom solution (SharePoint Online site plugin).

## Prerequisites

| Requirement | Details |
| --- | --- |
| Node.js | **22.14+**, or **24.x**, or **26.x** (SPFx 1.24) |
| npm | Comes with Node.js |
| SharePoint Online | Site where the app will be installed |
| App Catalog | Tenant **or** site-collection App Catalog + permission to upload apps |
| Git (optional) | To clone from GitHub |
| PnP.PowerShell (optional) | Only if you use `npm run deploy` |

### Install Node.js

Download LTS from [nodejs.org](https://nodejs.org/) and confirm:

```powershell
node --version
npm --version
```

### Install SPFx global tools (once per machine)

```powershell
npm install -g yo @microsoft/generator-sharepoint@latest @rushstack/heft
```

### Optional: PnP PowerShell (for command-line deploy)

```powershell
Install-Module PnP.PowerShell -Scope CurrentUser -Force
```

## Clone and install

```powershell
git clone <YOUR_GITHUB_REPO_URL>
cd timesheet
npm install
```

## Local development

Point the workbench at your site in `config/serve.json` (already set for ClientMgmtPortal1), then:

```powershell
npm start
```

This opens the SharePoint workbench so you can test the web part against the real site.

## Build the package

```powershell
npm run build
```

Output:

```text
sharepoint/solution/timesheet.sppkg
```

> SPFx 1.24 uses **Heft**, not gulp.  
> `npm run build` replaces `gulp bundle --ship` + `gulp package-solution --ship`.

## Deploy to SharePoint

### Option A — Manual (browser)

1. Upload `sharepoint/solution/timesheet.sppkg` to the App Catalog → Deploy  
2. On the site: **Site contents** → **New** → **App** → **Timesheet Custom Solution**  
3. Create or edit a **Site Page** → add the **Timesheet** web part → Publish  
4. Add that page to left navigation if needed  

### Option B — PnP script

```powershell
Copy-Item .\scripts\deploy.config.ps1.example .\scripts\deploy.config.ps1
notepad .\scripts\deploy.config.ps1
```

Fill in App Catalog URL, ClientId, TenantId, Thumbprint, then:

```powershell
npm run deploy
```

For site-level only:

```powershell
$AppCatalogUrl = "https://waii.sharepoint.com/sites/ClientMgmtPortal1"
$AppCatalogScope = "Site"
```

## After code changes

1. Bump versions in `config/package-solution.json` (`solution.version` and feature `version`)  
2. `npm run build`  
3. Re-upload `.sppkg` (or `npm run deploy`)  
4. Update the app on the site if prompted  
5. Hard refresh the page (`Ctrl + F5`)  

## Useful commands

| Command | Purpose |
| --- | --- |
| `npm install` | Install dependencies |
| `npm start` | Local workbench |
| `npm run build` | Production build + `.sppkg` |
| `npm run clean` | Clean build output |
| `npm run deploy` | Build + upload via PnP |
| `npm run deploy:skip-build` | Upload existing `.sppkg` only |

## Notes

- Put the web part on a **Site Page** (`/SitePages/...`), not inside a Document Library.  
- Entries are stored in the **Timesheets** list.  
- Do not commit `scripts/deploy.config.ps1` (it can contain secrets). Use the `.example` file.  
