<#
.SYNOPSIS
  Builds the Custom Solution SPFx package (Heft) and uploads it to the SharePoint App Catalog with PnP.

.DESCRIPTION
  This project uses SPFx 1.24 + Heft, so build replaces:
    npx gulp bundle --ship
    npx gulp package-solution --ship

  Upload matches your existing pattern:
    Connect-PnPOnline ... -ClientId ... -Tenant ... -Thumbprint ...
    Add-PnPApp -Path "...sppkg" -Publish -Overwrite

.EXAMPLE
  .\scripts\Deploy-ToSharePoint.ps1

.EXAMPLE
  .\scripts\Deploy-ToSharePoint.ps1 -SkipBuild
#>
[CmdletBinding()]
param(
  [string]$AppCatalogUrl,
  [string]$ClientId,
  [string]$TenantId,
  [string]$Thumbprint,
  [ValidateSet("Tenant", "Site")]
  [string]$AppCatalogScope,
  [switch]$SkipBuild
)

$ErrorActionPreference = "Stop"
$projectRoot = Split-Path -Parent $PSScriptRoot
Set-Location $projectRoot

# Load local config if present (copy from deploy.config.ps1.example)
$configPath = Join-Path $PSScriptRoot "deploy.config.ps1"
$config = @{
  AppCatalogUrl   = $null
  ClientId        = $null
  TenantId        = $null
  Thumbprint      = $null
  AppCatalogScope = "Tenant"
}

if (Test-Path $configPath) {
  . $configPath
  $config.AppCatalogUrl = $AppCatalogUrl
  $config.ClientId = $ClientId
  $config.TenantId = $TenantId
  $config.Thumbprint = $Thumbprint
  if ($AppCatalogScope) { $config.AppCatalogScope = $AppCatalogScope }
}

# Explicit parameters override config file
if ($PSBoundParameters.ContainsKey("AppCatalogUrl")) { $config.AppCatalogUrl = $PSBoundParameters["AppCatalogUrl"] }
if ($PSBoundParameters.ContainsKey("ClientId")) { $config.ClientId = $PSBoundParameters["ClientId"] }
if ($PSBoundParameters.ContainsKey("TenantId")) { $config.TenantId = $PSBoundParameters["TenantId"] }
if ($PSBoundParameters.ContainsKey("Thumbprint")) { $config.Thumbprint = $PSBoundParameters["Thumbprint"] }
if ($PSBoundParameters.ContainsKey("AppCatalogScope")) { $config.AppCatalogScope = $PSBoundParameters["AppCatalogScope"] }

foreach ($key in @("AppCatalogUrl", "ClientId", "TenantId", "Thumbprint")) {
  if ([string]::IsNullOrWhiteSpace($config[$key])) {
    throw "$key is required. Copy scripts/deploy.config.ps1.example to scripts/deploy.config.ps1 and fill values, or pass -$key."
  }
}

$packagePath = Join-Path $projectRoot "sharepoint\solution\document-upload.sppkg"

Write-Host "=== Custom Solution SPFx deploy ===" -ForegroundColor Cyan
Write-Host "Project : $projectRoot"
Write-Host "Catalog : $($config.AppCatalogUrl) ($($config.AppCatalogScope))"
Write-Host "Package : $packagePath"

if (-not $SkipBuild) {
  Write-Host "`n[1/2] Building package (Heft production)..." -ForegroundColor Yellow
  npm run build
  if ($LASTEXITCODE -ne 0) {
    throw "Build failed with exit code $LASTEXITCODE"
  }
}
else {
  Write-Host "`n[1/2] Skipping build (-SkipBuild)" -ForegroundColor Yellow
}

if (-not (Test-Path $packagePath)) {
  throw "Package not found: $packagePath. Run without -SkipBuild first."
}

if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
  Write-Host "Installing PnP.PowerShell for current user..." -ForegroundColor Yellow
  Install-Module PnP.PowerShell -Scope CurrentUser -Force -AllowClobber
}

Import-Module PnP.PowerShell -ErrorAction Stop

Write-Host "`n[2/2] Connecting and uploading to App Catalog..." -ForegroundColor Yellow
Connect-PnPOnline -Url $config.AppCatalogUrl -ClientId $config.ClientId -Tenant $config.TenantId -Thumbprint $config.Thumbprint

try {
  Add-PnPApp -Path $packagePath -Scope $config.AppCatalogScope -Publish -Overwrite
  Write-Host "`nDeployed successfully (scope: $($config.AppCatalogScope))." -ForegroundColor Green
  if ($config.AppCatalogScope -eq "Site") {
    Write-Host "Site-level package uploaded. On the site: Site contents -> New -> App -> add Document Upload." -ForegroundColor Green
  }
  else {
    Write-Host "Next: on the target site add/update the app from Site contents if needed." -ForegroundColor Green
  }
}
finally {
  Disconnect-PnPOnline -ErrorAction SilentlyContinue
}
