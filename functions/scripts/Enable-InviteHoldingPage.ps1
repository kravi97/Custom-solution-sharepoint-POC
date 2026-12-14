<#
.SYNOPSIS
  Turns on the post-Accept holding page so new guests do not hit "You need access".

.DESCRIPTION
  Why: a brand-new guest who opens SharePoint within a few minutes of being created is
  denied ("You need access") because SharePoint does not see the new Entra group membership
  yet, and it remembers that answer for the browser session. Logging in again later works.

  With the holding page on, Accept redirects to /api/inviteAccepted, which waits until
  INVITE_ACCESS_WAIT_SECONDS (default 300) have passed since the invite was sent, then
  forwards to the SharePoint portal. Clients who accept later go straight through.

  Steps:
    1) Excludes /api/inviteAccepted from Easy Auth (globalValidation.excludedPaths).
       The older scripts wrote login.excludedPaths, which App Service ignores.
    2) Sets INVITE_HOLDING_PAGE=true.
    3) Removes INVITE_REDEEM_LANDING_URL if it points at /api/inviteAccepted
       (an override would bypass the holding page).
    4) Checks the page answers 200 without sign-in.

  Only /api/inviteAccepted becomes anonymous. It shows a static page and only forwards to
  the ALLOWED_SHAREPOINT_HOST. All other endpoints keep requiring sign-in.

  Undo: set INVITE_HOLDING_PAGE=false (invites then redirect straight to SharePoint again).

  Runs automatically as part of `npm run deploy`. Safe to run on every deploy: settings that
  are already correct are left alone, so the app is not restarted for nothing.
  After running: send a NEW invite (old Accept links keep their old redirect).
#>

param(
  [string] $SubscriptionId = 'daa715d2-90cc-4bb3-9bf7-a3a50754e942',
  [string] $ResourceGroup = 'CCH-POC',
  [string] $FunctionApp = 'func-client-invite-poc',
  [int] $WaitSeconds = 300
)

$ErrorActionPreference = 'Stop'
az account set --subscription $SubscriptionId

# --- 1) Easy Auth exclusion ---
Write-Host "[1/4] Excluding /api/inviteAccepted from Easy Auth..." -ForegroundColor Yellow
$uri = "https://management.azure.com/subscriptions/$SubscriptionId/resourceGroups/$ResourceGroup/providers/Microsoft.Web/sites/$FunctionApp/config/authsettingsV2?api-version=2022-03-01"
$auth = az rest --method get --uri $uri | ConvertFrom-Json
if (-not $auth.properties) { throw "Could not read authsettingsV2 for $FunctionApp." }
if (-not $auth.properties.globalValidation) {
  $auth.properties | Add-Member -NotePropertyName globalValidation -NotePropertyValue ([pscustomobject]@{}) -Force
}
$excluded = @()
if ($auth.properties.globalValidation.excludedPaths) { $excluded = @($auth.properties.globalValidation.excludedPaths) }
if ($excluded -contains '/api/inviteAccepted') {
  Write-Host "  Already excluded. No change." -ForegroundColor Green
} else {
  $excluded += '/api/inviteAccepted'
  $auth.properties.globalValidation | Add-Member -NotePropertyName excludedPaths -NotePropertyValue $excluded -Force
  $tmp = [System.IO.Path]::GetTempFileName() + '.json'
  @{ properties = $auth.properties } | ConvertTo-Json -Depth 40 | Set-Content -Path $tmp -Encoding utf8
  az rest --method put --uri $uri --body "@$tmp" | Out-Null
  Remove-Item $tmp -Force
  Write-Host "  globalValidation.excludedPaths = $($excluded -join ', ')" -ForegroundColor Green
}

# --- 2) + 3) App settings (only written when different, to avoid needless app restarts) ---
$settings = az functionapp config appsettings list -g $ResourceGroup -n $FunctionApp -o json | ConvertFrom-Json
function Get-Setting([string] $name) { ($settings | Where-Object { $_.name -eq $name }).value }

Write-Host "[2/4] Checking INVITE_HOLDING_PAGE=true, INVITE_ACCESS_WAIT_SECONDS=$WaitSeconds..." -ForegroundColor Yellow
if ((Get-Setting 'INVITE_HOLDING_PAGE') -eq 'true' -and (Get-Setting 'INVITE_ACCESS_WAIT_SECONDS') -eq "$WaitSeconds") {
  Write-Host "  Already set. No change." -ForegroundColor Green
} else {
  az functionapp config appsettings set -g $ResourceGroup -n $FunctionApp --settings "INVITE_HOLDING_PAGE=true" "INVITE_ACCESS_WAIT_SECONDS=$WaitSeconds" | Out-Null
  Write-Host "  Set." -ForegroundColor Green
}

Write-Host "[3/4] Checking INVITE_REDEEM_LANDING_URL..." -ForegroundColor Yellow
$landing = Get-Setting 'INVITE_REDEEM_LANDING_URL'
if ($landing -match '/api/inviteAccepted') {
  az functionapp config appsettings delete -g $ResourceGroup -n $FunctionApp --setting-names INVITE_REDEEM_LANDING_URL | Out-Null
  Write-Host "  Removed INVITE_REDEEM_LANDING_URL ($landing) so the holding page is used." -ForegroundColor Green
} elseif ($landing) {
  Write-Host "  WARNING: INVITE_REDEEM_LANDING_URL=$landing overrides the holding page. Remove it to use the holding page." -ForegroundColor DarkYellow
} else {
  Write-Host "  Not set. OK." -ForegroundColor Green
}

# --- 4) Verify ---
Write-Host "[4/4] Verifying the page is reachable without sign-in (may take a minute after the restart)..." -ForegroundColor Yellow
$hostName = az functionapp show -g $ResourceGroup -n $FunctionApp --query defaultHostName -o tsv
$probe = "https://$hostName/api/inviteAccepted"
$status = 0
for ($i = 0; $i -lt 12 -and $status -ne 200; $i++) {
  try { $status = (Invoke-WebRequest -Uri $probe -UseBasicParsing -SkipHttpErrorCheck).StatusCode } catch { $status = 0 }
  if ($status -ne 200) { Start-Sleep -Seconds 10 }
}
if ($status -eq 200) {
  Write-Host "  $probe -> 200. OK." -ForegroundColor Green
} else {
  Write-Host "  $probe -> $status. Expected 200; check Authentication settings in the portal." -ForegroundColor Red
}

Write-Host ""
Write-Host "Done. Send a NEW invite to test (old Accept links keep their old redirect)." -ForegroundColor Cyan
