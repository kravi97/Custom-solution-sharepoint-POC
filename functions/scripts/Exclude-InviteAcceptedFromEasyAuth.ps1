<#
.SYNOPSIS
  Allows anonymous GET /api/inviteAccepted so guests see the success page after redeem.

.DESCRIPTION
  App Service Authentication (Easy Auth) currently returns 401 for /api/inviteAccepted,
  which breaks the post-accept redirect for Outlook/MSA guests.

  After this script runs you can set Function App setting:
    INVITE_REDEEM_LANDING_URL=https://<your-function-host>/api/inviteAccepted

  Then re-send invitations (old invites keep the old redirect URL).

.NOTES
  Requires: az login to the subscription that owns the Function App.
#>

param(
  [string] $SubscriptionId = 'daa715d2-90cc-4bb3-9bf7-a3a50754e942',
  [string] $ResourceGroup = 'CCH-POC',
  [string] $FunctionApp = 'func-client-invite-poc'
)

$ErrorActionPreference = 'Stop'

az account set --subscription $SubscriptionId

$uri = "https://management.azure.com/subscriptions/$SubscriptionId/resourceGroups/$ResourceGroup/providers/Microsoft.Web/sites/$FunctionApp/config/authsettingsV2?api-version=2022-03-01"
$auth = az rest --method get --uri $uri | ConvertFrom-Json
if (-not $auth.properties) { throw "Could not read authsettingsV2 for $FunctionApp." }

$login = $auth.properties.login
if (-not $login) {
  $auth.properties | Add-Member -NotePropertyName login -NotePropertyValue (@{}) -Force
  $login = $auth.properties.login
}

$excluded = @()
if ($login.excludedPaths) { $excluded = @($login.excludedPaths) }

$toAdd = @('/api/inviteAccepted', '/api/inviteAccepted/')
foreach ($p in $toAdd) {
  if ($excluded -notcontains $p) { $excluded += $p }
}

$login | Add-Member -NotePropertyName excludedPaths -NotePropertyValue $excluded -Force
$auth.properties.login = $login

$tmp = [System.IO.Path]::GetTempFileName() + '.json'
$auth.properties | ConvertTo-Json -Depth 40 | Set-Content -Path $tmp -Encoding utf8

az rest --method put --uri $uri --body "@$tmp" | Out-Null
Remove-Item $tmp -Force

$hostName = az functionapp show -g $ResourceGroup -n $FunctionApp --query defaultHostName -o tsv
$landing = "https://$hostName/api/inviteAccepted"

az functionapp config appsettings set -g $ResourceGroup -n $FunctionApp --settings "INVITE_REDEEM_LANDING_URL=$landing" | Out-Null

Write-Host ""
Write-Host "Easy Auth now excludes /api/inviteAccepted." -ForegroundColor Green
Write-Host "INVITE_REDEEM_LANDING_URL=$landing" -ForegroundColor Green
Write-Host ""
Write-Host "Verify (should return 200 HTML, not 401):" -ForegroundColor Cyan
Write-Host "  $landing"
Write-Host ""
Write-Host "Then RE-SEND Outlook invites from the web part (old invites keep the old redirect)." -ForegroundColor Yellow
