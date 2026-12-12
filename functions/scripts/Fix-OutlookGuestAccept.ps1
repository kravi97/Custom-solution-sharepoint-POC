<#
.SYNOPSIS
  Fixes Outlook/MSA B2B accept failures (Microsoft Services + app 2793995e / My Apps).

.DESCRIPTION
  1) Ensures inbound B2B collaboration allows the Microsoft apps guests need for MFA
     (My Sign-ins, My Apps, App Access Panel, My Profile) OR allow-all apps.
  2) Excludes /api/inviteAccepted from Easy Auth (optional success page).
  3) Clears INVITE_REDEEM_LANDING_URL if it points at bare My Apps.
  4) Prints deploy + re-invite steps.

  Root cause: After Authenticator, MSA guests hit My Apps via
  login.microsoftonline.com/common/reprocess. If My Apps / My Sign-ins are
  blocked or the invite still redirects to bare My Apps, they get AADSTS50020
  in tenant "Microsoft Services".

.NOTES
  Requires: az login as Global Admin / Security Admin on the WAi subscription.
#>

param(
  [string] $SubscriptionId = 'daa715d2-90cc-4bb3-9bf7-a3a50754e942',
  [string] $ResourceGroup = 'CCH-POC',
  [string] $FunctionApp = 'func-client-invite-poc',
  [string] $TenantId = '2dfa4a9c-946e-481a-8a37-6817cebd08ac'
)

$ErrorActionPreference = 'Stop'

Write-Host "=== Fix Outlook/MSA guest accept ===" -ForegroundColor Cyan
az account set --subscription $SubscriptionId

# --- 1) Cross-tenant inbound apps: allow MFA / My Apps stack for guests ---
Write-Host "`n[1/3] Checking cross-tenant access default inbound applications..." -ForegroundColor Yellow

$policyJson = az rest --method get --url "https://graph.microsoft.com/v1.0/policies/crossTenantAccessPolicy/default" -o json
if (-not $policyJson) { throw "Could not read crossTenantAccessPolicy/default. Sign in with a privileged admin." }

$policy = $policyJson | ConvertFrom-Json
$apps = $policy.b2bCollaborationInbound.applications
$accessType = $apps.accessType
Write-Host "  Current inbound applications.accessType = $accessType"

$required = @(
  @{ target = '2793995e-0a7d-40d7-bd35-6968ba142197'; targetType = 'application'; name = 'My Apps' },
  @{ target = '19db86c3-b2b9-44cc-b339-36da233a3be2'; targetType = 'application'; name = 'My Sign-ins' },
  @{ target = '0000000c-0000-0000-c000-000000000000'; targetType = 'application'; name = 'App Access Panel' },
  @{ target = '8c59ead7-d703-4a27-9e55-c96a0054c8d2'; targetType = 'application'; name = 'My Profile' },
  @{ target = '00000003-0000-0ff1-ce00-000000000000'; targetType = 'application'; name = 'SharePoint Online' }
)

$targetsEmpty = -not $apps.targets -or @($apps.targets).Count -eq 0
if ($accessType -eq 'allowAll' -or ($accessType -eq 'allowed' -and $targetsEmpty)) {
  Write-Host "  Inbound apps already allow all (or unrestricted). OK." -ForegroundColor Green
} elseif ($accessType -eq 'allowed' -and -not $targetsEmpty) {
  $existing = @($apps.targets | ForEach-Object { $_.target.ToLower() })
  $missing = @($required | Where-Object { $existing -notcontains $_.target.ToLower() })
  if ($missing.Count -eq 0) {
    Write-Host "  Required Microsoft apps already on allowlist. OK." -ForegroundColor Green
  } else {
    Write-Host "  Adding missing apps to inbound allowlist: $($missing.name -join ', ')" -ForegroundColor Yellow
    $newTargets = @($apps.targets) + @($missing | ForEach-Object { @{ target = $_.target; targetType = 'application' } })
    $bodyObj = @{
      b2bCollaborationInbound = @{
        applications = @{
          accessType = 'allowed'
          targets    = $newTargets
        }
      }
    }
    $tmp = [System.IO.Path]::GetTempFileName() + '.json'
    $bodyObj | ConvertTo-Json -Depth 10 | Set-Content $tmp -Encoding utf8
    az rest --method patch --url "https://graph.microsoft.com/v1.0/policies/crossTenantAccessPolicy/default" --body "@$tmp" | Out-Null
    Remove-Item $tmp -Force
    Write-Host "  Updated inbound application allowlist." -ForegroundColor Green
  }
} elseif ($accessType -eq 'blocked') {
  Write-Host "  Inbound apps are BLOCKED. Switching to allowAll for POC guest invites." -ForegroundColor Yellow
  $body = '{"b2bCollaborationInbound":{"applications":{"accessType":"allowAll","targets":[]}}}'
  az rest --method patch --url "https://graph.microsoft.com/v1.0/policies/crossTenantAccessPolicy/default" --body $body | Out-Null
  Write-Host "  Set applications.accessType = allowAll." -ForegroundColor Green
} else {
  Write-Host "  Unrecognized accessType '$accessType'. Setting allowAll for POC." -ForegroundColor Yellow
  $body = '{"b2bCollaborationInbound":{"applications":{"accessType":"allowAll","targets":[]}}}'
  az rest --method patch --url "https://graph.microsoft.com/v1.0/policies/crossTenantAccessPolicy/default" --body $body | Out-Null
}

# --- 2) Easy Auth: exclude inviteAccepted ---
Write-Host "`n[2/3] Excluding /api/inviteAccepted from Easy Auth..." -ForegroundColor Yellow
$authUri = "https://management.azure.com/subscriptions/$SubscriptionId/resourceGroups/$ResourceGroup/providers/Microsoft.Web/sites/$FunctionApp/config/authsettingsV2?api-version=2022-03-01"
try {
  $auth = az rest --method get --uri $authUri | ConvertFrom-Json
  if (-not $auth.properties.login) {
    $auth.properties | Add-Member -NotePropertyName login -NotePropertyValue ([pscustomobject]@{}) -Force
  }
  $excluded = @()
  if ($auth.properties.login.excludedPaths) { $excluded = @($auth.properties.login.excludedPaths) }
  foreach ($p in @('/api/inviteAccepted', '/api/inviteAccepted/')) {
    if ($excluded -notcontains $p) { $excluded += $p }
  }
  $auth.properties.login | Add-Member -NotePropertyName excludedPaths -NotePropertyValue $excluded -Force
  $tmpAuth = [System.IO.Path]::GetTempFileName() + '.json'
  $auth.properties | ConvertTo-Json -Depth 40 | Set-Content $tmpAuth -Encoding utf8
  az rest --method put --uri $authUri --body "@$tmpAuth" | Out-Null
  Remove-Item $tmpAuth -Force
  Write-Host "  Easy Auth excludedPaths updated." -ForegroundColor Green
} catch {
  Write-Host "  Warning: could not update Easy Auth ($($_.Exception.Message)). Continue." -ForegroundColor DarkYellow
}

# --- 3) Clear bad INVITE_REDEEM_LANDING_URL ---
Write-Host "`n[3/3] Checking Function App setting INVITE_REDEEM_LANDING_URL..." -ForegroundColor Yellow
$hostName = az functionapp show -g $ResourceGroup -n $FunctionApp --query defaultHostName -o tsv
$settings = az functionapp config appsettings list -g $ResourceGroup -n $FunctionApp -o json | ConvertFrom-Json
$landing = ($settings | Where-Object { $_.name -eq 'INVITE_REDEEM_LANDING_URL' }).value
if ($landing -match 'myapplications\.microsoft\.com/?$' -or $landing -match 'myapps\.microsoft\.com/?$') {
  Write-Host "  Removing bare My Apps INVITE_REDEEM_LANDING_URL ($landing)" -ForegroundColor Yellow
  az functionapp config appsettings delete -g $ResourceGroup -n $FunctionApp --setting-names INVITE_REDEEM_LANDING_URL | Out-Null
} elseif ($landing) {
  Write-Host "  INVITE_REDEEM_LANDING_URL=$landing" -ForegroundColor Green
} else {
  Write-Host "  Not set (code will use SharePoint portal URL). OK." -ForegroundColor Green
}

# Prefer public success page once Easy Auth allows it
$successUrl = "https://$hostName/api/inviteAccepted"
try {
  $probe = Invoke-WebRequest -Uri $successUrl -UseBasicParsing -MaximumRedirection 0 -SkipHttpErrorCheck
  if ($probe.StatusCode -eq 200) {
    Write-Host "  Setting INVITE_REDEEM_LANDING_URL=$successUrl (public success page)" -ForegroundColor Green
    az functionapp config appsettings set -g $ResourceGroup -n $FunctionApp --settings "INVITE_REDEEM_LANDING_URL=$successUrl" "TENANT_ID=$TenantId" | Out-Null
  } else {
    Write-Host "  Success page still HTTP $($probe.StatusCode). Leaving landing unset (SharePoint portal)." -ForegroundColor DarkYellow
    az functionapp config appsettings set -g $ResourceGroup -n $FunctionApp --settings "TENANT_ID=$TenantId" | Out-Null
  }
} catch {
  Write-Host "  Could not probe success page. TENANT_ID set only." -ForegroundColor DarkYellow
  az functionapp config appsettings set -g $ResourceGroup -n $FunctionApp --settings "TENANT_ID=$TenantId" | Out-Null
}

Write-Host "`n=== NEXT STEPS (required) ===" -ForegroundColor Cyan
Write-Host @"
1. Publish latest Function code:
   cd functions
   npm run build
   func azure functionapp publish $FunctionApp --typescript

2. In Entra, for each stuck Outlook guest:
   - If Invitation state = PendingAcceptance → Reset redemption OR delete guest
   - If Already Accepted → do NOT click Accept again; re-send invite once from web part (provisions access)

3. From Invite Client web part: Send invitation AGAIN for the Outlook email.
   Old Accept links still point at My Apps and WILL keep failing.

4. Client: InPrivate → open NEWEST email only → Accept Invitation.

5. Expected: land on SharePoint portal or Invitation accepted page — NOT Microsoft Services / 2793995e.
"@
