# Invite Client: useful commands

PowerShell commands for the Invite Client solution. Run them in a terminal where the Azure CLI is signed in.

**Resources used in this POC**

| Item | Value |
| --- | --- |
| Subscription | `daa715d2-90cc-4bb3-9bf7-a3a50754e942` |
| Resource group | `CCH-POC` |
| Function App | `func-client-invite-poc` |
| Function URL | `https://func-client-invite-poc-h7adcmdbg2gse3er.centralindia-01.azurewebsites.net` |
| API application ID URI | `api://a32e53ba-9d7b-4bff-911a-2630e156408c` |
| Tenant ID | `2dfa4a9c-946e-481a-8a37-6817cebd08ac` |
| SharePoint host | `waii.sharepoint.com` |
| Example site | `https://waii.sharepoint.com/sites/ClientMgmtPortal1` |
| Customer group | `ClientMgmtPortal1-Customer` |
| Landing page | `/SitePages/Invoices-and-documents.aspx` |
| Table (invite state) | `ClientInvites` in the Function App storage account |

Do not print or commit client secrets. Use `--query` to list setting **names** only.

---

## 0. Set variables once per terminal

Select the subscription first. After `az login` the CLI can pick a different subscription, which is why `func azure functionapp publish` sometimes says it cannot find the app.

```powershell
az account set --subscription daa715d2-90cc-4bb3-9bf7-a3a50754e942
az account show --query "{sub:name,id:id,user:user.name}" -o json

$rg  = "CCH-POC"
$app = "func-client-invite-poc"
$sa  = az storage account list -g $rg --query "[0].name" -o tsv
```

`$sa` takes the first storage account in the resource group. If the group has more than one, list them and pick the Function App's storage account:

```powershell
az storage account list -g $rg -o table
```

---

## 1. Invite table (who was invited)

Invite state is in the `ClientInvites` Azure Table. You need **Storage Table Data Reader** (or higher) on that storage account for `--auth-mode login`.

Status values: `Pending` (waiting for the client to accept), `Completed`, `Failed`, `Expired`.

**All invites**

```powershell
az storage entity query --account-name $sa --table-name ClientInvites --auth-mode login `
  --query "items[].{name:name,email:email,site:siteName,status:status,by:requestedByUpn,invited:createdAt,done:completedAt,attempts:attempts}" -o table
```

**Only waiting for acceptance**

```powershell
az storage entity query --account-name $sa --table-name ClientInvites --auth-mode login `
  --filter "status eq 'Pending'" `
  --query "items[].{name:name,email:email,site:siteName,by:requestedByUpn,invited:createdAt}" -o table
```

**Only failures, with the reason**

```powershell
az storage entity query --account-name $sa --table-name ClientInvites --auth-mode login `
  --filter "status eq 'Failed'" `
  --query "items[].{email:email,site:siteName,error:lastError,attempts:attempts}" -o table
```

**Invites for one site** (`PartitionKey` is the site name in lower case)

```powershell
az storage entity query --account-name $sa --table-name ClientInvites --auth-mode login `
  --filter "PartitionKey eq 'clientmgmtportal1'" `
  --query "items[].{name:name,email:email,status:status,invited:createdAt,done:completedAt}" -o table
```

---

## 2. Users and groups in Entra

**Customer groups** (`<SiteName>-Customer`)

```powershell
az ad group list --query "[?ends_with(displayName,'-Customer')].{name:displayName,id:id}" -o table
```

**Members of a group**

```powershell
az ad group member list --group ClientMgmtPortal1-Customer --query "[].{name:displayName,mail:mail,upn:userPrincipalName}" -o table
```

**All guests and whether they accepted**

```powershell
az rest --method get `
  --uri "https://graph.microsoft.com/v1.0/users?`$filter=userType%20eq%20'Guest'&`$select=displayName,mail,externalUserState,createdDateTime" `
  --query "value[].{name:displayName,mail:mail,state:externalUserState,created:createdDateTime}" -o table
```

`externalUserState` is `PendingAcceptance` until the client accepts, then `Accepted`.

**Look up a user's object ID**

```powershell
az ad user list --filter "mail eq 'name@gmail.com'" --query "[].{id:id,upn:userPrincipalName,state:externalUserState}" -o table
```

**Remove a client from the group** (does not delete the guest account)

```powershell
az ad group member remove --group ClientMgmtPortal1-Customer --member-id <user-object-id>
```

**Delete a guest completely**

```powershell
az ad user delete --id <user-object-id>
```

---

## 3. Function App

**Deploy the Function code**

```powershell
cd C:\Sharepoint-POC\Custom-solution-sharepoint-POC\functions
func azure functionapp publish func-client-invite-poc --typescript
```

### Outlook / MSA: “Microsoft Services” + app `2793995e` after Accept

**Root cause:** After MFA/auth, the guest is sent to **My Apps** (`2793995e`) via `login.microsoftonline.com/common/reprocess`. Personal Outlook accounts are not users in tenant “Microsoft Services”, so sign-in fails. Gmail/OTP guests often never hit this path.

**Code fix (current):** Graph `inviteRedirectUrl` is the **SharePoint portal URL** for that site (not My Apps, not `/api/inviteAccepted` while Easy Auth returns 401).

**You must re-send the invite after deploying** — old Accept links still redirect to My Apps.

**Tenant check (if MFA Authenticator still fails mid-flow):**  
Entra → External Identities → Cross-tenant access settings → Default inbound → **Applications**.  
If access is limited to specific apps, also allow Microsoft’s apps required for guest MFA / landing (see Microsoft Learn “Considerations for allowing Microsoft applications”), especially:

| App | Id |
| --- | --- |
| My Apps | `2793995e-0a7d-40d7-bd35-6968ba142197` |
| My Sign-ins (MFA registration) | `19db86c3-b2b9-44cc-b339-36da233a3be2` |
| SharePoint Online | `00000003-0000-0ff1-ce00-000000000000` |

**Optional success page** (only after Easy Auth exclusion):

```powershell
cd functions
.\scripts\Exclude-InviteAcceptedFromEasyAuth.ps1
```

Then set `INVITE_REDEEM_LANDING_URL` to that page. Verify it returns **200**, not 401.

**List the deployed functions** (expect `inviteClient`, `listInvites`, `processAcceptedInvites`, `inviteAccepted`)

```powershell
az functionapp function list -g $rg -n $app --query "[].name" -o tsv
```

**Restart**

```powershell
az functionapp restart -g $rg -n $app
```

**Setting names only** (does not print secret values)

```powershell
az functionapp config appsettings list -g $rg -n $app --query "[].name" -o tsv
```

**Change a setting** (example)

```powershell
az functionapp config appsettings set -g $rg -n $app --settings GRANT_SITE_ACCESS=false
az functionapp config appsettings set -g $rg -n $app --settings LANDING_PAGE_PATH=/SitePages/Invoices-and-documents.aspx
```

Settings you will change most often:

| Setting | Meaning |
| --- | --- |
| `ALLOWED_SHAREPOINT_HOST` | Host allowed in site URLs (`waii.sharepoint.com`) |
| `LANDING_PAGE_PATH` | Page clients land on after accepting (`/SitePages/Invoices-and-documents.aspx`) |
| `GRANT_SITE_ACCESS` | `false` while using a client secret (add the group to the site yourself) |
| `SITE_ACCESS_LEVEL` | `visitors` (read) or `members` (edit) |
| `ALLOWED_MANAGERS_GROUP_ID` | Optional Entra group that may call the API |
| `FALLBACK_SENDER_UPN` | Optional mailbox if the manager cannot send the welcome email |

**Live log**

```powershell
az webapp log tail -g $rg -n $app
```

Or in the portal: Function App, Monitoring, Log stream.

**Read Easy Auth / sign-in rules** (no secrets)

```powershell
az rest --method get --uri "https://management.azure.com/subscriptions/daa715d2-90cc-4bb3-9bf7-a3a50754e942/resourceGroups/$rg/providers/Microsoft.Web/sites/$app/config/authsettingsV2?api-version=2022-03-01" --query "properties.identityProviders.azureActiveDirectory" -o json
```

---

## 4. SharePoint access

**Check whether a client can open the site**

Site settings, Site permissions, Advanced permissions settings, **Check Permissions**, type their email.

Expected: Read or Contribute given through `ClientMgmtPortal1-Customer`.

**Add the Entra group to a site (once per site)**

```powershell
$gid = az ad group show --group ClientMgmtPortal1-Customer --query id -o tsv
Connect-PnPOnline -Url https://waii.sharepoint.com/sites/ClientMgmtPortal1 -Interactive
Add-PnPGroupMember -LoginName "c:0t.c|tenant|$gid" -Group "WAi Technologies Visitors"
```

Change the last group name to match the site's Visitors (or Members) group.

---

## 5. Retry a failed invite

Failed invites do not block a new one. Open the Invite Client web part and send the invitation again for the same email.

If the row stays `Pending` after the client accepted, wait up to 5 minutes for `processAcceptedInvites`, then check the live log.

---

## 6. Web part properties

On the Invite Client web part:

| Property | Value |
| --- | --- |
| API base URL | `https://func-client-invite-poc-h7adcmdbg2gse3er.centralindia-01.azurewebsites.net` (no trailing slash) |
| API application ID URI | `api://a32e53ba-9d7b-4bff-911a-2630e156408c` |

---

## Safety

- Do not run `az functionapp config appsettings list` without `--query "[].name"`. Without that it prints secret values.
- Do not put client secrets in this file, in chat, or in git.
- Rotate any secret that was pasted into chat.
