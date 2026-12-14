import { DefaultAzureCredential } from '@azure/identity';
import { config } from './config';

const credential = new DefaultAzureCredential();

const CLIENT_CONTRIBUTOR = 'Client Contributor';
/** SPBasePermissions: DeleteListItems | DeleteVersions */
const DELETE_PERMS_LOW = 8n | 128n;

export class SharePointError extends Error {
  constructor(
    public readonly status: number,
    message: string
  ) {
    super(message);
    this.name = 'SharePointError';
  }
}

type SpMethod = 'GET' | 'POST' | 'MERGE' | 'DELETE';

async function spRequest<T>(
  siteUrl: string,
  method: SpMethod,
  path: string,
  body?: unknown,
  extraHeaders?: Record<string, string>
): Promise<T> {
  const host = new URL(siteUrl).origin;
  const token = await credential.getToken(`${host}/.default`);
  if (!token) throw new Error('Could not acquire a SharePoint token.');

  const headers: Record<string, string> = {
    Authorization: `Bearer ${token.token}`,
    Accept: 'application/json;odata=nometadata',
    'Content-Type': 'application/json;odata=nometadata',
    ...(extraHeaders ?? {})
  };

  let httpMethod: string = method;
  if (method === 'MERGE') {
    httpMethod = 'POST';
    headers['X-HTTP-Method'] = 'MERGE';
    headers['IF-MATCH'] = headers['IF-MATCH'] ?? '*';
  }

  const res = await fetch(`${siteUrl}/_api/${path}`, {
    method: httpMethod,
    headers,
    body: body === undefined ? undefined : JSON.stringify(body)
  });

  if (!res.ok) {
    let detail = res.statusText;
    try {
      detail = (await res.text()).slice(0, 400);
    } catch {
      // keep status text
    }
    throw new SharePointError(res.status, `SharePoint ${method} ${path} failed (${res.status}): ${detail}`);
  }

  const text = await res.text();
  return (text ? JSON.parse(text) : undefined) as T;
}

function sitePathPrefix(siteUrl: string): string {
  return new URL(siteUrl).pathname.replace(/\/+$/, '');
}

function escapeODataString(value: string): string {
  return value.replace(/'/g, "''");
}

/**
 * Grants the Entra customer group scoped portal access only:
 * - Read on the landing page
 * - Client Contributor (Contribute without delete) on Invoices and documents + Invoice Entries
 * - Item-level security so each customer only sees/edits their own items
 * - Best-effort removal from site Visitors/Members (avoids whole-site access)
 *
 * Owners / Full Control keep seeing all items. Safe to call repeatedly.
 */
export async function ensureGroupHasSiteAccess(siteUrl: string, entraGroupId: string): Promise<void> {
  const loginName = `c:0t.c|tenant|${entraGroupId}`;
  const spUser = await spRequest<{ Id: number }>(siteUrl, 'POST', 'web/ensureuser', { logonName: loginName });
  if (!spUser?.Id) throw new Error('SharePoint did not resolve the Entra group.');
  const principalId = spUser.Id;

  await removeFromAssociatedGroups(siteUrl, principalId);

  const clientContributorId = await ensureClientContributorRole(siteUrl);
  const readRoleId = await getRoleDefinitionId(siteUrl, 'Read');

  const prefix = sitePathPrefix(siteUrl);
  const landingRel = `${prefix}${config.landingPagePath}`.replace(/\/{2,}/g, '/');

  await grantOnLandingPage(siteUrl, landingRel, principalId, readRoleId);

  for (const listTitle of config.clientPortalListTitles) {
    await grantOnList(siteUrl, listTitle, principalId, clientContributorId);
    await ensureOwnItemsOnly(siteUrl, listTitle);
  }
}

/** Legacy whole-site Visitors/Members grant (kept for SITE_ACCESS_MODE=site). */
export async function ensureGroupHasWholeSiteAccess(siteUrl: string, entraGroupId: string): Promise<void> {
  const loginName = `c:0t.c|tenant|${entraGroupId}`;
  const spUser = await spRequest<{ Id: number }>(siteUrl, 'POST', 'web/ensureuser', { logonName: loginName });
  if (!spUser?.Id) throw new Error('SharePoint did not resolve the Entra group.');

  const target = config.siteAccessLevel === 'members' ? 'AssociatedMemberGroup' : 'AssociatedVisitorGroup';
  const spGroup = await spRequest<{ Id: number }>(siteUrl, 'GET', `web/${target}?$select=Id`);
  if (!spGroup?.Id) throw new Error(`The site has no ${target}.`);

  await spRequest(siteUrl, 'POST', `web/sitegroups/getbyid(${spGroup.Id})/users`, { LoginName: loginName });
}

async function removeFromAssociatedGroups(siteUrl: string, principalId: number): Promise<void> {
  for (const target of ['AssociatedVisitorGroup', 'AssociatedMemberGroup'] as const) {
    try {
      const spGroup = await spRequest<{ Id: number }>(siteUrl, 'GET', `web/${target}?$select=Id`);
      if (!spGroup?.Id) continue;
      await spRequest(
        siteUrl,
        'POST',
        `web/sitegroups/getbyid(${spGroup.Id})/users/removebyid(${principalId})`
      );
    } catch {
      // Not a member, or group missing — ignore.
    }
  }
}

async function getRoleDefinitionId(siteUrl: string, name: string): Promise<number> {
  const role = await spRequest<{ Id: number }>(
    siteUrl,
    'GET',
    `web/roledefinitions/getbyname('${escapeODataString(name)}')?$select=Id`
  );
  if (!role?.Id) throw new Error(`Role definition "${name}" was not found.`);
  return role.Id;
}

async function ensureClientContributorRole(siteUrl: string): Promise<number> {
  try {
    return await getRoleDefinitionId(siteUrl, CLIENT_CONTRIBUTOR);
  } catch (e) {
    if (!(e instanceof SharePointError) || (e.status !== 404 && e.status !== 500)) {
      // Some tenants return 404-ish payloads under 400; try create anyway below.
    }
  }

  const contribute = await spRequest<{
    Id: number;
    BasePermissions?: { High?: string | number; Low?: string | number };
  }>(siteUrl, 'GET', `web/roledefinitions/getbyname('Contribute')?$select=Id,BasePermissions`);

  const high = String(contribute.BasePermissions?.High ?? '0');
  const lowRaw = BigInt(String(contribute.BasePermissions?.Low ?? '0'));
  const low = (lowRaw & ~DELETE_PERMS_LOW).toString();

  try {
    const created = await spRequest<{ Id: number }>(siteUrl, 'POST', 'web/roledefinitions', {
      Name: CLIENT_CONTRIBUTOR,
      Description: 'Contribute without delete — used by Invite Client portal guests',
      Order: 0,
      BasePermissions: { High: high, Low: low }
    });
    if (created?.Id) return created.Id;
  } catch (e) {
    // Race: another run created it.
    if (e instanceof SharePointError) {
      try {
        return await getRoleDefinitionId(siteUrl, CLIENT_CONTRIBUTOR);
      } catch {
        throw e;
      }
    }
    throw e;
  }

  return getRoleDefinitionId(siteUrl, CLIENT_CONTRIBUTOR);
}

async function breakInheritanceIfNeeded(siteUrl: string, resourcePath: string): Promise<void> {
  const meta = await spRequest<{ HasUniqueRoleAssignments?: boolean }>(
    siteUrl,
    'GET',
    `${resourcePath}?$select=HasUniqueRoleAssignments`
  );
  if (meta?.HasUniqueRoleAssignments) return;
  await spRequest(
    siteUrl,
    'POST',
    `${resourcePath}/breakroleinheritance(copyRoleAssignments=true,clearSubscopes=false)`
  );
}

async function addRoleAssignment(
  siteUrl: string,
  resourcePath: string,
  principalId: number,
  roleDefId: number
): Promise<void> {
  try {
    await spRequest(
      siteUrl,
      'POST',
      `${resourcePath}/roleassignments/addroleassignment(principalid=${principalId},roledefid=${roleDefId})`
    );
  } catch (e) {
    // Already assigned is fine.
    if (e instanceof SharePointError && (e.status === 409 || e.status === 400)) return;
    throw e;
  }
}

async function grantOnList(
  siteUrl: string,
  listTitle: string,
  principalId: number,
  roleDefId: number
): Promise<void> {
  const listPath = `web/lists/getbytitle('${escapeODataString(listTitle)}')`;
  // Ensure the list/library exists before assigning.
  await spRequest(siteUrl, 'GET', `${listPath}?$select=Id,Title`);
  await breakInheritanceIfNeeded(siteUrl, listPath);
  await addRoleAssignment(siteUrl, listPath, principalId, roleDefId);
}

async function grantOnLandingPage(
  siteUrl: string,
  serverRelativeUrl: string,
  principalId: number,
  roleDefId: number
): Promise<void> {
  const filePath = `web/getfilebyserverrelativeurl('${escapeODataString(serverRelativeUrl)}')/listitemallfields`;
  await spRequest(siteUrl, 'GET', `${filePath}?$select=Id,HasUniqueRoleAssignments`);
  await breakInheritanceIfNeeded(siteUrl, filePath);
  await addRoleAssignment(siteUrl, filePath, principalId, roleDefId);
}

/**
 * SharePoint list advanced setting: each user with Contribute only sees/edits their own items.
 * Users with Manage Lists / Full Control (Owners) still see everything.
 */
async function ensureOwnItemsOnly(siteUrl: string, listTitle: string): Promise<void> {
  const listPath = `web/lists/getbytitle('${escapeODataString(listTitle)}')`;
  const current = await spRequest<{ ReadSecurity?: number; WriteSecurity?: number }>(
    siteUrl,
    'GET',
    `${listPath}?$select=ReadSecurity,WriteSecurity`
  );
  if (current?.ReadSecurity === 2 && current?.WriteSecurity === 2) return;

  await spRequest(siteUrl, 'MERGE', listPath, {
    ReadSecurity: 2,
    WriteSecurity: 2
  });
}
