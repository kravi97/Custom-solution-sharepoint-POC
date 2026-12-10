import { DefaultAzureCredential } from '@azure/identity';
import { config } from './config';

const credential = new DefaultAzureCredential();

export class SharePointError extends Error {
  constructor(
    public readonly status: number,
    message: string
  ) {
    super(message);
    this.name = 'SharePointError';
  }
}

async function spRequest<T>(siteUrl: string, method: 'GET' | 'POST', path: string, body?: unknown): Promise<T> {
  const host = new URL(siteUrl).origin;
  const token = await credential.getToken(`${host}/.default`);
  if (!token) throw new Error('Could not acquire a SharePoint token.');

  const res = await fetch(`${siteUrl}/_api/${path}`, {
    method,
    headers: {
      Authorization: `Bearer ${token.token}`,
      Accept: 'application/json;odata=nometadata',
      'Content-Type': 'application/json;odata=nometadata'
    },
    body: body === undefined ? undefined : JSON.stringify(body)
  });

  if (!res.ok) {
    let detail = res.statusText;
    try {
      detail = (await res.text()).slice(0, 300);
    } catch {
      // keep status text
    }
    throw new SharePointError(res.status, `SharePoint ${method} ${path} failed (${res.status}): ${detail}`);
  }

  const text = await res.text();
  return (text ? JSON.parse(text) : undefined) as T;
}

/**
 * Makes sure the Entra security group is a member of the site's Visitors (or Members) group.
 * Safe to call repeatedly: adding an existing member is a no-op.
 *
 * Needs the Function's managed identity to hold Sites.Selected on SharePoint and a
 * "fullcontrol" grant on the site (see README).
 */
export async function ensureGroupHasSiteAccess(siteUrl: string, entraGroupId: string): Promise<void> {
  // Claims identity of an Entra security group inside SharePoint.
  const loginName = `c:0t.c|tenant|${entraGroupId}`;

  const spUser = await spRequest<{ Id: number }>(siteUrl, 'POST', 'web/ensureuser', { logonName: loginName });
  if (!spUser?.Id) throw new Error('SharePoint did not resolve the Entra group.');

  const target = config.siteAccessLevel === 'members' ? 'AssociatedMemberGroup' : 'AssociatedVisitorGroup';
  const spGroup = await spRequest<{ Id: number }>(siteUrl, 'GET', `web/${target}?$select=Id`);
  if (!spGroup?.Id) throw new Error(`The site has no ${target}.`);

  await spRequest(siteUrl, 'POST', `web/sitegroups/getbyid(${spGroup.Id})/users`, { LoginName: loginName });
}
