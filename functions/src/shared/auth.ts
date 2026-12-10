import type { HttpRequest } from '@azure/functions';
import { config, isLocalDevelopment } from './config';
import { isUserInGroup } from './graph';

export interface Caller {
  objectId: string;
  /** UPN / sign-in name, used as the mailbox the welcome email is sent from. */
  upn: string;
  name: string;
}

interface ClientPrincipal {
  claims?: Array<{ typ: string; val: string }>;
}

const OID_CLAIMS = ['http://schemas.microsoft.com/identity/claims/objectidentifier', 'oid'];
const UPN_CLAIMS = [
  'preferred_username',
  'http://schemas.xmlsoap.org/ws/2005/05/identity/claims/upn',
  'upn',
  'http://schemas.xmlsoap.org/ws/2005/05/identity/claims/emailaddress',
  'email'
];
const NAME_CLAIMS = ['name', 'http://schemas.xmlsoap.org/ws/2005/05/identity/claims/name'];

function claim(principal: ClientPrincipal, names: string[]): string {
  for (const n of names) {
    const found = principal.claims?.find((c) => c.typ === n);
    if (found?.val) return found.val;
  }
  return '';
}

/**
 * Reads the signed-in caller from the App Service Authentication (Easy Auth) header.
 * Easy Auth already rejects unauthenticated calls; this also fails closed if the header is missing.
 */
export function getCaller(req: HttpRequest): Caller | undefined {
  const header = req.headers.get('x-ms-client-principal');
  if (header) {
    try {
      const principal = JSON.parse(Buffer.from(header, 'base64').toString('utf8')) as ClientPrincipal;
      const objectId = claim(principal, OID_CLAIMS);
      const upn = claim(principal, UPN_CLAIMS);
      if (objectId && upn) {
        return { objectId, upn, name: claim(principal, NAME_CLAIMS) || upn };
      }
    } catch {
      return undefined;
    }
    return undefined;
  }

  if (isLocalDevelopment() && process.env.DEV_USER_UPN) {
    return {
      objectId: process.env.DEV_USER_OID ?? '00000000-0000-0000-0000-000000000000',
      upn: process.env.DEV_USER_UPN,
      name: process.env.DEV_USER_NAME ?? process.env.DEV_USER_UPN
    };
  }
  return undefined;
}

/**
 * When ALLOWED_MANAGERS_GROUP_ID is set, only members of that group may call the API.
 * When it is not set the check is skipped (POC mode) and the web part's site-owner check is the only gate.
 */
export async function isAllowedManager(caller: Caller): Promise<boolean> {
  const groupId = config.managersGroupId;
  if (!groupId) return true;
  if (isLocalDevelopment() && !process.env.DEV_USER_UPN) return false;
  return isUserInGroup(caller.objectId, groupId);
}
