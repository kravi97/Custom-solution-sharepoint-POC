import { DefaultAzureCredential } from '@azure/identity';

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

// Managed identity when deployed, developer sign-in (az login / VS Code) when run locally.
const credential = new DefaultAzureCredential();

export class GraphError extends Error {
  constructor(
    public readonly status: number,
    public readonly code: string,
    message: string
  ) {
    super(message);
    this.name = 'GraphError';
  }
}

async function getToken(): Promise<string> {
  const token = await credential.getToken('https://graph.microsoft.com/.default');
  if (!token) throw new Error('Could not acquire a Microsoft Graph token.');
  return token.token;
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

/**
 * Minimal Graph caller with retry on throttling (429) and transient (502/503/504) errors.
 * Returns undefined for 204 responses.
 */
export async function graphRequest<T = unknown>(
  method: 'GET' | 'POST' | 'PATCH' | 'DELETE',
  path: string,
  body?: unknown
): Promise<T | undefined> {
  const url = path.startsWith('http') ? path : `${GRAPH_BASE}${path}`;
  const maxRetries = 4;

  for (let attempt = 0; ; attempt++) {
    const token = await getToken();
    const res = await fetch(url, {
      method,
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json'
      },
      body: body === undefined ? undefined : JSON.stringify(body)
    });

    if (res.ok) {
      if (res.status === 204) return undefined;
      const text = await res.text();
      return text ? (JSON.parse(text) as T) : undefined;
    }

    const transient = res.status === 429 || res.status === 502 || res.status === 503 || res.status === 504;
    if (transient && attempt < maxRetries) {
      const retryAfter = parseInt(res.headers.get('Retry-After') ?? '', 10);
      const delay = Number.isFinite(retryAfter) ? retryAfter * 1000 : 500 * Math.pow(2, attempt);
      await sleep(Math.min(delay, 15000));
      continue;
    }

    let code = 'unknown';
    let message = res.statusText;
    try {
      const err = (await res.json()) as { error?: { code?: string; message?: string } };
      code = err.error?.code ?? code;
      message = err.error?.message ?? message;
    } catch {
      // ignore body parse failures
    }
    throw new GraphError(res.status, code, `Graph ${method} ${path} failed (${res.status} ${code}): ${message}`);
  }
}

/** Escape a value for use inside a single-quoted OData string literal. */
export function odataString(value: string): string {
  return value.replace(/'/g, "''");
}

export interface GraphUser {
  id: string;
  displayName?: string;
  mail?: string;
  userType?: string;
  externalUserState?: string | null;
  accountEnabled?: boolean;
}

export interface GraphGroup {
  id: string;
  displayName: string;
}

export async function inviteGuest(params: {
  email: string;
  displayName: string;
  redirectUrl: string;
  /** Plain-text body for Microsoft's default invite email (only when sendInvitationMessage is true). */
  message?: string;
  /**
   * When false, Graph creates the guest + redeem URL but does not send Microsoft's plain invite email.
   * Callers can send a branded HTML invite via sendMail instead.
   */
  sendInvitationMessage?: boolean;
  /**
   * When set with existingUserId, resets a stuck guest redemption and issues a fresh redeem URL
   * (keeps the same user object id). Required for Outlook/MSA guests whose old invite still
   * pointed at My Apps or never finished Accept.
   */
  resetRedemption?: boolean;
  existingUserId?: string;
}): Promise<{ userId: string; inviteRedeemUrl?: string }> {
  const sendMicrosoftMail = params.sendInvitationMessage !== false;
  const body: Record<string, unknown> = {
    invitedUserEmailAddress: params.email,
    invitedUserDisplayName: params.displayName,
    inviteRedirectUrl: params.redirectUrl,
    sendInvitationMessage: sendMicrosoftMail
  };
  if (sendMicrosoftMail && params.message) {
    body.invitedUserMessageInfo = { customizedMessageBody: params.message };
  }
  if (params.resetRedemption && params.existingUserId) {
    body.resetRedemption = true;
    body.invitedUser = { id: params.existingUserId };
  }

  const result = await graphRequest<{ invitedUser: { id: string }; inviteRedeemUrl?: string }>(
    'POST',
    '/invitations',
    body
  );
  if (!result?.invitedUser?.id) throw new Error('Graph did not return an invited user id.');
  return { userId: result.invitedUser.id, inviteRedeemUrl: result.inviteRedeemUrl };
}

export async function getUser(userId: string): Promise<GraphUser | undefined> {
  try {
    return await graphRequest<GraphUser>(
      'GET',
      `/users/${encodeURIComponent(userId)}?$select=id,displayName,mail,userType,externalUserState,accountEnabled`
    );
  } catch (e) {
    if (e instanceof GraphError && e.status === 404) return undefined;
    throw e;
  }
}

/**
 * Finds a directory user by mail / UPN (guests often use mail = personal address).
 * Returns the first match; undefined when the person is not in this tenant yet.
 */
export async function findUserByEmail(email: string): Promise<GraphUser | undefined> {
  const normalized = email.trim().toLowerCase();
  if (!normalized) return undefined;
  const lit = odataString(normalized);
  const filter = encodeURIComponent(`mail eq '${lit}' or userPrincipalName eq '${lit}'`);
  const res = await graphRequest<{ value: GraphUser[] }>(
    'GET',
    `/users?$filter=${filter}&$select=id,displayName,mail,userType,externalUserState,accountEnabled&$top=5`
  );
  const matches = res?.value ?? [];
  if (matches.length === 0) {
    // Guests sometimes only match via proxyAddresses / otherMails — try startswith on UPN (#EXT#).
    const local = normalized.replace(/@.*/, '').replace(/\./g, '_');
    const domain = normalized.replace(/.*@/, '').replace(/\./g, '_');
    const guestHint = odataString(`${local}_${domain}#EXT#`);
    const filter2 = encodeURIComponent(`startswith(userPrincipalName,'${guestHint}')`);
    const res2 = await graphRequest<{ value: GraphUser[] }>(
      'GET',
      `/users?$filter=${filter2}&$select=id,displayName,mail,userType,externalUserState,accountEnabled&$top=5`
    );
    return res2?.value?.[0];
  }
  return matches[0];
}

/** Finds a security group by exact display name. */
export async function findSecurityGroup(displayName: string): Promise<GraphGroup | undefined> {
  const filter = encodeURIComponent(
    `displayName eq '${odataString(displayName)}' and securityEnabled eq true and mailEnabled eq false`
  );
  const res = await graphRequest<{ value: GraphGroup[] }>(
    'GET',
    `/groups?$filter=${filter}&$select=id,displayName&$top=2`
  );
  return res?.value?.[0];
}

export async function createSecurityGroup(displayName: string, description: string): Promise<GraphGroup> {
  const nickname = displayName.replace(/[^A-Za-z0-9_-]/g, '').slice(0, 60) || 'ClientGroup';
  const created = await graphRequest<GraphGroup>('POST', '/groups', {
    displayName,
    description,
    mailEnabled: false,
    mailNickname: nickname,
    securityEnabled: true
  });
  if (!created?.id) throw new Error('Graph did not return the created group.');
  return created;
}

/**
 * Adds a user to a group. Already being a member counts as success.
 * A freshly created group may not be visible yet (404), so retry briefly.
 */
export async function addGroupMember(groupId: string, userId: string): Promise<void> {
  const maxAttempts = 6;
  for (let attempt = 1; ; attempt++) {
    try {
      await graphRequest('POST', `/groups/${groupId}/members/$ref`, {
        '@odata.id': `https://graph.microsoft.com/v1.0/directoryObjects/${userId}`
      });
      return;
    } catch (e) {
      if (e instanceof GraphError) {
        if (e.status === 400 && /already exist/i.test(e.message)) return;
        if (e.status === 404 && attempt < maxAttempts) {
          await sleep(2000 * attempt);
          continue;
        }
      }
      throw e;
    }
  }
}

/** Removes a user from a group. Not being a member (404) counts as success. */
export async function removeGroupMember(groupId: string, userId: string): Promise<void> {
  try {
    await graphRequest('DELETE', `/groups/${groupId}/members/${encodeURIComponent(userId)}/$ref`);
  } catch (e) {
    if (e instanceof GraphError && e.status === 404) return;
    throw e;
  }
}

export async function isUserInGroup(userId: string, groupId: string): Promise<boolean> {
  const res = await graphRequest<{ value: string[] }>(
    'POST',
    `/users/${encodeURIComponent(userId)}/checkMemberGroups`,
    { groupIds: [groupId] }
  );
  return (res?.value ?? []).includes(groupId);
}

export interface InlineMailAttachment {
  name: string;
  contentType: string;
  /** Base64 file bytes (no data: prefix). */
  contentBytes: string;
  /** Matches cid:... in the HTML body. */
  contentId: string;
}

export async function sendMail(params: {
  fromUser: string;
  toEmail: string;
  toName: string;
  subject: string;
  html: string;
  inlineAttachments?: InlineMailAttachment[];
}): Promise<void> {
  const message: Record<string, unknown> = {
    subject: params.subject,
    body: { contentType: 'HTML', content: params.html },
    toRecipients: [{ emailAddress: { address: params.toEmail, name: params.toName } }]
  };

  if (params.inlineAttachments?.length) {
    message.attachments = params.inlineAttachments.map((a) => ({
      '@odata.type': '#microsoft.graph.fileAttachment',
      name: a.name,
      contentType: a.contentType,
      contentBytes: a.contentBytes,
      contentId: a.contentId,
      isInline: true
    }));
  }

  await graphRequest('POST', `/users/${encodeURIComponent(params.fromUser)}/sendMail`, {
    message,
    saveToSentItems: true
  });
}
