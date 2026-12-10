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
  message: string;
}): Promise<{ userId: string; inviteRedeemUrl?: string }> {
  const result = await graphRequest<{ invitedUser: { id: string }; inviteRedeemUrl?: string }>(
    'POST',
    '/invitations',
    {
      invitedUserEmailAddress: params.email,
      invitedUserDisplayName: params.displayName,
      inviteRedirectUrl: params.redirectUrl,
      sendInvitationMessage: true,
      invitedUserMessageInfo: { customizedMessageBody: params.message }
    }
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

export async function isUserInGroup(userId: string, groupId: string): Promise<boolean> {
  const res = await graphRequest<{ value: string[] }>(
    'POST',
    `/users/${encodeURIComponent(userId)}/checkMemberGroups`,
    { groupIds: [groupId] }
  );
  return (res?.value ?? []).includes(groupId);
}

export async function sendMail(params: {
  fromUser: string;
  toEmail: string;
  toName: string;
  subject: string;
  html: string;
}): Promise<void> {
  await graphRequest('POST', `/users/${encodeURIComponent(params.fromUser)}/sendMail`, {
    message: {
      subject: params.subject,
      body: { contentType: 'HTML', content: params.html },
      toRecipients: [{ emailAddress: { address: params.toEmail, name: params.toName } }]
    },
    saveToSentItems: true
  });
}
