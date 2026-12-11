import { app, HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';
import { getCaller, isAllowedManager } from '../shared/auth';
import { inviteGuest } from '../shared/graph';
import { isValidEmail, parseSiteUrl, resolveLoginUrl } from '../shared/site';
import { InviteEntity, listInvitesForSite, partitionFor, upsertInvite } from '../shared/store';

interface InviteBody {
  name?: string;
  email?: string;
  siteUrl?: string;
  pageUrl?: string;
}

function clean(value: unknown, max: number): string {
  return String(value ?? '').replace(/[\u0000-\u001f\u007f]/g, '').trim().slice(0, max);
}

function json(status: number, body: unknown): HttpResponseInit {
  return { status, jsonBody: body };
}

/**
 * POST /api/invite
 * Sends the Entra B2B invitation and records a Pending row. The group is created later,
 * after the guest accepts (see processAcceptedInvites).
 */
async function inviteClient(req: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  const caller = getCaller(req);
  if (!caller) return json(401, { error: 'Not authenticated.' });

  try {
    if (!(await isAllowedManager(caller))) {
      return json(403, { error: 'You are not allowed to invite clients.' });
    }

    let body: InviteBody;
    try {
      body = (await req.json()) as InviteBody;
    } catch {
      return json(400, { error: 'Request body must be JSON.' });
    }

    const name = clean(body.name, 100);
    const email = clean(body.email, 254).toLowerCase();
    if (!name) return json(400, { error: 'Name is required.' });
    if (!isValidEmail(email)) return json(400, { error: 'A valid email address is required.' });

    let site;
    try {
      site = parseSiteUrl(clean(body.siteUrl, 500));
    } catch (e) {
      return json(400, { error: (e as Error).message });
    }
    const loginUrl = resolveLoginUrl(site, clean(body.pageUrl, 1000) || undefined);

    // Same person already invited from this site?
    const existing = (await listInvitesForSite(site.siteName)).find(
      (r) => r.email.toLowerCase() === email && r.status !== 'Failed' && r.status !== 'Expired'
    );
    if (existing?.status === 'Completed') {
      return json(409, { error: `${email} already has access through ${site.groupName}.` });
    }

    const invited = await inviteGuest({
      email,
      displayName: name,
      redirectUrl: loginUrl,
      message:
        `${caller.name} has invited you to the ${site.siteName} portal. ` +
        `Accept the invitation to get access. After accepting you will be taken to ${loginUrl}`
    });

    const entity: InviteEntity = {
      partitionKey: partitionFor(site.siteName),
      rowKey: invited.userId,
      name,
      email,
      siteUrl: site.siteUrl,
      siteName: site.siteName,
      groupName: site.groupName,
      loginUrl,
      requestedByUpn: caller.upn,
      requestedByName: caller.name,
      status: 'Pending',
      groupAdded: false,
      siteAccessGranted: false,
      attempts: 0,
      lastError: '',
      createdAt: new Date().toISOString(),
      completedAt: ''
    };
    await upsertInvite(entity);

    context.log(`Invite sent to ${email} for ${site.siteName} by ${caller.upn}`);
    return json(200, {
      status: 'Pending',
      email,
      siteName: site.siteName,
      groupName: site.groupName,
      message: 'Invitation sent. The user is added to the group after they accept it.'
    });
  } catch (e) {
    context.error('inviteClient failed', e);
    return json(500, { error: 'The invitation could not be sent. Please try again or contact an administrator.' });
  }
}

app.http('inviteClient', {
  methods: ['POST'],
  authLevel: 'anonymous', // Authentication is enforced by App Service Authentication (Easy Auth).
  route: 'invite',
  handler: inviteClient
});
