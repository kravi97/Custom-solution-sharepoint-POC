import { app, HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';
import { getCaller, isAllowedManager } from '../shared/auth';
import { parseSiteUrl } from '../shared/site';
import { listInvitesForSite } from '../shared/store';

/** GET /api/invites?siteUrl=... - status rows for one site (newest first). */
async function listInvites(req: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  const caller = getCaller(req);
  if (!caller) return { status: 401, jsonBody: { error: 'Not authenticated.' } };

  try {
    if (!(await isAllowedManager(caller))) {
      return { status: 403, jsonBody: { error: 'You are not allowed to view invitations.' } };
    }

    let site;
    try {
      site = parseSiteUrl(req.query.get('siteUrl') ?? '');
    } catch (e) {
      return { status: 400, jsonBody: { error: (e as Error).message } };
    }

    const rows = await listInvitesForSite(site.siteName);
    return {
      status: 200,
      jsonBody: {
        siteName: site.siteName,
        groupName: site.groupName,
        invites: rows.map((r) => ({
          id: r.rowKey,
          name: r.name,
          email: r.email,
          status: r.status,
          requestedBy: r.requestedByName,
          createdAt: r.createdAt,
          completedAt: r.completedAt,
          // Generic text only; the detailed error stays in the logs and the table.
          error:
            r.status === 'Failed'
              ? 'Setup failed. Check the Function logs or ask an administrator.'
              : r.status === 'Expired'
                ? 'The invitation was not accepted in time.'
                : ''
        }))
      }
    };
  } catch (e) {
    context.error('listInvites failed', e);
    return { status: 500, jsonBody: { error: 'Could not load invitations.' } };
  }
}

app.http('listInvites', {
  methods: ['GET'],
  authLevel: 'anonymous', // Authentication is enforced by App Service Authentication (Easy Auth).
  route: 'invites',
  handler: listInvites
});
