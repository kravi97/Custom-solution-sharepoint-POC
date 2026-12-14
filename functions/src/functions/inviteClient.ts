import { app, HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';
import { getCaller, isAllowedManager } from '../shared/auth';
import { buildInvitationEmail } from '../shared/brandedEmail';
import { findUserByEmail, inviteGuest } from '../shared/graph';
import {
  hasAccepted,
  isPendingAcceptance,
  preGrantInviteAccess,
  provisionAcceptedInvite,
  provisionFailureUpdate
} from '../shared/provisionInvite';
import { sendBrandedMail } from '../shared/sendBrandedMail';
import { config } from '../shared/config';
import { isMicrosoftPersonalAccount } from '../shared/msa';
import { isValidEmail, parseSiteUrl, resolveLoginUrl } from '../shared/site';
import { InviteEntity, listInvitesForSite, mergeInvite, partitionFor, upsertInvite } from '../shared/store';

/**
 * Post-redeem landing must authenticate against WAi (SharePoint), never bare My Apps.
 * My Apps (2793995e) + /common/reprocess → "Microsoft Services" AADSTS50020 for Outlook MSA.
 */
function resolveRedeemLanding(loginUrl: string, req: HttpRequest): string {
  if (config.inviteRedeemLandingUrlOverride) return config.inviteRedeemLandingUrlOverride;
  if (config.inviteHoldingPageEnabled) {
    // Hold the guest on our page first (see config.inviteHoldingPageEnabled), then forward to SharePoint.
    const origin = new URL(req.url).origin.replace(/^http:/i, 'https:');
    const params = new URLSearchParams({ to: loginUrl, since: String(Date.now()) });
    return `${origin}/api/inviteAccepted?${params.toString()}`;
  }
  return loginUrl;
}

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

async function markSupersededPending(
  siteName: string,
  email: string,
  keepRowKey: string
): Promise<void> {
  const rows = await listInvitesForSite(siteName);
  for (const r of rows) {
    if (
      r.email.toLowerCase() === email &&
      r.status === 'Pending' &&
      r.rowKey !== keepRowKey
    ) {
      await upsertInvite({
        ...r,
        status: 'Failed',
        lastError: 'Superseded by a newer invitation.'
      });
    }
  }
}

/**
 * POST /api/invite
 * Creates/refreshes the Entra B2B invitation and records a Pending row, OR if the guest
 * already accepted in this tenant, grants site access immediately and sends welcome.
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

    const existingRows = await listInvitesForSite(site.siteName);
    const existingCompleted = existingRows.find(
      (r) => r.email.toLowerCase() === email && r.status === 'Completed'
    );
    if (existingCompleted) {
      return json(409, { error: `${email} already has access through ${site.groupName}.` });
    }

    // Already a guest/member who accepted in this tenant? Grant access now — no redeem needed.
    const directoryUser = await findUserByEmail(email);
    if (directoryUser && hasAccepted(directoryUser)) {
      const entity: InviteEntity = {
        partitionKey: partitionFor(site.siteName),
        rowKey: directoryUser.id,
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
      // Reuse flags if we already tracked this user for this site.
      const prior = existingRows.find((r) => r.rowKey === directoryUser.id);
      if (prior) {
        entity.groupAdded = !!prior.groupAdded;
        entity.siteAccessGranted = !!prior.siteAccessGranted;
        entity.createdAt = prior.createdAt || entity.createdAt;
        entity.attempts = prior.attempts ?? 0;
      }
      await markSupersededPending(site.siteName, email, directoryUser.id);
      await upsertInvite(entity);

      try {
        await provisionAcceptedInvite(entity, context);
      } catch (e) {
        context.error(`Immediate provision failed for ${email}`, e);
        await mergeInvite(entity.partitionKey, entity.rowKey, provisionFailureUpdate(entity, e));
        return json(500, {
          error:
            'The user already exists in the directory but access could not be granted yet. The system will retry automatically.'
        });
      }

      context.log(`Existing accepted user ${email} provisioned for ${site.siteName} by ${caller.upn}`);
      return json(200, {
        status: 'Completed',
        email,
        siteName: site.siteName,
        groupName: site.groupName,
        message:
          'This person already had a Microsoft guest account. Access was granted and a welcome email was sent.'
      });
    }

    const hadPendingInvite = existingRows.some(
      (r) => r.email.toLowerCase() === email && r.status === 'Pending'
    );
    const isMsa = isMicrosoftPersonalAccount(email);

    // Reset redemption whenever we have a stuck guest object so the NEW invitation stores
    // SharePoint (WAi) as inviteRedirectUrl — old invites still redirect to My Apps forever.
    const pendingGuestId =
      directoryUser && isPendingAcceptance(directoryUser)
        ? directoryUser.id
        : directoryUser && isMsa && !hasAccepted(directoryUser)
          ? directoryUser.id
          : existingRows.find((r) => r.email.toLowerCase() === email && r.status === 'Pending')?.rowKey;

    const redeemLanding = resolveRedeemLanding(loginUrl, req);
    context.log(
      `Invite ${email}: msa=${isMsa} reset=${!!pendingGuestId} landing=${redeemLanding}`
    );

    // Create or refresh Entra invitation + redeem URL (works for new and pending guests).
    // Custom branded mail only — Microsoft's plain invite email is suppressed.
    let invited: { userId: string; inviteRedeemUrl?: string };
    try {
      invited = await inviteGuest({
        email,
        displayName: name,
        redirectUrl: redeemLanding,
        sendInvitationMessage: false,
        resetRedemption: !!pendingGuestId,
        existingUserId: pendingGuestId
      });
    } catch (inviteError) {
      // resetRedemption can fail for some directory states; fall back to a normal invite.
      if (pendingGuestId) {
        context.warn(
          `resetRedemption failed for ${email}; retrying without reset. ${
            inviteError instanceof Error ? inviteError.message : String(inviteError)
          }`
        );
        invited = await inviteGuest({
          email,
          displayName: name,
          redirectUrl: redeemLanding,
          sendInvitationMessage: false
        });
      } else {
        throw inviteError;
      }
    }

    if (!invited.inviteRedeemUrl) {
      throw new Error('Graph did not return an invite redeem URL for the branded invitation email.');
    }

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
    const priorPending = existingRows.find(
      (r) => r.rowKey === invited.userId && r.status === 'Pending'
    );
    if (priorPending) {
      entity.createdAt = priorPending.createdAt || entity.createdAt;
      entity.groupAdded = !!priorPending.groupAdded;
      entity.siteAccessGranted = !!priorPending.siteAccessGranted;
    }

    await markSupersededPending(site.siteName, email, invited.userId);
    await upsertInvite(entity);

    const { subject, html } = buildInvitationEmail({
      managerName: caller.name || caller.upn,
      siteName: site.siteName,
      acceptUrl: invited.inviteRedeemUrl,
      portalUrl: loginUrl
    });

    try {
      await sendBrandedMail(
        {
          fromUser: caller.upn,
          toEmail: email,
          toName: name,
          subject,
          html
        },
        context
      );
    } catch (mailError) {
      context.error(`Branded invite email failed for ${email}`, mailError);
      await upsertInvite({
        ...entity,
        status: 'Failed',
        lastError: 'Guest was created but the invitation email could not be sent.'
      });
      return json(500, {
        error:
          'The guest account was created but the invitation email could not be sent. Check mailbox permissions or FALLBACK_SENDER_UPN.'
      });
    }

    // Grant access now so the Accept redirect to SharePoint works immediately, without
    // waiting for the 5-minute timer. Never fails the request; the timer is the fallback
    // and still sends the welcome email and marks the invite Completed after acceptance.
    await preGrantInviteAccess(entity, context);

    context.log(
      `Branded invite ${hadPendingInvite || pendingGuestId ? 're-sent' : 'sent'} to ${email} for ${site.siteName} by ${caller.upn}; redeemLanding=${redeemLanding}`
    );
    return json(200, {
      status: 'Pending',
      email,
      siteName: site.siteName,
      groupName: site.groupName,
      redeemLandingUrl: redeemLanding,
      isMicrosoftAccount: isMsa,
      redemptionReset: !!pendingGuestId,
      message: hadPendingInvite || pendingGuestId
        ? 'Invitation re-sent with a fresh Accept link (redirect = SharePoint, not My Apps). Client must use the newest email only — old Accept links still fail with Microsoft Services / 2793995e.'
        : 'Invitation sent. Client must click Accept Invitation in this email only.'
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
