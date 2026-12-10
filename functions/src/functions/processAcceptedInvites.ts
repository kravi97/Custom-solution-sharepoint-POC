import { app, InvocationContext, Timer } from '@azure/functions';
import { config } from '../shared/config';
import {
  addGroupMember,
  createSecurityGroup,
  findSecurityGroup,
  getUser,
  GraphError,
  sendMail
} from '../shared/graph';
import { ensureGroupHasSiteAccess } from '../shared/sharepoint';
import { InviteEntity, listPendingInvites, mergeInvite } from '../shared/store';
import { buildWelcomeEmail } from '../shared/welcomeEmail';

/** True once the invited person can be added to a group. */
function hasAccepted(user: { userType?: string; externalUserState?: string | null }): boolean {
  if (user.externalUserState === 'Accepted') return true;
  // Existing tenant members have no external state - nothing to wait for.
  return user.userType === 'Member' && !user.externalUserState;
}

function describe(e: unknown): string {
  return (e instanceof Error ? e.message : String(e)).slice(0, 500);
}

async function sendWelcome(invite: InviteEntity, context: InvocationContext): Promise<void> {
  const { subject, html } = buildWelcomeEmail({
    clientName: invite.name,
    clientEmail: invite.email,
    managerName: invite.requestedByName || invite.requestedByUpn,
    siteName: invite.siteName,
    loginUrl: invite.loginUrl
  });

  try {
    await sendMail({ fromUser: invite.requestedByUpn, toEmail: invite.email, toName: invite.name, subject, html });
  } catch (e) {
    const fallback = config.fallbackSenderUpn;
    const senderProblem = e instanceof GraphError && [400, 403, 404].includes(e.status);
    if (fallback && senderProblem && fallback.toLowerCase() !== invite.requestedByUpn.toLowerCase()) {
      context.warn(`Sending as ${invite.requestedByUpn} failed (${describe(e)}); using ${fallback}.`);
      await sendMail({ fromUser: fallback, toEmail: invite.email, toName: invite.name, subject, html });
      return;
    }
    throw e;
  }
}

async function processInvite(invite: InviteEntity, context: InvocationContext): Promise<void> {
  const { partitionKey, rowKey } = invite;

  // Give up on invitations that were never accepted.
  const ageDays = (Date.now() - new Date(invite.createdAt).getTime()) / 86_400_000;
  if (ageDays > config.pendingExpiryDays) {
    await mergeInvite(partitionKey, rowKey, { status: 'Expired', lastError: 'Invitation was not accepted in time.' });
    return;
  }

  const user = await getUser(rowKey);
  if (!user) {
    await mergeInvite(partitionKey, rowKey, { status: 'Failed', lastError: 'The invited user no longer exists in the directory.' });
    return;
  }
  if (!hasAccepted(user)) return; // still waiting

  try {
    let group = await findSecurityGroup(invite.groupName);

    if (!invite.groupAdded) {
      if (!group) {
        group = await createSecurityGroup(
          invite.groupName,
          `Client users with access to ${invite.siteName} (managed by the Invite Client solution)`
        );
        context.log(`Created group ${invite.groupName} (${group.id})`);
      }
      await addGroupMember(group.id, rowKey);
      await mergeInvite(partitionKey, rowKey, { groupAdded: true });
      invite.groupAdded = true;
      context.log(`Added ${invite.email} to ${invite.groupName}`);
    }

    // The group only grants access once SharePoint knows about it, so add it to the site's
    // Visitors (or Members) group before telling the client they can log in.
    if (config.grantSiteAccess && !invite.siteAccessGranted) {
      if (!group) throw new Error(`Group ${invite.groupName} was not found.`);
      await ensureGroupHasSiteAccess(invite.siteUrl, group.id);
      await mergeInvite(partitionKey, rowKey, { siteAccessGranted: true });
      invite.siteAccessGranted = true;
      context.log(`${invite.groupName} has ${config.siteAccessLevel} access to ${invite.siteUrl}`);
    }

    await sendWelcome(invite, context);
    await mergeInvite(partitionKey, rowKey, {
      status: 'Completed',
      completedAt: new Date().toISOString(),
      lastError: ''
    });
  } catch (e) {
    const attempts = (invite.attempts ?? 0) + 1;
    const failed = attempts >= config.maxAttempts;
    context.error(`Processing ${invite.email} (${invite.siteName}) failed, attempt ${attempts}`, e);
    await mergeInvite(partitionKey, rowKey, {
      attempts,
      lastError: describe(e),
      status: failed ? 'Failed' : 'Pending'
    });
  }
}

/** Runs every 5 minutes: finishes onboarding for guests who have accepted their invitation. */
async function processAcceptedInvites(_timer: Timer, context: InvocationContext): Promise<void> {
  const pending = await listPendingInvites();
  context.log(`Pending invitations: ${pending.length}`);

  for (const invite of pending) {
    try {
      await processInvite(invite, context);
    } catch (e) {
      // One bad row must not stop the rest.
      context.error(`Unexpected error for ${invite.email}`, e);
    }
  }
}

app.timer('processAcceptedInvites', {
  schedule: '0 */5 * * * *',
  runOnStartup: false,
  handler: processAcceptedInvites
});
