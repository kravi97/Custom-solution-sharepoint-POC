import { app, InvocationContext, Timer } from '@azure/functions';
import { config } from '../shared/config';
import { findSecurityGroup, getUser, removeGroupMember } from '../shared/graph';
import {
  hasAccepted,
  provisionAcceptedInvite,
  provisionFailureUpdate
} from '../shared/provisionInvite';
import { listPendingInvites, mergeInvite } from '../shared/store';

/**
 * Access is granted when the invite is sent (see preGrantInviteAccess). The Entra Accept link
 * never expires, so when our invite expires unaccepted, take the guest back out of the group;
 * otherwise a late Accept would still open the site. Best effort; never blocks expiry.
 */
async function revokePreGrantedAccess(
  invite: import('../shared/store').InviteEntity,
  context: InvocationContext
): Promise<void> {
  if (!invite.groupAdded) return;
  try {
    const user = await getUser(invite.rowKey);
    if (!user || hasAccepted(user)) return; // accepted guests keep their access
    const group = await findSecurityGroup(invite.groupName);
    if (!group) return;
    await removeGroupMember(group.id, invite.rowKey);
    await mergeInvite(invite.partitionKey, invite.rowKey, { groupAdded: false });
    context.log(`Expired invite: removed ${invite.email} from ${invite.groupName}`);
  } catch (e) {
    context.warn(
      `Could not remove expired guest ${invite.email} from ${invite.groupName}: ${
        e instanceof Error ? e.message : String(e)
      }`
    );
  }
}

async function processInvite(invite: import('../shared/store').InviteEntity, context: InvocationContext): Promise<void> {
  const { partitionKey, rowKey } = invite;

  // Give up on invitations that were never accepted.
  const ageDays = (Date.now() - new Date(invite.createdAt).getTime()) / 86_400_000;
  if (ageDays > config.pendingExpiryDays) {
    await revokePreGrantedAccess(invite, context);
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
    await provisionAcceptedInvite(invite, context);
  } catch (e) {
    context.error(`Processing ${invite.email} (${invite.siteName}) failed`, e);
    await mergeInvite(partitionKey, rowKey, provisionFailureUpdate(invite, e));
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
