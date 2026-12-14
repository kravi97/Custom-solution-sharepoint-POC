import type { InvocationContext } from '@azure/functions';
import { config } from './config';
import {
  addGroupMember,
  createSecurityGroup,
  findSecurityGroup,
  type GraphUser
} from './graph';
import { ensureGroupHasSiteAccess, ensureGroupHasWholeSiteAccess } from './sharepoint';
import { sendBrandedMail } from './sendBrandedMail';
import { InviteEntity, mergeInvite } from './store';
import { buildWelcomeEmail } from './welcomeEmail';

/** True once the invited person can be added to a group. */
export function hasAccepted(user: {
  userType?: string;
  externalUserState?: string | null;
}): boolean {
  if (user.externalUserState === 'Accepted') return true;
  // Existing tenant members have no external state — nothing to wait for.
  return user.userType === 'Member' && !user.externalUserState;
}

export function isPendingAcceptance(user: GraphUser): boolean {
  return (user.externalUserState ?? '').toLowerCase() === 'pendingacceptance';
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

  await sendBrandedMail(
    {
      fromUser: invite.requestedByUpn,
      toEmail: invite.email,
      toName: invite.name,
      subject,
      html
    },
    context
  );
}

/**
 * Adds the guest to the customer group, grants site access, sends welcome, marks Completed.
 * Safe to call when the user has already accepted (or is a Member).
 */
export async function provisionAcceptedInvite(
  invite: InviteEntity,
  context: InvocationContext
): Promise<void> {
  const { partitionKey, rowKey } = invite;
  await ensureInviteAccess(invite, context);

  await sendWelcome(invite, context);
  await mergeInvite(partitionKey, rowKey, {
    status: 'Completed',
    completedAt: new Date().toISOString(),
    lastError: ''
  });
}

/**
 * Grants site access right after the invitation is sent, before the guest accepts.
 * Entra lets a guest who has not accepted yet be a group member; they cannot sign in until
 * they accept. When Accept redirects them to SharePoint, access already exists, so they no
 * longer see "You need access" while waiting for the 5-minute timer.
 * Best effort: on failure the timer grants access after acceptance, as before.
 */
export async function preGrantInviteAccess(
  invite: InviteEntity,
  context: InvocationContext
): Promise<void> {
  try {
    await ensureInviteAccess(invite, context);
  } catch (e) {
    context.warn(
      `Pre-granting access for ${invite.email} (${invite.siteName}) failed; the timer will retry after acceptance. ${describe(e)}`
    );
  }
}

/** Adds the guest to the customer group and makes sure the group can access the site. Idempotent. */
async function ensureInviteAccess(invite: InviteEntity, context: InvocationContext): Promise<void> {
  const { partitionKey, rowKey } = invite;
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

  // Scoped grant is idempotent — re-run so existing sites pick up portal-only + own-items settings.
  if (config.grantSiteAccess) {
    if (!group) {
      group = await findSecurityGroup(invite.groupName);
      if (!group) throw new Error(`Group ${invite.groupName} was not found.`);
    }
    if (config.siteAccessMode === 'site') {
      await ensureGroupHasWholeSiteAccess(invite.siteUrl, group.id);
      context.log(
        `${invite.groupName} has whole-site ${config.siteAccessLevel} access to ${invite.siteUrl}`
      );
    } else {
      await ensureGroupHasSiteAccess(invite.siteUrl, group.id);
      context.log(
        `${invite.groupName} has scoped portal access on ${invite.siteUrl} ` +
          `(${config.clientPortalListTitles.join(', ')}; own items only)`
      );
    }
    if (!invite.siteAccessGranted) {
      await mergeInvite(partitionKey, rowKey, { siteAccessGranted: true });
      invite.siteAccessGranted = true;
    }
  }
}

export function provisionFailureUpdate(
  invite: InviteEntity,
  e: unknown
): { attempts: number; lastError: string; status: 'Failed' | 'Pending' } {
  const attempts = (invite.attempts ?? 0) + 1;
  const failed = attempts >= config.maxAttempts;
  return {
    attempts,
    lastError: describe(e),
    status: failed ? 'Failed' : 'Pending'
  };
}
