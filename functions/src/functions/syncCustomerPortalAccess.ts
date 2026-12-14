import { app, InvocationContext, Timer } from '@azure/functions';
import { config } from '../shared/config';
import { findSecurityGroup } from '../shared/graph';
import { ensureGroupHasSiteAccess, ensureGroupHasWholeSiteAccess } from '../shared/sharepoint';
import { listCompletedInviteSites } from '../shared/store';

/**
 * Periodically re-applies customer SharePoint access for sites that already have Completed invites.
 * Needed so existing portals pick up scoped + own-items settings without a new invitation.
 */
async function syncCustomerPortalAccess(_timer: Timer, context: InvocationContext): Promise<void> {
  if (!config.grantSiteAccess) {
    context.log('GRANT_SITE_ACCESS is false; skipping portal access sync.');
    return;
  }

  const sites = await listCompletedInviteSites();
  context.log(`Syncing customer portal access for ${sites.length} site(s); mode=${config.siteAccessMode}`);

  for (const invite of sites) {
    try {
      const group = await findSecurityGroup(invite.groupName);
      if (!group) {
        context.warn(`No Entra group ${invite.groupName} for ${invite.siteUrl}`);
        continue;
      }
      if (config.siteAccessMode === 'site') {
        await ensureGroupHasWholeSiteAccess(invite.siteUrl, group.id);
      } else {
        await ensureGroupHasSiteAccess(invite.siteUrl, group.id);
      }
      context.log(`Synced ${invite.groupName} on ${invite.siteUrl}`);
    } catch (e) {
      context.error(
        `Failed syncing ${invite.groupName} on ${invite.siteUrl}: ${
          e instanceof Error ? e.message : String(e)
        }`
      );
    }
  }
}

app.timer('syncCustomerPortalAccess', {
  schedule: '0 15 * * * *', // hourly at :15 — idempotent and light
  runOnStartup: false,
  handler: syncCustomerPortalAccess
});
