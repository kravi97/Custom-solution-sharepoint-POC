/** Central place for app settings (Function App > Configuration). */

function intSetting(name: string, fallback: number): number {
  const raw = process.env[name];
  const n = raw ? parseInt(raw, 10) : NaN;
  return Number.isFinite(n) && n > 0 ? n : fallback;
}

export const config = {
  /** Only site URLs on this host are accepted, e.g. waii.sharepoint.com */
  get allowedSharePointHost(): string {
    return (process.env.ALLOWED_SHAREPOINT_HOST ?? '').trim().toLowerCase();
  },
  /** Optional: object id of an Entra security group whose members may use the API. */
  get managersGroupId(): string {
    return (process.env.ALLOWED_MANAGERS_GROUP_ID ?? '').trim();
  },
  /** Optional: mailbox used when the requesting manager's mailbox cannot send the welcome email. */
  get fallbackSenderUpn(): string {
    return (process.env.FALLBACK_SENDER_UPN ?? '').trim();
  },
  get pendingExpiryDays(): number {
    return intSetting('PENDING_EXPIRY_DAYS', 30);
  },
  get maxAttempts(): number {
    return intSetting('MAX_ATTEMPTS', 5);
  },
  /** Add the customer group to the SharePoint site's Visitors/Members group (default on). */
  get grantSiteAccess(): boolean {
    return (process.env.GRANT_SITE_ACCESS ?? 'true').trim().toLowerCase() !== 'false';
  },
  /** 'visitors' (read, default) or 'members' (edit). */
  get siteAccessLevel(): 'visitors' | 'members' {
    return (process.env.SITE_ACCESS_LEVEL ?? 'visitors').trim().toLowerCase() === 'members' ? 'members' : 'visitors';
  },
  /** Group name suffix, e.g. ClientMgmtPortal1 + "-Customer". */
  groupSuffix: '-Customer',
  tableName: 'ClientInvites'
};

/** True only when running under Azure Functions Core Tools on a developer machine. */
export function isLocalDevelopment(): boolean {
  return (process.env.AZURE_FUNCTIONS_ENVIRONMENT ?? '').toLowerCase() === 'development';
}
