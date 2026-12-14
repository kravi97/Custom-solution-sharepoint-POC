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
  /** Grant SharePoint access after invite (default on). */
  get grantSiteAccess(): boolean {
    return (process.env.GRANT_SITE_ACCESS ?? 'true').trim().toLowerCase() !== 'false';
  },
  /**
   * How customer access is granted:
   * - scoped (default): landing page + Invoices and documents + Invoice Entries only; own items only
   * - site: legacy Visitors/Members whole-site access
   */
  get siteAccessMode(): 'scoped' | 'site' {
    return (process.env.SITE_ACCESS_MODE ?? 'scoped').trim().toLowerCase() === 'site' ? 'site' : 'scoped';
  },
  /** 'visitors' (read, default) or 'members' (edit). Only used when siteAccessMode is site. */
  get siteAccessLevel(): 'visitors' | 'members' {
    return (process.env.SITE_ACCESS_LEVEL ?? 'visitors').trim().toLowerCase() === 'members' ? 'members' : 'visitors';
  },
  /** Lists/libraries that get Client Contributor + own-items-only for the customer group. */
  get clientPortalListTitles(): string[] {
    const raw = (process.env.CLIENT_PORTAL_LISTS ?? '').trim();
    if (raw) {
      return raw
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean);
    }
    return ['Invoices and documents', 'Invoice Entries'];
  },
  /**
   * Page (relative to the site) where clients land after accepting and that the welcome email links to.
   * Default: /SitePages/Invoices-and-documents.aspx. Set the setting to an empty value to fall back to
   * the page the manager sent the invitation from.
   */
  get landingPagePath(): string {
    const raw = process.env.LANDING_PAGE_PATH;
    if (raw === undefined) return '/SitePages/Invoices-and-documents.aspx';
    const value = raw.trim();
    if (!value) return '';
    const path = value.startsWith('/') ? value : `/${value}`;
    // Only simple relative paths; never allow traversal or other hosts.
    return /^\/[A-Za-z0-9_\-./%]+$/.test(path) && !path.includes('..') ? path : '';
  },
  /**
   * When true, Accept redirects to /api/inviteAccepted, which holds the guest until
   * inviteAccessWaitSeconds have passed since the invitation was sent, then forwards to SharePoint.
   * SharePoint does not see a brand-new guest's group membership for a few minutes, and it remembers
   * the "You need access" answer for that browser session, so arriving too early locks the guest out.
   * Needs /api/inviteAccepted excluded from Easy Auth (globalValidation.excludedPaths). Default off.
   */
  get inviteHoldingPageEnabled(): boolean {
    return (process.env.INVITE_HOLDING_PAGE ?? '').trim().toLowerCase() === 'true';
  },
  /** Minimum time between sending the invite and the guest's first SharePoint visit. Default 5 minutes. */
  get inviteAccessWaitSeconds(): number {
    return Math.min(intSetting('INVITE_ACCESS_WAIT_SECONDS', 300), 1800);
  },
  /** Group name suffix, e.g. ClientMgmtPortal1 + "-Customer". */
  groupSuffix: '-Customer',
  tableName: 'ClientInvites',
  /** Branding shown in invitation + welcome HTML emails (override via app settings). */
  get orgDisplayName(): string {
    return (process.env.ORG_DISPLAY_NAME ?? 'WAi Technologies').trim() || 'WAi Technologies';
  },
  get orgDomain(): string {
    return (process.env.ORG_DOMAIN ?? 'waiin.com').trim() || 'waiin.com';
  },
  /**
   * Entra tenant id (WAi Technologies POC default from docs/invite-client-commands.md).
   */
  get tenantId(): string {
    return (
      (process.env.TENANT_ID ?? process.env.AZURE_TENANT_ID ?? '').trim() ||
      '2dfa4a9c-946e-481a-8a37-6817cebd08ac'
    );
  },
  /**
   * Optional override for Graph inviteRedirectUrl after redeem.
   * Leave unset so invites redirect to the SharePoint portal (loginUrl) — that authenticates
   * against WAi, not My Apps / "Microsoft Services" (app 2793995e).
   *
   * Only set INVITE_REDEEM_LANDING_URL to /api/inviteAccepted after Easy Auth excludes that path
   * (see scripts/Exclude-InviteAcceptedFromEasyAuth.ps1). Never set bare My Apps.
   */
  get inviteRedeemLandingUrlOverride(): string {
    const override = (process.env.INVITE_REDEEM_LANDING_URL ?? '').trim();
    if (!override.startsWith('https://')) return '';
    // Guard: bare My Apps without tenant context breaks Outlook/MSA guests.
    if (/^https:\/\/myapplications\.microsoft\.com\/?$/i.test(override)) return '';
    if (/^https:\/\/myapps\.microsoft\.com\/?$/i.test(override)) return '';
    return override.replace(/\/+$/, '');
  }
};

/** True only when running under Azure Functions Core Tools on a developer machine. */
export function isLocalDevelopment(): boolean {
  return (process.env.AZURE_FUNCTIONS_ENVIRONMENT ?? '').toLowerCase() === 'development';
}
