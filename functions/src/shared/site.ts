import { config } from './config';

export interface SiteInfo {
  /** Normalised site collection URL, e.g. https://waii.sharepoint.com/sites/ClientMgmtPortal1 */
  siteUrl: string;
  /** Last URL segment, e.g. ClientMgmtPortal1 */
  siteName: string;
  /** e.g. ClientMgmtPortal1-Customer */
  groupName: string;
}

const SITE_NAME_PATTERN = /^[A-Za-z0-9][A-Za-z0-9_.-]{0,79}$/;

/**
 * Validates a SharePoint site collection URL and derives the group name from it.
 * Accepts only https://<allowed host>/sites/<name> or /teams/<name> (a deeper path is trimmed).
 */
export function parseSiteUrl(raw: string): SiteInfo {
  let url: URL;
  try {
    url = new URL(raw);
  } catch {
    throw new Error('siteUrl is not a valid URL.');
  }

  const allowedHost = config.allowedSharePointHost;
  if (!allowedHost) throw new Error('ALLOWED_SHAREPOINT_HOST is not configured.');
  if (url.protocol !== 'https:' || url.hostname.toLowerCase() !== allowedHost) {
    throw new Error('siteUrl is not on the allowed SharePoint host.');
  }

  const segments = url.pathname.split('/').filter(Boolean);
  const kind = (segments[0] ?? '').toLowerCase();
  if ((kind !== 'sites' && kind !== 'teams') || !segments[1]) {
    throw new Error('siteUrl must be a site collection URL such as /sites/<SiteName>.');
  }

  let siteName: string;
  try {
    siteName = decodeURIComponent(segments[1]);
  } catch {
    throw new Error('siteUrl contains an invalid site name.');
  }
  if (!SITE_NAME_PATTERN.test(siteName)) {
    throw new Error('The site name contains characters that cannot be used in a group name.');
  }

  return {
    siteUrl: `https://${url.hostname}/${segments[0]}/${segments[1]}`,
    siteName,
    groupName: `${siteName}${config.groupSuffix}`
  };
}

/**
 * The URL clients land on after accepting the invitation, and the link in the welcome email.
 * Uses the configured landing page of the site (LANDING_PAGE_PATH). If that is turned off, falls back to
 * the page the manager invited from (when it belongs to the same site collection), else the site URL.
 */
export function resolveLoginUrl(site: SiteInfo, pageUrl?: string): string {
  const landing = config.landingPagePath;
  if (landing) return `${site.siteUrl}${landing}`;

  if (!pageUrl) return site.siteUrl;
  try {
    const u = new URL(pageUrl);
    const base = new URL(site.siteUrl);
    const sameHost = u.hostname.toLowerCase() === base.hostname.toLowerCase();
    const underSite =
      u.pathname.toLowerCase() === base.pathname.toLowerCase() ||
      u.pathname.toLowerCase().startsWith(base.pathname.toLowerCase() + '/');
    if (u.protocol === 'https:' && sameHost && underSite) {
      return `${u.origin}${u.pathname}`;
    }
  } catch {
    // fall through
  }
  return site.siteUrl;
}

const EMAIL_PATTERN = /^[^\s@<>()[\]\\,;:"]+@[^\s@<>()[\]\\,;:"]+\.[^\s@<>()[\]\\,;:"]+$/;

export function isValidEmail(value: string): boolean {
  return value.length <= 254 && EMAIL_PATTERN.test(value);
}
