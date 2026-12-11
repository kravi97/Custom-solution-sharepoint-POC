/**
 * Branded HTML email templates for:
 * 1) Invitation (accept Entra B2B redeem link)
 * 2) Site access / welcome (portal login link after accept)
 *
 * Uses table + inline CSS for Outlook / Gmail compatibility.
 */

import { config } from './config';
import { WAI_LOGO_CONTENT_ID } from './waiLogo';

function esc(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/** Strip protocol for display-friendly URLs in the yellow box. */
function displayUrl(url: string): string {
  return url.replace(/^https?:\/\//i, '');
}

export interface Branding {
  orgName: string;
  orgDomain: string;
}

export function getBranding(): Branding {
  return {
    orgName: config.orgDisplayName,
    orgDomain: config.orgDomain
  };
}

export interface InvitationEmailModel {
  managerName: string;
  siteName: string;
  /** Entra invite redeem URL (Accept invitation button). */
  acceptUrl: string;
  /** Portal page shown in "After you accept". */
  portalUrl: string;
  branding?: Branding;
}

export interface WelcomeEmailModel {
  clientName: string;
  clientEmail: string;
  managerName: string;
  siteName: string;
  loginUrl: string;
  branding?: Branding;
}

function wrapBrandedCard(opts: {
  branding: Branding;
  heading: string;
  subtext: string;
  buttonLabel: string;
  buttonUrl: string;
  afterBadge: string;
  afterTitle: string;
  afterUrl: string;
  /** When false, portal URL is plain text only (avoids AADSTS50020 from opening SharePoint before redeem). */
  afterUrlClickable: boolean;
  afterHint?: string;
}): string {
  const b = opts.branding;
  const afterDisplay = displayUrl(opts.afterUrl);

  const logoSrc = `cid:${WAI_LOGO_CONTENT_ID}`;

  const afterLinkOrText = opts.afterUrlClickable
    ? `<a href="${esc(opts.afterUrl)}" style="font-size:13px;line-height:1.4;color:#2563eb;text-decoration:underline;word-break:break-all;">
                        ${esc(afterDisplay)}
                      </a>`
    : `<div style="font-size:13px;line-height:1.4;color:#475569;word-break:break-all;">
                        ${esc(afterDisplay)}
                      </div>`;

  const afterHint = opts.afterHint
    ? `<div style="margin:8px 0 0 0;font-size:12px;line-height:1.45;color:#92400e;">
                        ${esc(opts.afterHint)}
                      </div>`
    : '';

  return `
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>${esc(opts.heading)}</title>
</head>
<body style="margin:0;padding:0;background:#e8eef5;font-family:'Segoe UI',Helvetica,Arial,sans-serif;">
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#e8eef5;padding:24px 12px;">
    <tr>
      <td align="center">
        <table role="presentation" width="560" cellpadding="0" cellspacing="0" border="0" style="max-width:560px;width:100%;background:#ffffff;border:1px solid #c5d4e8;border-radius:6px;overflow:hidden;">
          <!-- Header: org logo + domain (matches branded invite mock) -->
          <tr>
            <td style="background:#ffffff;padding:18px 24px 0 24px;">
              <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
                <tr>
                  <td align="left" valign="middle" style="padding:0 0 14px 0;">
                    <img src="${logoSrc}" alt="${esc(b.orgName)}" width="168" height="65"
                         style="display:block;border:0;outline:none;text-decoration:none;width:168px;height:65px;max-width:168px;" />
                  </td>
                  <td align="right" valign="middle" style="padding:0 0 14px 0;font-size:13px;font-weight:500;color:#64748b;">
                    ${esc(b.orgDomain)}
                  </td>
                </tr>
              </table>
              <div style="height:3px;line-height:3px;background:#f97316;font-size:0;">&nbsp;</div>
            </td>
          </tr>

          <!-- Body -->
          <tr>
            <td style="padding:24px 28px 8px 28px;">
              <h1 style="margin:0 0 12px 0;font-size:22px;line-height:1.35;font-weight:700;color:#1a2744;">
                ${esc(opts.heading)}
              </h1>
              <p style="margin:0 0 22px 0;font-size:15px;line-height:1.55;color:#64748b;">
                ${esc(opts.subtext)}
              </p>

              <!-- CTA -->
              <table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin:0 0 26px 0;">
                <tr>
                  <td align="center" bgcolor="#1e3a8a" style="border-radius:8px;">
                    <a href="${esc(opts.buttonUrl)}"
                       style="display:inline-block;padding:12px 22px;font-size:15px;font-weight:700;color:#ffffff;text-decoration:none;border-radius:8px;background:#1e3a8a;">
                      ${esc(opts.buttonLabel)}
                    </a>
                  </td>
                </tr>
              </table>

              <!-- Portal / access callout -->
              <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:0 0 18px 0;border:1px solid #f0c14b;border-radius:6px;background:#fffdf5;">
                <tr>
                  <td style="padding:0;">
                    <div style="display:inline-block;background:#f0c14b;color:#1a2744;font-size:12px;font-weight:700;padding:4px 10px;border-radius:6px 0 6px 0;">
                      ${esc(opts.afterBadge)}
                    </div>
                    <div style="padding:12px 14px 14px 14px;">
                      <div style="font-size:14px;font-weight:700;color:#1a2744;margin:0 0 4px 0;">
                        ${esc(opts.afterTitle)}
                      </div>
                      ${afterLinkOrText}
                      ${afterHint}
                    </div>
                  </td>
                </tr>
              </table>

              <!-- Trust warning -->
              <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:0 0 8px 0;border:1px solid #f5c2c0;background:#fde8e4;border-radius:6px;">
                <tr>
                  <td style="padding:12px 14px;font-size:13px;line-height:1.45;color:#7c2d12;">
                    <strong style="color:#9a3412;">Were you expecting this?</strong>
                    Accept only if you trust the sender and ${esc(b.orgName)}. If not, proceed with caution.
                  </td>
                </tr>
              </table>
            </td>
          </tr>

          <!-- Footer -->
          <tr>
            <td style="padding:8px 28px 24px 28px;">
              <p style="margin:0;padding:0;font-size:11px;line-height:1.55;color:#94a3b8;text-align:center;">
                This message was sent on behalf of ${esc(b.orgName)} (${esc(b.orgDomain)}).<br/>
                Microsoft Entra facilitates guest invitations. If you did not expect this email, you can ignore it.<br/>
                Do not forward invitation links. Microsoft Corporation facilitates this communication.
              </p>
            </td>
          </tr>
        </table>
      </td>
    </tr>
  </table>
</body>
</html>`.trim();
}

/** B2B invitation email (Accept invitation → redeem URL). */
export function buildInvitationEmail(m: InvitationEmailModel): { subject: string; html: string } {
  const branding = m.branding ?? getBranding();
  const heading = `${m.managerName} invited you to ${m.siteName}`;
  const subject = `${m.managerName} invited you to ${m.siteName}`;
  const html = wrapBrandedCard({
    branding,
    heading,
    subtext: `Click Accept Invitation below and sign in with the same email this message was sent to. Do not open the SharePoint site link until you have finished accepting — that causes a sign-in error.`,
    buttonLabel: 'Accept Invitation',
    buttonUrl: m.acceptUrl,
    afterBadge: 'After you accept',
    afterTitle: 'Invoices and documents',
    afterUrl: m.portalUrl,
    afterUrlClickable: false,
    afterHint:
      'This address is for reference only. Use Accept Invitation above first. You will receive a separate welcome email with an Open the portal button after access is ready.'
  });
  return { subject, html };
}

/** Site access / welcome email after the guest accepts and access is granted. */
export function buildWelcomeEmail(m: WelcomeEmailModel): { subject: string; html: string } {
  const branding = m.branding ?? getBranding();
  const heading = `Your access to ${m.siteName} is ready`;
  const subject = `Welcome — your access to ${m.siteName} is ready`;
  const html = wrapBrandedCard({
    branding,
    heading,
    subtext: `Hi ${m.clientName}, thank you for accepting the invitation. Sign in with ${m.clientEmail} to open the ${m.siteName} portal and view your invoices and documents.`,
    buttonLabel: 'Open the portal',
    buttonUrl: m.loginUrl,
    afterBadge: 'Your portal',
    afterTitle: 'Invoices and documents',
    afterUrl: m.loginUrl,
    afterUrlClickable: true
  });
  return { subject, html };
}
