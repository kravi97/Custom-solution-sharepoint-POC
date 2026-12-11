import { app, HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';
import { config } from '../shared/config';

function esc(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * GET /api/inviteAccepted
 * Anonymous success page used as Graph inviteRedirectUrl after the guest redeems.
 * Avoids My Apps (Microsoft Services AADSTS50020) and SharePoint before access is granted.
 */
async function inviteAccepted(
  _req: HttpRequest,
  _context: InvocationContext
): Promise<HttpResponseInit> {
  const org = esc(config.orgDisplayName);
  const domain = esc(config.orgDomain);

  const html = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Invitation accepted — ${org}</title>
</head>
<body style="margin:0;padding:0;background:#e8eef5;font-family:'Segoe UI',Helvetica,Arial,sans-serif;">
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#e8eef5;padding:40px 16px;">
    <tr>
      <td align="center">
        <table role="presentation" width="520" cellpadding="0" cellspacing="0" border="0" style="max-width:520px;width:100%;background:#ffffff;border:1px solid #c5d4e8;border-radius:8px;">
          <tr>
            <td style="padding:28px 28px 8px 28px;">
              <div style="height:3px;line-height:3px;background:#f97316;font-size:0;margin:0 0 20px 0;">&nbsp;</div>
              <h1 style="margin:0 0 12px 0;font-size:22px;line-height:1.35;font-weight:700;color:#1a2744;">
                Invitation accepted
              </h1>
              <p style="margin:0 0 14px 0;font-size:15px;line-height:1.55;color:#64748b;">
                Thank you. Your Microsoft account is now linked with <strong style="color:#1a2744;">${org}</strong> (${domain}).
              </p>
              <p style="margin:0 0 14px 0;font-size:15px;line-height:1.55;color:#64748b;">
                Access to invoices and documents is being prepared. You will receive a separate
                <strong style="color:#1a2744;">welcome email</strong> with an
                <strong style="color:#1a2744;">Open the portal</strong> button when it is ready
                (usually within a few minutes).
              </p>
              <p style="margin:0 0 8px 0;font-size:13px;line-height:1.5;color:#92400e;background:#fffdf5;border:1px solid #f0c14b;border-radius:6px;padding:12px 14px;">
                Do not open SharePoint site links from the invitation email until you receive the welcome email.
                Opening the site too early can cause a sign-in error.
              </p>
            </td>
          </tr>
          <tr>
            <td style="padding:8px 28px 28px 28px;">
              <p style="margin:0;font-size:11px;line-height:1.5;color:#94a3b8;text-align:center;">
                You can close this window. ${org} will email you when portal access is ready.
              </p>
            </td>
          </tr>
        </table>
      </td>
    </tr>
  </table>
</body>
</html>`;

  return {
    status: 200,
    headers: {
      'Content-Type': 'text/html; charset=utf-8',
      'Cache-Control': 'no-store'
    },
    body: html
  };
}

app.http('inviteAccepted', {
  methods: ['GET'],
  authLevel: 'anonymous',
  route: 'inviteAccepted',
  handler: inviteAccepted
});
