function esc(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export interface WelcomeEmailModel {
  clientName: string;
  clientEmail: string;
  managerName: string;
  siteName: string;
  loginUrl: string;
}

/** Edit this file to change the welcome email wording. */
export function buildWelcomeEmail(m: WelcomeEmailModel): { subject: string; html: string } {
  const subject = `Welcome - your access to ${m.siteName} is ready`;
  const html = `
<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#1f2937;line-height:1.5">
  <p>Hi ${esc(m.clientName)},</p>
  <p>Thank you for accepting the invitation. Your access to the <strong>${esc(m.siteName)}</strong> portal is now set up.</p>
  <p>To log in, open the link below and sign in with <strong>${esc(m.clientEmail)}</strong>:</p>
  <p><a href="${esc(m.loginUrl)}" style="display:inline-block;padding:10px 18px;background:#0f766e;color:#ffffff;text-decoration:none;border-radius:6px">Open the portal</a></p>
  <p style="color:#6b7280">If the button does not work, copy this address into your browser:<br>${esc(m.loginUrl)}</p>
  <p>If you have any questions, just reply to this email.</p>
  <p>Kind regards,<br>${esc(m.managerName)}</p>
</div>`.trim();
  return { subject, html };
}
