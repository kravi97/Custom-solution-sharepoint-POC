/* eslint-disable no-console */
'use strict';

const assert = require('assert');
const fs = require('fs');
const path = require('path');

const root = path.join(__dirname, '..');
const dist = path.join(root, 'dist', 'src');

function mustExist(rel) {
  const p = path.join(dist, rel);
  assert.ok(fs.existsSync(p), `missing build output: ${rel}`);
  return require(p);
}

const logo = mustExist('shared/waiLogo.js');
const branded = mustExist('shared/brandedEmail.js');
const welcome = mustExist('shared/welcomeEmail.js');
const sendBranded = mustExist('shared/sendBrandedMail.js');
const graphSrc = fs.readFileSync(path.join(root, 'src', 'shared', 'graph.ts'), 'utf8');
const inviteSrc = fs.readFileSync(path.join(root, 'src', 'functions', 'inviteClient.ts'), 'utf8');
const processSrc = fs.readFileSync(path.join(root, 'src', 'functions', 'processAcceptedInvites.ts'), 'utf8');
const sendSrc = fs.readFileSync(path.join(root, 'src', 'shared', 'sendBrandedMail.ts'), 'utf8');

const checks = [];
function check(name, fn) {
  try {
    fn();
    checks.push({ name, ok: true });
  } catch (e) {
    checks.push({ name, ok: false, error: e.message || String(e) });
  }
}

check('PNG magic bytes', () => {
  const buf = Buffer.from(logo.WAI_LOGO_BASE64, 'base64');
  assert.ok(buf.length > 1000, 'logo too small');
  assert.strictEqual(buf[0], 0x89);
  assert.strictEqual(buf[1], 0x50);
  assert.strictEqual(buf[2], 0x4e);
  assert.strictEqual(buf[3], 0x47);
});

check('CID constants', () => {
  assert.strictEqual(logo.WAI_LOGO_CONTENT_ID, 'wai-logo');
  assert.strictEqual(logo.WAI_LOGO_CONTENT_TYPE, 'image/png');
});

const xssName = `<script>alert(1)</script> & "O'Brien"`;
const xssUrl = 'https://login.microsoftonline.com/redeem?ticket=abc&ru=https%3A%2F%2Fx';

const invite = branded.buildInvitationEmail({
  managerName: xssName,
  siteName: 'Client<script>x</script>',
  acceptUrl: xssUrl,
  portalUrl: 'https://contoso.sharepoint.com/sites/Demo/SitePages/Invoices-and-documents.aspx'
});

const welcomeMail = branded.buildWelcomeEmail({
  clientName: xssName,
  clientEmail: 'client@example.com',
  managerName: 'Mgr',
  siteName: 'Demo<script>',
  loginUrl: 'https://contoso.sharepoint.com/sites/Demo/SitePages/Invoices-and-documents.aspx'
});

check('invite subject present', () => {
  assert.ok(invite.subject.includes('invited you'));
});

check('welcome subject present', () => {
  assert.ok(welcomeMail.subject.toLowerCase().includes('welcome'));
});

check('invite HTML has fixed logo size', () => {
  assert.ok(invite.html.includes('width="168"'));
  assert.ok(invite.html.includes('height="65"'));
  assert.ok(invite.html.includes('cid:wai-logo'));
});

check('welcome HTML has fixed logo size', () => {
  assert.ok(welcomeMail.html.includes('width="168"'));
  assert.ok(welcomeMail.html.includes('height="65"'));
  assert.ok(welcomeMail.html.includes('cid:wai-logo'));
});

check('XSS escaped in invite HTML', () => {
  assert.ok(!invite.html.includes('<script>'));
  assert.ok(invite.html.includes('&lt;script&gt;'));
  assert.ok(invite.html.includes('&amp;'));
});

check('XSS escaped in welcome HTML', () => {
  assert.ok(!welcomeMail.html.includes('<script>'));
  assert.ok(welcomeMail.html.includes('&lt;script&gt;'));
});

check('invite CTA + badge', () => {
  assert.ok(invite.html.includes('Accept Invitation'));
  assert.ok(/\bAfter you accept\b/.test(invite.html));
  assert.ok(invite.html.includes(`href="${xssUrl.replace(/&/g, '&amp;')}"`));
});

check('invite portal URL is not clickable (prevents AADSTS50020)', () => {
  assert.ok(!/href="https:\/\/contoso\.sharepoint\.com/.test(invite.html));
  assert.ok(invite.html.includes('reference only'));
  assert.ok(invite.html.includes('Do not open the SharePoint site link'));
});

check('welcome CTA + badge', () => {
  assert.ok(welcomeMail.html.includes('Open the portal'));
  assert.ok(/\bYour portal\b/.test(welcomeMail.html));
  assert.ok(!/\bAfter you accept\b/.test(welcomeMail.html));
});

check('welcomeEmail re-exports builders', () => {
  assert.strictEqual(typeof welcome.buildInvitationEmail, 'function');
  assert.strictEqual(typeof welcome.buildWelcomeEmail, 'function');
});

check('sendBrandedMail module loads', () => {
  assert.strictEqual(typeof sendBranded.sendBrandedMail, 'function');
});

check('Graph inline attachment support', () => {
  assert.ok(graphSrc.includes('isInline: true'));
  assert.ok(graphSrc.includes('contentId'));
  assert.ok(graphSrc.includes('InlineMailAttachment'));
});

check('invite suppresses Microsoft default mail', () => {
  assert.ok(inviteSrc.includes('sendInvitationMessage: false'));
  assert.ok(inviteSrc.includes('buildInvitationEmail'));
  assert.ok(inviteSrc.includes('sendBrandedMail'));
  assert.ok(inviteSrc.includes("status: 'Pending'"));
});

check('existing accepted guest fast-path', () => {
  assert.ok(inviteSrc.includes('findUserByEmail'));
  assert.ok(inviteSrc.includes('hasAccepted'));
  assert.ok(inviteSrc.includes('provisionAcceptedInvite'));
});

check('pending invite can be re-sent', () => {
  assert.ok(inviteSrc.includes('hadPendingInvite'));
  assert.ok(inviteSrc.includes('markSupersededPending'));
  assert.ok(!inviteSrc.includes("already pending for this site"));
});

check('redeem landing avoids My Apps by default', () => {
  assert.ok(inviteSrc.includes('redeemLanding'));
  // Override wins; otherwise holding page (opt-in) or the SharePoint portal (loginUrl).
  assert.ok(inviteSrc.includes('if (config.inviteRedeemLandingUrlOverride) return config.inviteRedeemLandingUrlOverride;'));
  assert.ok(inviteSrc.includes('return loginUrl;'));
  assert.ok(!inviteSrc.includes('myapplications.microsoft.com'));
  const configSrc = fs.readFileSync(path.join(root, 'src', 'shared', 'config.ts'), 'utf8');
  assert.ok(configSrc.includes('inviteRedeemLandingUrlOverride'));
  assert.ok(configSrc.includes('Never set bare My Apps') || configSrc.includes('bare My Apps'));
});

check('resetRedemption used for stuck pending guests', () => {
  assert.ok(inviteSrc.includes('resetRedemption'));
  assert.ok(inviteSrc.includes('isPendingAcceptance'));
  assert.ok(inviteSrc.includes('isMicrosoftPersonalAccount'));
  assert.ok(graphSrc.includes('resetRedemption'));
  assert.ok(graphSrc.includes('invitedUser'));
});

check('mail failure marks Failed without orphaning silently', () => {
  assert.ok(inviteSrc.includes("status: 'Failed'"));
  assert.ok(inviteSrc.includes('invitation email could not be sent'));
});

check('processAcceptedInvites provisions accepted guests', () => {
  assert.ok(processSrc.includes('provisionAcceptedInvite'));
  assert.ok(processSrc.includes('hasAccepted'));
  const provisionSrc = fs.readFileSync(path.join(root, 'src', 'shared', 'provisionInvite.ts'), 'utf8');
  assert.ok(provisionSrc.includes('buildWelcomeEmail'));
  assert.ok(provisionSrc.includes('sendBrandedMail'));
  assert.ok(provisionSrc.includes("status: 'Completed'"));
});

check('site access pre-granted at invite time (no "You need access" after Accept)', () => {
  assert.ok(inviteSrc.includes('preGrantInviteAccess'));
  const provisionSrc = fs.readFileSync(path.join(root, 'src', 'shared', 'provisionInvite.ts'), 'utf8');
  assert.ok(provisionSrc.includes('export async function preGrantInviteAccess'));
  // Pre-grant must not mark Completed or send the welcome email before acceptance.
  const preGrant = provisionSrc.slice(provisionSrc.indexOf('export async function preGrantInviteAccess'));
  const preGrantBody = preGrant.slice(0, preGrant.indexOf('\n}\n'));
  assert.ok(!preGrantBody.includes('sendWelcome'));
  assert.ok(!preGrantBody.includes("'Completed'"));
});

check('holding page is opt-in and only redirects to the allowed SharePoint host', () => {
  const acceptedSrc = fs.readFileSync(path.join(root, 'src', 'functions', 'inviteAccepted.ts'), 'utf8');
  const configSrc = fs.readFileSync(path.join(root, 'src', 'shared', 'config.ts'), 'utf8');
  assert.ok(configSrc.includes("process.env.INVITE_HOLDING_PAGE ?? '').trim().toLowerCase() === 'true'"));
  assert.ok(inviteSrc.includes('config.inviteHoldingPageEnabled'));
  assert.ok(acceptedSrc.includes('safePortalUrl'));
  assert.ok(acceptedSrc.includes('config.allowedSharePointHost'));
});

check('sendBrandedMail attaches logo + fallback', () => {
  assert.ok(sendSrc.includes('WAI_LOGO_BASE64'));
  assert.ok(sendSrc.includes('inlineAttachments'));
  assert.ok(sendSrc.includes('fallbackSenderUpn'));
});

const failed = checks.filter((c) => !c.ok);
for (const c of checks) {
  console.log(`${c.ok ? 'PASS' : 'FAIL'}  ${c.name}${c.error ? ' — ' + c.error : ''}`);
}
console.log(failed.length ? `AUDIT_RESULT=FAIL (${failed.length})` : `AUDIT_RESULT=PASS (${checks.length} checks)`);
process.exit(failed.length ? 1 : 0);
