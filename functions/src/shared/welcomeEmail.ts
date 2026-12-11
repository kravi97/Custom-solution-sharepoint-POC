/**
 * Welcome / site-access email — branded template lives in brandedEmail.ts.
 * Kept as a thin re-export so existing imports keep working.
 */
export {
  buildWelcomeEmail,
  buildInvitationEmail,
  getBranding,
  type WelcomeEmailModel,
  type InvitationEmailModel
} from './brandedEmail';
