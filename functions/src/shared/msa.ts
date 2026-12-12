/** Personal Microsoft Account domains — these redeem via live.com MSA, not Email OTP. */
const MSA_DOMAINS = new Set([
  'outlook.com',
  'hotmail.com',
  'live.com',
  'msn.com',
  'passport.com'
]);

/** True for Outlook/Hotmail/Live personal Microsoft accounts. */
export function isMicrosoftPersonalAccount(email: string): boolean {
  const at = email.lastIndexOf('@');
  if (at < 0) return false;
  const domain = email.slice(at + 1).toLowerCase();
  return MSA_DOMAINS.has(domain);
}
