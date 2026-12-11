import type { InvocationContext } from '@azure/functions';
import { config } from './config';
import { GraphError, sendMail, type InlineMailAttachment } from './graph';
import { WAI_LOGO_BASE64, WAI_LOGO_CONTENT_ID, WAI_LOGO_CONTENT_TYPE } from './waiLogo';

const LOGO_ATTACHMENT: InlineMailAttachment = {
  name: 'wai-logo.png',
  contentType: WAI_LOGO_CONTENT_TYPE,
  contentBytes: WAI_LOGO_BASE64,
  contentId: WAI_LOGO_CONTENT_ID
};

/**
 * Sends branded HTML mail as the manager (with inline org logo);
 * falls back to FALLBACK_SENDER_UPN when the manager mailbox cannot send.
 */
export async function sendBrandedMail(
  params: {
    fromUser: string;
    toEmail: string;
    toName: string;
    subject: string;
    html: string;
  },
  context: InvocationContext
): Promise<void> {
  const payload = { ...params, inlineAttachments: [LOGO_ATTACHMENT] };
  try {
    await sendMail(payload);
  } catch (e) {
    const fallback = config.fallbackSenderUpn;
    const senderProblem = e instanceof GraphError && [400, 403, 404].includes(e.status);
    if (fallback && senderProblem && fallback.toLowerCase() !== params.fromUser.toLowerCase()) {
      context.warn(`Sending as ${params.fromUser} failed (${describe(e)}); using ${fallback}.`);
      await sendMail({ ...payload, fromUser: fallback });
      return;
    }
    throw e;
  }
}

function describe(e: unknown): string {
  return (e instanceof Error ? e.message : String(e)).slice(0, 500);
}
