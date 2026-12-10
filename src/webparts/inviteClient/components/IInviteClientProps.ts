import type { InviteClientService, ISiteNaming } from '../services/InviteClientService';

export interface IInviteClientProps {
  service: InviteClientService;
  /** Undefined when the web part is not on a /sites/<name> or /teams/<name> site. */
  naming: ISiteNaming | undefined;
  pageUrl: string;
  isEditMode: boolean;
}
