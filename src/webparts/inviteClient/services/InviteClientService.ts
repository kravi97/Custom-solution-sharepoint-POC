import type { WebPartContext } from '@microsoft/sp-webpart-base';
import { AadHttpClient, HttpClientResponse } from '@microsoft/sp-http';
import { spfi, SPFx, SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/security';
import '@pnp/sp/site-users/web';
import '@pnp/sp/site-groups/web';

export type InviteStatus = 'Pending' | 'Completed' | 'Failed' | 'Expired';

export interface IInviteRow {
  id: string;
  name: string;
  email: string;
  status: InviteStatus;
  requestedBy: string;
  createdAt: string;
  completedAt: string;
  error: string;
}

export interface IInviteResult {
  status: string;
  email: string;
  siteName: string;
  groupName: string;
  message: string;
}

export interface ISiteNaming {
  siteUrl: string;
  siteName: string;
  groupName: string;
}

const GROUP_SUFFIX = '-Customer';

/** Derives ClientMgmtPortal1 / ClientMgmtPortal1-Customer from the site collection URL. Preview only; the server recomputes it. */
export function getSiteNaming(siteAbsoluteUrl: string): ISiteNaming | undefined {
  try {
    const segments = new URL(siteAbsoluteUrl).pathname.split('/').filter(Boolean);
    const kind = (segments[0] ?? '').toLowerCase();
    if ((kind === 'sites' || kind === 'teams') && segments[1]) {
      const siteName = decodeURIComponent(segments[1]);
      return {
        siteUrl: `${new URL(siteAbsoluteUrl).origin}/${segments[0]}/${segments[1]}`,
        siteName,
        groupName: `${siteName}${GROUP_SUFFIX}`
      };
    }
  } catch {
    // fall through
  }
  return undefined;
}

/**
 * Talks to the Client Invite Azure Function (Entra-protected) with AadHttpClient,
 * and uses PnPjs for the SharePoint permission check.
 */
export class InviteClientService {
  private _client: AadHttpClient | undefined;
  private readonly _sp: SPFI;

  constructor(
    private readonly _context: WebPartContext,
    private readonly _apiBaseUrl: string,
    private readonly _resourceUri: string
  ) {
    this._sp = spfi().using(SPFx(_context));
  }

  public get isConfigured(): boolean {
    return !!this._apiBaseUrl && !!this._resourceUri;
  }

  /** Site collection admins and members of the site Owners group. Fails closed. */
  public async canInvite(): Promise<boolean> {
    try {
      const [me, ownerGroup, myGroups] = await Promise.all([
        this._sp.web.currentUser.select('Id', 'IsSiteAdmin')(),
        this._sp.web.associatedOwnerGroup.select('Id')(),
        this._sp.web.currentUser.groups.select('Id')()
      ]);
      return !!me.IsSiteAdmin || myGroups.some((g) => g.Id === ownerGroup.Id);
    } catch {
      return false;
    }
  }

  public async invite(params: { name: string; email: string; siteUrl: string; pageUrl: string }): Promise<IInviteResult> {
    const response = await this._send('POST', '/api/invite', params);
    return (await response.json()) as IInviteResult;
  }

  public async list(siteUrl: string): Promise<IInviteRow[]> {
    const response = await this._send('GET', `/api/invites?siteUrl=${encodeURIComponent(siteUrl)}`);
    const data = (await response.json()) as { invites: IInviteRow[] };
    return data.invites ?? [];
  }

  private async _getClient(): Promise<AadHttpClient> {
    if (!this._client) {
      this._client = await this._context.aadHttpClientFactory.getClient(this._resourceUri);
    }
    return this._client;
  }

  private async _send(method: 'GET' | 'POST', path: string, body?: unknown): Promise<HttpClientResponse> {
    if (!this.isConfigured) throw new Error('The Invite Client web part is not connected to its API yet.');

    const client = await this._getClient();
    const url = `${this._apiBaseUrl.replace(/\/+$/, '')}${path}`;
    const options = {
      headers: { 'Content-Type': 'application/json', Accept: 'application/json' },
      body: body === undefined ? undefined : JSON.stringify(body)
    };

    const response =
      method === 'POST'
        ? await client.post(url, AadHttpClient.configurations.v1, options)
        : await client.get(url, AadHttpClient.configurations.v1, options);

    if (!response.ok) {
      let message = `Request failed (${response.status}).`;
      try {
        const data = (await response.json()) as { error?: string };
        if (data.error) message = data.error;
      } catch {
        // keep generic message
      }
      throw new Error(message);
    }
    return response;
  }
}
