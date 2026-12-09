import { SPHttpClient } from '@microsoft/sp-http';

/**
 * Makes sure the A&A "Document Upload" command is registered on the current site.
 *
 * SharePoint only registers a command-set button when an app is first added to a site, not when an
 * already-installed app is updated. This helper closes that gap: when a person with permission to
 * manage the site opens a page that contains one of this app's web parts, the registration is created
 * once (it is a normal site custom action - the same thing the app feature creates on a fresh install).
 *
 * - Does nothing if the registration already exists.
 * - Does nothing for people who cannot manage the site.
 * - Never throws and never blocks the web part from rendering.
 */

const COMPONENT_ID = '5b6d0e2a-7c41-4f8e-9a3d-2f1c8e6b4a97';
const LOCATION = 'ClientSideExtension.ListViewCommandSet.CommandBar';
const TITLE = 'A&A Document Upload';
const PROPERTIES = '{"sampleTextOne":"Document Upload","sampleTextTwo":"Document Upload"}';
const LIST_REGISTRATION_TYPE = 1;
const DOCUMENT_LIBRARY_TEMPLATE_ID = '101';
const MANAGE_WEB_PERMISSION = 0x40000000;
const LOCK_MS = 60000;
const TAG = '[Document Upload]';

export interface IRegistrationContext {
  spHttpClient: SPHttpClient;
  pageContext: { web: { absoluteUrl: string } };
}

interface IUserCustomActionsResponse {
  value?: { ClientSideComponentId?: string }[];
}

interface IBasePermissionsResponse {
  Low?: string | number;
}

function sessionGet(key: string): string | undefined {
  try {
    return window.sessionStorage.getItem(key) ?? undefined;
  } catch {
    return undefined;
  }
}

function sessionSet(key: string, value: string): void {
  try {
    window.sessionStorage.setItem(key, value);
  } catch {
    // sessionStorage unavailable - the SharePoint checks below still make this safe to repeat
  }
}

async function getJson<T>(context: IRegistrationContext, url: string): Promise<T> {
  const response = await context.spHttpClient.get(url, SPHttpClient.configurations.v1, {
    headers: { Accept: 'application/json;odata=nometadata' }
  });
  if (!response.ok) {
    throw new Error(`GET ${url} failed with ${response.status}`);
  }
  return (await response.json()) as T;
}

export async function registerDocumentUploadAction(context: IRegistrationContext): Promise<void> {
  try {
    const web = context.pageContext.web.absoluteUrl.replace(/\/+$/, '');
    const stateKey = `document-upload-registration:${web.toLowerCase()}`;
    const lockKey = `${stateKey}:lock`;

    // '1' = registered, '0' = this person cannot register it. Either way nothing more to do this session.
    if (sessionGet(stateKey) !== undefined) return;

    // Several web parts can start at the same time - only the first one proceeds.
    const lockedAt = Number(sessionGet(lockKey) ?? 0);
    if (Date.now() - lockedAt < LOCK_MS) return;
    sessionSet(lockKey, String(Date.now()));

    const existing = await getJson<IUserCustomActionsResponse>(
      context,
      `${web}/_api/web/usercustomactions?$select=Id,ClientSideComponentId`
    );
    const alreadyRegistered = (existing.value ?? []).some(
      (action) => (action.ClientSideComponentId ?? '').toLowerCase() === COMPONENT_ID
    );
    if (alreadyRegistered) {
      sessionSet(stateKey, '1');
      return;
    }

    const permissions = await getJson<IBasePermissionsResponse>(context, `${web}/_api/web/effectiveBasePermissions`);
    if ((Number(permissions.Low ?? 0) & MANAGE_WEB_PERMISSION) === 0) {
      console.info(`${TAG} button is not registered on this site; a site owner must open this page once to register it.`);
      sessionSet(stateKey, '0');
      return;
    }

    const response = await context.spHttpClient.post(
      `${web}/_api/web/usercustomactions`,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-Type': 'application/json;odata=nometadata',
          'odata-version': ''
        },
        body: JSON.stringify({
          Title: TITLE,
          Location: LOCATION,
          RegistrationType: LIST_REGISTRATION_TYPE,
          RegistrationId: DOCUMENT_LIBRARY_TEMPLATE_ID,
          ClientSideComponentId: COMPONENT_ID,
          ClientSideComponentProperties: PROPERTIES
        })
      }
    );

    if (!response.ok) {
      throw new Error(`Registering the button failed with ${response.status}: ${await response.text()}`);
    }

    sessionSet(stateKey, '1');
    console.info(`${TAG} button registered on ${web}. Refresh the A&A library to see it.`);
  } catch (e) {
    console.warn(`${TAG} could not check/register the button`, e);
  }
}
