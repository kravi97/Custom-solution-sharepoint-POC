import { Log } from '@microsoft/sp-core-library';
import {
  BaseListViewCommandSet,
  type IListViewCommandSetExecuteEventParameters
} from '@microsoft/sp-listview-extensibility';
import { spfi, SPFx, SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/security';
import { PermissionKind } from '@pnp/sp/security';

import FormDialogPlain from './FormDialog';
import { TARGET_LIBRARY } from './utils/constant';

export interface IAaDocumentUploadCommandSetProperties {
  sampleTextOne?: string;
  sampleTextTwo?: string;
}

interface IListInfo {
  id?: string;
  title?: string;
  displayName?: string;
  serverRelativeUrl?: string;
}

const LOG_SOURCE = 'AaDocumentUploadCommandSet';
const TAG = '[Document Upload]';

/**
 * Adds the "Document Upload" command to the A&A library command bar.
 * Nothing else on the page is hidden or changed: the standard "Create or upload" button and every
 * other command stay exactly as SharePoint shows them.
 */
export default class AaDocumentUploadCommandSet extends BaseListViewCommandSet<IAaDocumentUploadCommandSetProperties> {
  private _sp!: SPFI;
  private _canShowCommand = false;

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized AaDocumentUploadCommandSet');

    // Hidden until we know this is the A&A library and the user may add items.
    this._setCommandVisible(false);

    const isTarget = this._detectTargetLibrary();
    console.info(`${TAG} init`, { list: this._getListInfo(), isTargetLibrary: isTarget });
    if (!isTarget) {
      return;
    }

    this._sp = spfi().using(SPFx(this.context));

    await this._refreshPerms();

    this.context.listView.listViewStateChangedEvent.add(this, this._onListViewStateChanged);
  }

  public onExecute(event: IListViewCommandSetExecuteEventParameters): void {
    switch (event.itemId) {
      case 'COMMAND_1':
        this.openFormDialogPlain();
        break;
      default:
        throw new Error('Unknown command');
    }
  }

  // ---------------------------------------------------------------------------
  // Target library detection
  // ---------------------------------------------------------------------------

  private _getListInfo(): IListInfo | undefined {
    const pcList = (this.context.pageContext as unknown as { list?: IListInfo }).list;
    const lvList = (this.context.listView as unknown as { list?: IListInfo }).list;
    return pcList ?? lvList;
  }

  private _detectTargetLibrary(): boolean {
    const list = this._getListInfo();
    const title = (list?.title ?? list?.displayName ?? '').trim().toLowerCase();
    const lastSegment = (list?.serverRelativeUrl ?? '').replace(/\/+$/, '').split('/').pop()?.toLowerCase() ?? '';

    if (!title && !lastSegment) {
      // List info not available on this page - fall back to the page URL.
      let path = window.location.pathname;
      try {
        path = decodeURIComponent(path);
      } catch {
        // keep the raw path
      }
      path = path.toLowerCase();
      return TARGET_LIBRARY.urlSegments.some((s) => path.indexOf(`/${s.toLowerCase()}/`) !== -1);
    }

    return (
      TARGET_LIBRARY.titles.some((t) => t.toLowerCase() === title) ||
      TARGET_LIBRARY.urlSegments.some((s) => s.toLowerCase() === lastSegment)
    );
  }

  // ---------------------------------------------------------------------------
  // Command visibility
  // ---------------------------------------------------------------------------

  private _setCommandVisible(visible: boolean): void {
    const cmd = this.tryGetCommand('COMMAND_1');
    if (cmd) {
      cmd.visible = visible;
      this.raiseOnChange();
    }
  }

  // ---------------------------------------------------------------------------
  // Permissions
  // ---------------------------------------------------------------------------

  private _getCurrentList(): ReturnType<SPFI['web']['lists']['getById']> {
    const lvList = (this.context.listView as unknown as { list?: IListInfo }).list;
    const pcList = (this.context.pageContext as unknown as { list?: IListInfo }).list;

    const listId = lvList?.id ?? pcList?.id;
    if (listId) return this._sp.web.lists.getById(listId);

    const serverRelativeUrl = lvList?.serverRelativeUrl ?? pcList?.serverRelativeUrl;
    if (serverRelativeUrl) return this._sp.web.getList(serverRelativeUrl);

    throw new Error('Could not resolve current library.');
  }

  private async _refreshPerms(): Promise<void> {
    try {
      const perms = await this._getCurrentList().getCurrentUserEffectivePermissions();
      this._canShowCommand = !!this._sp.web.hasPermissions(perms, PermissionKind.AddListItems);
    } catch (e) {
      // SharePoint enforces permissions on upload anyway - never hide the button because the check failed.
      console.warn(`${TAG} permission check failed - showing the button`, e);
      this._canShowCommand = true;
    }
    console.info(`${TAG} canAddItems`, this._canShowCommand);
    this._setCommandVisible(this._canShowCommand);
  }

  private _onListViewStateChanged = (): void => {
    this._setCommandVisible(this._canShowCommand);
  };

  // ---------------------------------------------------------------------------
  // Dialog
  // ---------------------------------------------------------------------------

  private openFormDialogPlain(): void {
    const list = this._getListInfo();
    const libraryRelativeUrl =
      list?.serverRelativeUrl ?? `${this.context.pageContext.web.serverRelativeUrl}/Shared Documents`;
    const libraryTitle = list?.title || list?.displayName;

    const dlg = new FormDialogPlain({
      context: this.context,
      libraryRelativeUrl,
      onCompleted: () => window.location.reload(),
      servicePreset: {
        label: libraryTitle ?? '',
        lock: true
      }
    });

    dlg.show().catch(console.error);
  }
}
