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

const OWNER_KEY = '__aaDocumentUploadOwner';
const STYLE_UPLOAD = 'document-upload-hide-upload-css';
const STYLE_FILTER_PILLS = 'document-upload-hide-filterpills-css';
const STYLE_NEW = 'document-upload-hide-new-css';
const STYLE_IDS = [STYLE_UPLOAD, STYLE_FILTER_PILLS, STYLE_NEW];

/**
 * Labels (lower-case, exact match) of the standard command bar buttons that this command replaces.
 * "create or upload" is specific enough to hide anywhere; the short ones only inside the command bar.
 */
const HIDE_ANYWHERE_LABELS = ['create or upload'];
const HIDE_IN_COMMAND_BAR_LABELS = ['create or upload', 'new', 'upload'];
const OWN_COMMAND_LABEL = 'document upload';

const HIDE_UPLOAD_CSS = `
    button[data-id="UploadCommand"],
    button[data-automationid="uploadCommand"],
    [role="menuitem"][data-id="UploadCommand"],
    [role="menuitem"][data-automationid="uploadCommand"] { display:none!important; }
  `;

const HIDE_NEW_CSS = `
    button[data-id="newComposite"],
    button[data-automationid="newCommand"],
    [role="menuitem"][data-id="newComposite"],
    [role="menuitem"][data-automationid="newCommand"] { display:none!important; }
  `;

const HIDE_FILTER_PILLS_CSS = `
    div[data-automationid="filterPillsWithDividerContainer"] {
      display: flex !important;
    }

    div[data-automationid="filterPillsWithDividerContainer"] button[data-automationid="filterPill"],
    div[data-automationid="filterPillsWithDividerContainer"] [data-automationid="filterPill"] {
      display: none !important;
    }
  `;

function labelOf(el: Element): string {
  return (el.getAttribute('aria-label') ?? el.textContent ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
}

export default class AaDocumentUploadCommandSet extends BaseListViewCommandSet<IAaDocumentUploadCommandSetProperties> {
  private _sp!: SPFI;
  private _canShowCommand = false;
  private _disposed = false;
  private _ownsButton = false;
  private _observer?: MutationObserver;
  private _hideTimer?: ReturnType<typeof setTimeout>;

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized AaDocumentUploadCommandSet');

    // Hidden everywhere until we know this is the A&A library and the user may upload.
    this._setCommandVisible(false);

    const isTarget = this._detectTargetLibrary();
    console.info(`${TAG} init`, { list: this._getListInfo(), isTargetLibrary: isTarget });
    if (!isTarget) {
      return;
    }

    this._sp = spfi().using(SPFx(this.context));

    // The site can register this command set more than once, and SharePoint renders only one of the
    // instances' COMMAND_1. So every instance sets its own command's visibility; only the page-level
    // work (hiding the standard upload buttons) is done by a single owner instance.
    const globals = window as unknown as Record<string, unknown>;
    if (!globals[OWNER_KEY]) {
      globals[OWNER_KEY] = this;
      this._ownsButton = true;

      // The Document Upload command replaces the standard Upload / New / "Create or upload" buttons.
      this._injectCss(STYLE_UPLOAD, HIDE_UPLOAD_CSS);
      this._injectCss(STYLE_NEW, HIDE_NEW_CSS);
      this._injectCss(STYLE_FILTER_PILLS, HIDE_FILTER_PILLS_CSS);
      this._startHidingNativeControls();
    }

    await this._refreshPerms();

    this.context.listView.listViewStateChangedEvent.add(this, this._onListViewStateChanged);
  }

  protected onDispose(): void {
    this._disposed = true;
    if (this._hideTimer !== undefined) clearTimeout(this._hideTimer);
    this._observer?.disconnect();
    this._observer = undefined;
    if (this._ownsButton) {
      delete (window as unknown as Record<string, unknown>)[OWNER_KEY];
      this._ownsButton = false;
      STYLE_IDS.forEach((id) => document.getElementById(id)?.remove());
    }
    super.onDispose();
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
  // Command visibility + hiding the standard upload controls
  // ---------------------------------------------------------------------------

  private _setCommandVisible(visible: boolean): void {
    const cmd = this.tryGetCommand('COMMAND_1');
    if (cmd) {
      cmd.visible = visible;
      this.raiseOnChange();
    }
  }

  private _injectCss(id: string, css: string): void {
    if (document.getElementById(id)) return;
    const style = document.createElement('style');
    style.id = id;
    style.textContent = css;
    document.head.appendChild(style);
  }

  private _getCommandBar(): Element | undefined {
    return (
      document.querySelector('[data-automationid="commandBarWrapper"]') ||
      document.querySelector('[role="menubar"]') ||
      document.querySelector('.ms-CommandBar') ||
      undefined
    );
  }

  /** Hides the standard "Create or upload" / New / Upload buttons by label (the CSS above covers known ids). */
  private _hideNativeControls(): void {
    const bar = this._getCommandBar();
    const scope: ParentNode = bar ?? document;
    const labels = bar ? HIDE_IN_COMMAND_BAR_LABELS : HIDE_ANYWHERE_LABELS;

    // Our own command: if several registrations each render it, keep only the first VISIBLE one.
    // Hidden copies (display:none, or not rendered) are never counted, so the visible button is never hidden.
    const ownCommands: HTMLElement[] = [];
    scope.querySelectorAll<HTMLElement>('button, [role="menuitem"]').forEach((el) => {
      const label = labelOf(el);
      if (labels.indexOf(label) !== -1) {
        el.style.setProperty('display', 'none', 'important');
      } else if (label === OWN_COMMAND_LABEL) {
        ownCommands.push(el);
      }
    });

    let keptOwnCommand = false;
    ownCommands.forEach((el) => {
      const rendered = el.getClientRects().length > 0;
      const keep = rendered && !keptOwnCommand;
      if (keep) keptOwnCommand = true;
      if (keep || !rendered) {
        el.style.removeProperty('display');
      } else {
        el.style.setProperty('display', 'none', 'important');
      }
    });
  }

  private _scheduleHide(delay: number): void {
    if (this._hideTimer !== undefined || this._disposed) return;
    this._hideTimer = setTimeout(() => {
      this._hideTimer = undefined;
      this._hideNativeControls();
    }, delay);
  }

  private _startHidingNativeControls(): void {
    if (this._observer) return;
    this._observer = new MutationObserver(() => this._scheduleHide(50));
    this._observer.observe(document.body, { childList: true, subtree: true });
    this._scheduleHide(0);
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
    this._scheduleHide(0);
  }

  private _onListViewStateChanged = (): void => {
    this._setCommandVisible(this._canShowCommand);
    this._scheduleHide(0);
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
