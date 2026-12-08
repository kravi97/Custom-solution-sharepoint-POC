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
const PROXY_ID = 'document-upload-proxy';

/** The command-bar button is placed immediately before the command whose label contains this text. */
const ANCHOR_LABEL = 'add shortcut to onedrive';
/** Simple commands (no drop-down arrow) whose look is copied for the button; first one found is used. */
const STYLE_SOURCE_LABELS = ['forms', 'classify and extract'];

const UPLOAD_ICON_SVG =
  '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16" fill="none" ' +
  'stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" ' +
  'aria-hidden="true" style="margin-right:8px;flex:0 0 auto">' +
  '<path d="M8 11V2.5M4.5 6L8 2.5L11.5 6M2.5 10.5V13a.5.5 0 0 0 .5.5h10a.5.5 0 0 0 .5-.5v-2.5"/></svg>';

function labelOf(el: Element): string {
  return (el.getAttribute('aria-label') ?? el.textContent ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
}

/**
 * Adds the "Document Upload" command to the A&A library.
 *  - SharePoint's own command (shown in the "..." menu when the bar is full), and
 *  - a button placed directly in the command bar so it is visible straight away.
 * Nothing on the page is hidden or removed: "Create or upload" and every other command stay as they are.
 */
export default class AaDocumentUploadCommandSet extends BaseListViewCommandSet<IAaDocumentUploadCommandSetProperties> {
  private _sp!: SPFI;
  private _canShowCommand = false;
  private _disposed = false;
  private _ownsProxy = false;
  private _observer?: MutationObserver;
  private _ensureTimer?: ReturnType<typeof setTimeout>;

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

    // The site can register this command set more than once. Only one instance owns the
    // command-bar button; any duplicate instances stay silent so only a single button appears.
    const globals = window as unknown as Record<string, unknown>;
    if (!globals[OWNER_KEY]) {
      globals[OWNER_KEY] = this;
      this._ownsProxy = true;
      this._startObserver();
      this._scheduleEnsure(0);
    } else {
      return;
    }

    await this._refreshPerms();

    this.context.listView.listViewStateChangedEvent.add(this, this._onListViewStateChanged);
  }

  protected onDispose(): void {
    this._disposed = true;
    if (this._ensureTimer !== undefined) clearTimeout(this._ensureTimer);
    this._observer?.disconnect();
    this._observer = undefined;
    if (this._ownsProxy) {
      document.getElementById(PROXY_ID)?.remove();
      delete (window as unknown as Record<string, unknown>)[OWNER_KEY];
      this._ownsProxy = false;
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
  // SharePoint's own command (shown in the "..." menu when the bar is full)
  // ---------------------------------------------------------------------------

  private _setCommandVisible(visible: boolean): void {
    const cmd = this.tryGetCommand('COMMAND_1');
    // Only notify SharePoint when something actually changes, so repeated calls cannot re-render the bar.
    if (cmd && cmd.visible !== visible) {
      cmd.visible = visible;
      this.raiseOnChange();
    }
  }

  // ---------------------------------------------------------------------------
  // Button placed directly in the command bar
  // ---------------------------------------------------------------------------

  private _getCmdTitle(): string {
    const items = (this.manifest as unknown as { items?: Record<string, { title?: string | { default?: string } }> })
      .items;
    const t = items?.COMMAND_1?.title;
    return (typeof t === 'string' ? t : t?.default) ?? 'Document Upload';
  }

  private _getCommandBar(): Element | undefined {
    return (
      document.querySelector('[data-automationid="commandBarWrapper"]') ||
      document.querySelector('[role="menubar"]') ||
      document.querySelector('.ms-CommandBar') ||
      undefined
    );
  }

  /** The element that holds a command: its wrapper when the button is the wrapper's only child. */
  private _itemOf(button: HTMLElement): HTMLElement {
    const host = button.parentElement;
    return host && host.children.length === 1 && host.parentElement ? host : button;
  }

  private _commandButtons(bar: Element): HTMLElement[] {
    return Array.from(bar.querySelectorAll<HTMLElement>('button')).filter(
      (el) =>
        el.id !== PROXY_ID &&
        el.getAttribute('data-doc-upload-proxy') !== '1' &&
        !el.closest(`#${PROXY_ID}, [data-doc-upload-proxy="1"]`)
    );
  }

  private _createProxy(source: HTMLElement): HTMLElement {
    const title = this._getCmdTitle();
    const sourceButton = source.tagName === 'BUTTON' ? source : source.querySelector<HTMLElement>('button');
    const sourceText = sourceButton ? (sourceButton.textContent ?? '').trim() : '';

    const proxy = source.cloneNode(true) as HTMLElement;
    const button: HTMLElement | null = proxy.tagName === 'BUTTON' ? proxy : proxy.querySelector('button');
    if (button) {
      if (button !== proxy) {
        button.removeAttribute('id');
      }
      button.setAttribute('type', 'button');
      button.setAttribute('data-id', 'DocumentUploadProxy');
      button.setAttribute('data-automationid', 'DocumentUploadProxy');
      button.setAttribute('aria-label', title);
      ['title', 'data-actions', 'aria-describedby', 'aria-disabled', 'disabled', 'aria-haspopup', 'aria-expanded'].forEach(
        (a) => button.removeAttribute(a)
      );

      // Remove the copied icons (including any drop-down arrow) and put our own icon in front of the label.
      button.querySelectorAll('i, svg, img').forEach((icon) => icon.remove());
      const holder = document.createElement('span');
      holder.style.display = 'inline-flex';
      holder.style.alignItems = 'center';
      holder.innerHTML = UPLOAD_ICON_SVG;

      let labelSet = false;
      button.querySelectorAll<HTMLElement>('span').forEach((s) => {
        if (!labelSet && s.children.length === 0 && (s.textContent ?? '').trim() === sourceText) {
          s.textContent = title;
          labelSet = true;
          s.parentElement?.insertBefore(holder, s);
        }
      });
      if (!labelSet) {
        button.textContent = '';
        const text = document.createElement('span');
        text.textContent = title;
        button.appendChild(holder);
        button.appendChild(text);
      }

      button.onclick = (e) => {
        e.preventDefault();
        e.stopPropagation();
        if (!this._canShowCommand) return;
        this.openFormDialogPlain();
      };
    }

    proxy.id = PROXY_ID;
    proxy.setAttribute('data-doc-upload-proxy', '1');
    return proxy;
  }

  private _ensureProxy(): void {
    if (this._disposed || !this._ownsProxy) return;

    const bar = this._getCommandBar();
    if (!bar) return;

    const buttons = this._commandButtons(bar);
    const anchor =
      buttons.find((el) => labelOf(el).indexOf(ANCHOR_LABEL) !== -1) ??
      buttons.find((el) => el.getAttribute('data-id') === 'editInGridView') ??
      buttons[0];
    if (!anchor) return;

    const existing = Array.from(document.querySelectorAll<HTMLElement>(`#${PROXY_ID}, [data-doc-upload-proxy="1"]`));
    let proxy: HTMLElement | undefined = existing[0];
    existing.slice(1).forEach((extra) => extra.remove());

    if (!proxy) {
      const styleSource =
        STYLE_SOURCE_LABELS.map((l) => buttons.find((el) => labelOf(el) === l)).find((el) => !!el) ?? anchor;
      proxy = this._createProxy(this._itemOf(styleSource));
      console.info(`${TAG} button added to the command bar`);
    }

    const target = this._itemOf(anchor);
    if (target.previousElementSibling !== proxy) {
      target.insertAdjacentElement('beforebegin', proxy);
    }
    if (proxy.style.flex !== '0 0 auto') {
      proxy.style.flex = '0 0 auto';
    }
    const desiredDisplay = this._canShowCommand ? '' : 'none';
    if (proxy.style.display !== desiredDisplay) {
      proxy.style.display = desiredDisplay;
    }
    // Keep SharePoint's native COMMAND_1 hidden while our command-bar button is present
    // so the page never shows duplicate "Document Upload" buttons.
    this._setCommandVisible(false);
  }

  private _scheduleEnsure(delay: number): void {
    if (this._ensureTimer !== undefined || this._disposed) return;
    this._ensureTimer = setTimeout(() => {
      this._ensureTimer = undefined;
      this._ensureProxy();
    }, delay);
  }

  private _startObserver(): void {
    if (this._observer) return;
    this._observer = new MutationObserver(() => this._scheduleEnsure(50));
    this._observer.observe(document.body, { childList: true, subtree: true });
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
    // Only show native COMMAND_1 as a fallback if the command-bar button could not be placed.
    const hasProxy = !!document.getElementById(PROXY_ID);
    this._setCommandVisible(this._canShowCommand && !hasProxy);
    this._scheduleEnsure(0);
  }

  private _onListViewStateChanged = (): void => {
    if (!this._ownsProxy) return;
    const hasProxy = !!document.getElementById(PROXY_ID);
    this._setCommandVisible(this._canShowCommand && !hasProxy);
    this._scheduleEnsure(0);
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
