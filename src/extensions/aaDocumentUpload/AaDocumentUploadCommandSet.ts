import { Log } from '@microsoft/sp-core-library';
import {
  BaseListViewCommandSet,
  type IListViewCommandSetExecuteEventParameters,
  type ListViewStateChangedEventArgs
} from '@microsoft/sp-listview-extensibility';
import { spfi, SPFx, SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/security';
import { PermissionKind } from '@pnp/sp/security';

import FormDialogPlain, { prefetchTermOptions } from './FormDialog';
import {
  TARGET_LIBRARY,
  TERM_CACHE_KEY_PREFIX,
  TERM_GROUP_CANDIDATES,
  TERM_SETS
} from './utils/constant';
import type { MmdOption } from './utils/type';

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

const PROXY_ID = 'aa-document-upload-proxy';
const STYLE_IDS = [
  'aa-hide-upload-css',
  'aa-hide-cmd1-css',
  'aa-hide-filterpills-css',
  'aa-hide-new-css'
];

const UPLOAD_ICON_SVG =
  '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16" fill="none" ' +
  'stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" ' +
  'aria-hidden="true" style="margin-right:8px;flex:0 0 auto">' +
  '<path d="M8 11V2.5M4.5 6L8 2.5L11.5 6M2.5 10.5V13a.5.5 0 0 0 .5.5h10a.5.5 0 0 0 .5-.5v-2.5"/></svg>';

function hasTermOptions(options: Map<string, MmdOption[]> | undefined): boolean {
  return !!options && Array.from(options.values()).some((terms) => terms.length > 0);
}

function termCacheKey(termGroup: string): string {
  return `${TERM_CACHE_KEY_PREFIX}-${termGroup}`;
}

function saveTermsToSession(key: string, map: Map<string, MmdOption[]>): void {
  try {
    const obj: Record<string, MmdOption[]> = {};
    map.forEach((v, k) => {
      obj[k] = v;
    });
    sessionStorage.setItem(key, JSON.stringify(obj));
  } catch (e) {
    console.warn('[AA Upload] Failed to save terms to sessionStorage', e);
  }
}

function loadTermsFromSession(key: string): Map<string, MmdOption[]> | undefined {
  try {
    const raw = sessionStorage.getItem(key);
    if (!raw) return undefined;
    const obj = JSON.parse(raw) as Record<string, MmdOption[]>;
    return new Map(Object.entries(obj));
  } catch {
    return undefined;
  }
}

export default class AaDocumentUploadCommandSet extends BaseListViewCommandSet<IAaDocumentUploadCommandSetProperties> {
  private _sp!: SPFI;
  private _isTargetLibrary = false;
  private _canShowCommand = false;
  private _observer?: MutationObserver;
  private _retryTimer?: ReturnType<typeof setTimeout>;
  private _disposed = false;
  private _preloadedTermOptions: Map<string, MmdOption[]> | undefined;
  private _termGroup = TERM_GROUP_CANDIDATES[0];

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized AaDocumentUploadCommandSet');

    // The native COMMAND_1 entry is never shown; a proxy button is injected instead.
    const cmd = this.tryGetCommand('COMMAND_1');
    if (cmd) cmd.visible = false;
    this.raiseOnChange();

    this._isTargetLibrary = this._detectTargetLibrary();
    if (!this._isTargetLibrary) {
      Log.info(LOG_SOURCE, 'Not the A&A library - Document Upload button disabled.');
      return;
    }

    this._sp = spfi().using(SPFx(this.context));

    await this._loadTermOptions();

    this._injectHideUploadCss();
    this._injectHideOriginalCmdCss();
    this._injectHideFilterPillsCss();

    await this._refreshUi();
    this._startObserver();

    this.context.listView.listViewStateChangedEvent.add(this, this._onListViewStateChanged);
  }

  protected onDispose(): void {
    this._disposed = true;
    if (this._retryTimer !== undefined) clearTimeout(this._retryTimer);
    this._observer?.disconnect();
    this._observer = undefined;
    document.getElementById(PROXY_ID)?.remove();
    STYLE_IDS.forEach((id) => document.getElementById(id)?.remove());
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

    return (
      TARGET_LIBRARY.titles.some((t) => t.toLowerCase() === title) ||
      TARGET_LIBRARY.urlSegments.some((s) => s.toLowerCase() === lastSegment)
    );
  }

  // ---------------------------------------------------------------------------
  // Term store (managed metadata) preload + session cache
  // ---------------------------------------------------------------------------

  private async _loadTermOptions(): Promise<void> {
    for (const termGroup of TERM_GROUP_CANDIDATES) {
      const cached = loadTermsFromSession(termCacheKey(termGroup));
      if (!hasTermOptions(cached)) continue;

      this._termGroup = termGroup;
      this._preloadedTermOptions = cached;
      return;
    }

    for (const termGroup of TERM_GROUP_CANDIDATES) {
      const options = await prefetchTermOptions(termGroup, TERM_SETS as unknown as Record<string, string>);
      if (!hasTermOptions(options)) continue;

      this._termGroup = termGroup;
      this._preloadedTermOptions = options;
      saveTermsToSession(termCacheKey(termGroup), options);
      return;
    }

    console.warn(`[AA Upload] No upload term sets found in: ${TERM_GROUP_CANDIDATES.join(', ')}`);
  }

  // ---------------------------------------------------------------------------
  // Command bar proxy button
  // ---------------------------------------------------------------------------

  private _getCmdTitle(): string {
    const items = (this.manifest as unknown as { items?: Record<string, { title?: string | { default?: string } }> })
      .items;
    const t = items?.COMMAND_1?.title;
    return (typeof t === 'string' ? t : t?.default) ?? 'Document Upload';
  }

  private _appendStyle(id: string, css: string): void {
    if (document.getElementById(id)) return;
    const style = document.createElement('style');
    style.id = id;
    style.textContent = css;
    document.head.appendChild(style);
  }

  private _injectHideFilterPillsCss(): void {
    this._appendStyle(
      'aa-hide-filterpills-css',
      `
    div[data-automationid="filterPillsWithDividerContainer"] {
      display: flex !important;
    }

    div[data-automationid="filterPillsWithDividerContainer"] button[data-automationid="filterPill"],
    div[data-automationid="filterPillsWithDividerContainer"] [data-automationid="filterPill"] {
      display: none !important;
    }
  `
    );
  }

  private _injectHideUploadCss(): void {
    this._appendStyle(
      'aa-hide-upload-css',
      `
    button[data-id="UploadCommand"],
    button[data-automationid="uploadCommand"],
    [role="menuitem"][data-id="UploadCommand"],
    [role="menuitem"][data-automationid="uploadCommand"] { display:none!important; }
  `
    );
  }

  private _injectHideOriginalCmdCss(): void {
    const title = this._getCmdTitle().replace(/"/g, '\\"');
    this._appendStyle(
      'aa-hide-cmd1-css',
      `
    button[role="menuitem"][aria-label="${title}"],
    button[role="button"][aria-label="${title}"],
    button[data-id="COMMAND_1"],
    button[data-automationid="COMMAND_1"] {
      display:none!important;
    }
  `
    );
  }

  private _injectHideNewCss(): void {
    this._appendStyle(
      'aa-hide-new-css',
      `
    button[data-id="newComposite"],
    button[data-automationid="newCommand"],
    [role="menuitem"][data-id="newComposite"],
    [role="menuitem"][data-automationid="newCommand"] { display:none!important; }
  `
    );
  }

  private _findGridBtn(): HTMLButtonElement | null {
    return (
      document.querySelector<HTMLButtonElement>('button[data-id="editInGridView"]') ||
      document.querySelector<HTMLButtonElement>('button[data-automationid="gridCommand"]')
    );
  }

  private _ensureProxyLeftOfGrid(): void {
    if (this._disposed) return;

    this._injectHideFilterPillsCss();
    this._injectHideNewCss();
    this._injectHideOriginalCmdCss();

    const gridBtn = this._findGridBtn();
    if (!gridBtn || !gridBtn.parentElement) {
      if (this._retryTimer !== undefined) clearTimeout(this._retryTimer);
      this._retryTimer = setTimeout(() => this._ensureProxyLeftOfGrid(), 150);
      return;
    }

    let proxy = document.querySelector<HTMLButtonElement>(`#${PROXY_ID}`);
    if (!proxy) {
      proxy = gridBtn.cloneNode(true) as HTMLButtonElement;
      proxy.id = PROXY_ID;
      proxy.setAttribute('data-id', 'DocumentUploadProxy');
      proxy.setAttribute('data-automationid', 'DocumentUploadProxy');
      proxy.setAttribute('aria-haspopup', 'false');
      proxy.setAttribute('aria-expanded', 'false');
      proxy.removeAttribute('data-actions');

      const icon = proxy.querySelector<HTMLElement>('i[data-icon-name], i[name]');
      if (icon && icon.parentElement) {
        const holder = document.createElement('span');
        holder.style.display = 'inline-flex';
        holder.innerHTML = UPLOAD_ICON_SVG;
        icon.parentElement.replaceChild(holder, icon);
      }

      const labelSpan = proxy.querySelector<HTMLElement>('span[class*="text_"]');
      if (labelSpan) {
        labelSpan.textContent = this._getCmdTitle();
      }

      proxy.onclick = (e) => {
        e.preventDefault();
        e.stopPropagation();
        if (!this._canShowCommand) return;
        this.openFormDialogPlain();
      };
    }

    if (gridBtn.previousElementSibling !== proxy) {
      gridBtn.insertAdjacentElement('beforebegin', proxy);
    }

    const gridOrder = parseInt(getComputedStyle(gridBtn).order || '0', 10);
    const desiredOrder = (isNaN(gridOrder) ? 0 : gridOrder) - 1;
    proxy.style.order = String(desiredOrder);
    proxy.style.flex = '0 0 auto';
    proxy.style.marginRight = '4px';
    proxy.style.alignSelf = 'center';
    proxy.style.display = this._canShowCommand ? '' : 'none';
  }

  private _startObserver(): void {
    if (this._observer) return;
    const root =
      document.querySelector('[data-automationid="commandBarWrapper"]') ||
      document.querySelector('[role="menubar"]') ||
      document.body;

    this._observer = new MutationObserver(() => {
      this._ensureProxyLeftOfGrid();
    });

    this._observer.observe(root, { childList: true, subtree: true });
    this._ensureProxyLeftOfGrid();
  }

  // ---------------------------------------------------------------------------
  // Permissions
  // ---------------------------------------------------------------------------

  private _getCurrentList(): ReturnType<SPFI['web']['lists']['getById']> {
    const lvList = (this.context.listView as unknown as { list?: IListInfo }).list;
    const pcList = (this.context.pageContext as unknown as { list?: IListInfo }).list;
    const listId = lvList?.id ?? pcList?.id;
    if (listId) return this._sp.web.lists.getById(listId);

    throw new Error('Could not resolve current library.');
  }

  private async _ensurePerms(): Promise<void> {
    try {
      const perms = await this._getCurrentList().getCurrentUserEffectivePermissions();
      this._canShowCommand = !!this._sp.web.hasPermissions(perms, PermissionKind.AddListItems);
    } catch {
      this._canShowCommand = false;
    }
  }

  private async _refreshUi(): Promise<void> {
    await this._ensurePerms();
    this._ensureProxyLeftOfGrid();
  }

  private _onListViewStateChanged = (_args: ListViewStateChangedEventArgs): void => {
    this._refreshUi().catch(console.error);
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
      termGroup: this._termGroup,
      termSets: TERM_SETS,
      servicePreset: {
        label: libraryTitle ?? '',
        lock: true
      },
      preloadedTermOptions: this._preloadedTermOptions
    });

    dlg.show().catch(console.error);
  }
}
