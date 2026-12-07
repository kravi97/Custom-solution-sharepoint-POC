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
const TAG = '[Document Upload]';

const OWNER_KEY = '__aaDocumentUploadOwner';
const PROXY_ID = 'document-upload-proxy';
const STYLE_UPLOAD = 'document-upload-hide-upload-css';
const STYLE_NATIVE_CMD = 'document-upload-hide-cmd1-css';
const STYLE_FILTER_PILLS = 'document-upload-hide-filterpills-css';
const STYLE_NEW = 'document-upload-hide-new-css';
const STYLE_IDS = [STYLE_UPLOAD, STYLE_NATIVE_CMD, STYLE_FILTER_PILLS, STYLE_NEW];

/** Labels (lower-case, exact match) of the native command bar buttons that are replaced by this button. */
const HIDE_NATIVE_LABELS = ['create or upload', 'new', 'upload'];

/** The new button is placed immediately before the first command whose label contains this text. */
const ANCHOR_LABEL = 'add shortcut to onedrive';

/** If the button cannot be placed in the command bar within this time, the native command is shown instead. */
const NATIVE_FALLBACK_MS = 5000;
const MAX_PLACE_RETRIES = 80;

const UPLOAD_ICON_SVG =
  '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16" fill="none" ' +
  'stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" ' +
  'aria-hidden="true" style="margin-right:8px;flex:0 0 auto">' +
  '<path d="M8 11V2.5M4.5 6L8 2.5L11.5 6M2.5 10.5V13a.5.5 0 0 0 .5.5h10a.5.5 0 0 0 .5-.5v-2.5"/></svg>';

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
    console.warn(`${TAG} Failed to save terms to sessionStorage`, e);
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

function labelOf(el: Element): string {
  return (el.getAttribute('aria-label') ?? el.textContent ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
}

export default class AaDocumentUploadCommandSet extends BaseListViewCommandSet<IAaDocumentUploadCommandSetProperties> {
  private _sp!: SPFI;
  private _canShowCommand = false;
  private _proxyPlaced = false;
  private _nativeFallbackActive = false;
  private _disposed = false;
  private _ownsButton = false;
  private _retries = 0;
  private _observer?: MutationObserver;
  private _ensureTimer?: ReturnType<typeof setTimeout>;
  private _fallbackTimer?: ReturnType<typeof setTimeout>;
  private _preloadedTermOptions: Map<string, MmdOption[]> | undefined;
  private _termGroup = TERM_GROUP_CANDIDATES[0];

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized AaDocumentUploadCommandSet');

    // The native COMMAND_1 entry stays hidden unless the proxy button cannot be placed (see fallback).
    this._setNativeVisible(false);

    const isTarget = this._detectTargetLibrary();
    console.info(`${TAG} init`, { list: this._getListInfo(), isTargetLibrary: isTarget });
    if (!isTarget) {
      return;
    }

    // Only one instance may own the button (guards against the command set being registered twice).
    const globals = window as unknown as Record<string, unknown>;
    if (globals[OWNER_KEY]) {
      console.info(`${TAG} another instance already owns the button - skipping this one`);
      return;
    }
    globals[OWNER_KEY] = this;
    this._ownsButton = true;

    this._sp = spfi().using(SPFx(this.context));

    this._injectCss(STYLE_UPLOAD, HIDE_UPLOAD_CSS);
    this._injectCss(STYLE_FILTER_PILLS, HIDE_FILTER_PILLS_CSS);
    this._injectCss(STYLE_NEW, HIDE_NEW_CSS);

    this._startObserver();
    this._scheduleEnsure(0);
    this._fallbackTimer = setTimeout(() => this._enableNativeFallback(), NATIVE_FALLBACK_MS);

    await this._refreshPerms();

    // Term sets load in the background so they never delay the button.
    this._loadTermOptions().catch((e) => console.warn(`${TAG} term preload failed`, e));

    this.context.listView.listViewStateChangedEvent.add(this, this._onListViewStateChanged);
  }

  protected onDispose(): void {
    this._disposed = true;
    if (this._ownsButton) {
      delete (window as unknown as Record<string, unknown>)[OWNER_KEY];
      this._ownsButton = false;
    }
    if (this._ensureTimer !== undefined) clearTimeout(this._ensureTimer);
    if (this._fallbackTimer !== undefined) clearTimeout(this._fallbackTimer);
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

    console.warn(`${TAG} No upload term sets found in: ${TERM_GROUP_CANDIDATES.join(', ')}`);
  }

  // ---------------------------------------------------------------------------
  // Native command (fallback) handling
  // ---------------------------------------------------------------------------

  private _setNativeVisible(visible: boolean): void {
    const cmd = this.tryGetCommand('COMMAND_1');
    if (cmd && cmd.visible !== visible) {
      cmd.visible = visible;
      this.raiseOnChange();
    } else if (cmd && !visible) {
      this.raiseOnChange();
    }
  }

  private _enableNativeFallback(): void {
    if (this._disposed || this._proxyPlaced) return;
    console.warn(`${TAG} Could not place the button in the command bar - showing the standard command instead.`);
    this._nativeFallbackActive = true;
    document.getElementById(STYLE_NATIVE_CMD)?.remove();
    this._setNativeVisible(this._canShowCommand);
  }

  private _onProxyPlaced(): void {
    if (this._fallbackTimer !== undefined) {
      clearTimeout(this._fallbackTimer);
      this._fallbackTimer = undefined;
    }
    this._nativeFallbackActive = false;
    this._setNativeVisible(false);
    this._injectCss(STYLE_NATIVE_CMD, this._hideNativeCmdCss());
  }

  // ---------------------------------------------------------------------------
  // Command bar button
  // ---------------------------------------------------------------------------

  private _getCmdTitle(): string {
    const items = (this.manifest as unknown as { items?: Record<string, { title?: string | { default?: string } }> })
      .items;
    const t = items?.COMMAND_1?.title;
    return (typeof t === 'string' ? t : t?.default) ?? 'Document Upload';
  }

  private _hideNativeCmdCss(): string {
    const title = this._getCmdTitle().replace(/"/g, '\\"');
    return `
    button[role="menuitem"][aria-label="${title}"],
    button[role="button"][aria-label="${title}"],
    button[data-id="COMMAND_1"],
    button[data-automationid="COMMAND_1"] {
      display:none!important;
    }
  `;
  }

  private _injectCss(id: string, css: string): void {
    if (document.getElementById(id)) return;
    const style = document.createElement('style');
    style.id = id;
    style.textContent = css;
    document.head.appendChild(style);
  }

  private _getCommandBar(): Element {
    return (
      document.querySelector('[data-automationid="commandBarWrapper"]') ||
      document.querySelector('[role="menubar"]') ||
      document.querySelector('.ms-CommandBar') ||
      document.body
    );
  }

  private _commandItems(bar: Element): HTMLElement[] {
    let items = Array.from(bar.querySelectorAll<HTMLElement>('button'));
    if (items.length === 0) {
      items = Array.from(bar.querySelectorAll<HTMLElement>('[role="menuitem"]'));
    }
    return items.filter((el) => el.id !== PROXY_ID && !el.closest(`#${PROXY_ID}`));
  }

  /** Hides the standard Upload / New / "Create or upload" buttons - this button replaces them. */
  private _hideNativeControls(bar: Element): void {
    if (bar === document.body) return;
    bar.querySelectorAll<HTMLElement>('button, [role="menuitem"]').forEach((el) => {
      if (el.id === PROXY_ID) return;
      if (HIDE_NATIVE_LABELS.indexOf(labelOf(el)) !== -1) {
        el.style.setProperty('display', 'none', 'important');
      }
    });
  }

  private _findAnchor(bar: Element): HTMLElement | undefined {
    const items = this._commandItems(bar).filter((el) => el.style.display !== 'none');

    const oneDrive = items.find((el) => labelOf(el).indexOf(ANCHOR_LABEL) !== -1);
    if (oneDrive) return oneDrive;

    const grid = items.find(
      (el) =>
        el.getAttribute('data-id') === 'editInGridView' || el.getAttribute('data-automationid') === 'gridCommand'
    );
    if (grid) return grid;

    return items.find((el) => HIDE_NATIVE_LABELS.indexOf(labelOf(el)) === -1);
  }

  private _createProxy(anchor: HTMLElement): HTMLButtonElement {
    const title = this._getCmdTitle();
    const anchorText = (anchor.textContent ?? '').trim();
    const proxy = anchor.cloneNode(true) as HTMLButtonElement;

    proxy.id = PROXY_ID;
    proxy.setAttribute('type', 'button');
    proxy.setAttribute('data-id', 'DocumentUploadProxy');
    proxy.setAttribute('data-automationid', 'DocumentUploadProxy');
    proxy.setAttribute('aria-label', title);
    proxy.setAttribute('aria-haspopup', 'false');
    proxy.setAttribute('aria-expanded', 'false');
    proxy.removeAttribute('title');
    proxy.removeAttribute('data-actions');
    proxy.removeAttribute('aria-describedby');
    proxy.removeAttribute('aria-disabled');
    proxy.removeAttribute('disabled');

    let labelSet = false;
    proxy.querySelectorAll<HTMLElement>('span').forEach((s) => {
      if (!labelSet && s.children.length === 0 && (s.textContent ?? '').trim() === anchorText) {
        s.textContent = title;
        labelSet = true;
      }
    });

    if (labelSet) {
      const icon = proxy.querySelector<HTMLElement>('i[data-icon-name], i[name], svg, img');
      const holder = document.createElement('span');
      holder.style.display = 'inline-flex';
      holder.innerHTML = UPLOAD_ICON_SVG;
      if (icon && icon.parentElement) {
        icon.parentElement.replaceChild(holder, icon);
      } else {
        proxy.insertBefore(holder, proxy.firstChild);
      }
    } else {
      proxy.innerHTML = '';
      const holder = document.createElement('span');
      holder.style.display = 'inline-flex';
      holder.style.alignItems = 'center';
      holder.innerHTML = UPLOAD_ICON_SVG;
      const text = document.createElement('span');
      text.textContent = title;
      holder.appendChild(text);
      proxy.appendChild(holder);
    }

    proxy.onclick = (e) => {
      e.preventDefault();
      e.stopPropagation();
      if (!this._canShowCommand) return;
      this.openFormDialogPlain();
    };

    return proxy;
  }

  private _ensureProxy(): void {
    if (this._disposed) return;

    const bar = this._getCommandBar();
    this._hideNativeControls(bar);

    const anchor = this._findAnchor(bar);
    if (!anchor || !anchor.parentElement) {
      if (this._retries++ < MAX_PLACE_RETRIES) this._scheduleEnsure(250);
      return;
    }

    let proxy = document.getElementById(PROXY_ID) as HTMLButtonElement | null;
    if (!proxy) {
      proxy = this._createProxy(anchor);
      console.info(`${TAG} button created next to "${(anchor.textContent ?? '').trim()}"`);
    }

    // If the anchor is the only child of a wrapper, place the button in front of the wrapper.
    const host = anchor.parentElement;
    const target: HTMLElement = host.children.length === 1 && host.parentElement ? host : anchor;
    if (target.previousElementSibling !== proxy) {
      target.insertAdjacentElement('beforebegin', proxy);
    }

    const anchorOrder = parseInt(getComputedStyle(target).order || '0', 10);
    proxy.style.order = String((isNaN(anchorOrder) ? 0 : anchorOrder) - 1);
    proxy.style.flex = '0 0 auto';
    proxy.style.marginRight = '4px';
    proxy.style.alignSelf = 'center';
    proxy.style.display = this._canShowCommand ? '' : 'none';

    if (!this._proxyPlaced) {
      this._proxyPlaced = true;
      this._onProxyPlaced();
    }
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
    this._observer = new MutationObserver(() => {
      this._scheduleEnsure(50);
    });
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

    const proxy = document.getElementById(PROXY_ID);
    if (proxy) proxy.style.display = this._canShowCommand ? '' : 'none';
    if (this._nativeFallbackActive) this._setNativeVisible(this._canShowCommand);
    this._scheduleEnsure(0);
  }

  private _onListViewStateChanged = (): void => {
    this._refreshPerms().catch(console.error);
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