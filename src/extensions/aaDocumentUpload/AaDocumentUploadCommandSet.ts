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
import SubmitDocumentDialog, { type ISelectedDocument } from './SubmitDocumentDialog';
import { CLIENT_DOCUMENT_LIBRARY, TARGET_LIBRARY } from './utils/constant';
import TRANSFER_ICON_URL from './assets/data-transfer.png';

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
const SUBMIT_PROXY_ID = 'submit-document-proxy';
const SUBMIT_BAR_ID = 'submit-document-bar';
const SCROLLBAR_STYLE_ID = 'aa-doc-scrollbar-style';
const STICKY_HSCROLL_ID = 'aa-sticky-hscroll';

/** The command-bar button is placed immediately before the command whose label contains this text. */
const ANCHOR_LABEL = 'add shortcut to onedrive';
/** Simple commands (no drop-down arrow) whose look is copied for the button; first one found is used. */
const STYLE_SOURCE_LABELS = ['forms', 'classify and extract'];

/** Document + upload-arrow icon (matches the attached upload logo; uses currentColor for enabled/disabled). */
const UPLOAD_ICON_SVG =
  '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" ' +
  'stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" ' +
  'aria-hidden="true" style="display:block;flex:0 0 auto">' +
  '<path d="M7 3.5h7.2L19 8.3V20a1.2 1.2 0 0 1-1.2 1.2H7A1.2 1.2 0 0 1 5.8 20V4.7A1.2 1.2 0 0 1 7 3.5z"/>' +
  '<path d="M14.2 3.5V8.3H19"/>' +
  '<path d="M8.2 9.2h4.4M8.2 12h3.2M8.2 14.8h2.4"/>' +
  '<circle cx="16.4" cy="16.6" r="4.2" fill="#fff" stroke="currentColor"/>' +
  '<path d="M16.4 18.6V14.7M14.7 16.2l1.7-1.7 1.7 1.7"/>' +
  '</svg>';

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
  private _isClientLibrary = false;
  private _disposed = false;
  private _ownsProxy = false;
  private _ownsScrollbarWatcher = false;
  private _observer?: MutationObserver;
  private _resizeObserver?: ResizeObserver;
  private _observedScrollTarget?: HTMLElement;
  private _activeScroller?: HTMLElement;
  private _syncingScroll = false;
  private _ensureTimer?: ReturnType<typeof setTimeout>;
  private _scrollbarTimers: ReturnType<typeof setTimeout>[] = [];
  private _scrollbarInterval?: ReturnType<typeof setInterval>;
  private _onWindowResize = (): void => this._scheduleEnsure(50);
  private _onScrollerScroll = (): void => {
    if (this._syncingScroll || !this._activeScroller) return;
    const stickyBar = document.getElementById(STICKY_HSCROLL_ID);
    if (!stickyBar) return;
    this._syncingScroll = true;
    stickyBar.scrollLeft = this._activeScroller.scrollLeft;
    this._syncingScroll = false;
  };
  private _onStickyBarScroll = (): void => {
    if (this._syncingScroll || !this._activeScroller) return;
    const stickyBar = document.getElementById(STICKY_HSCROLL_ID);
    if (!stickyBar) return;
    this._syncingScroll = true;
    this._activeScroller.scrollLeft = stickyBar.scrollLeft;
    this._syncingScroll = false;
  };

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized AaDocumentUploadCommandSet');

    // Hidden until we know this is a target library and the user may add items.
    this._setCommandVisible(false);

    // Ensure the bottom horizontal scrollbar stays permanently visible and hide native
    // "+ Create or upload" on all document libraries.
    this._ensureScrollbarStyle();
    this._ensureListScrollbar();
    this._hideNativeCreateButton();
    this._schedulePostLoadScrollbarChecks();

    const isTarget = this._matchesLibrary(TARGET_LIBRARY);
    this._isClientLibrary = this._matchesLibrary(CLIENT_DOCUMENT_LIBRARY);
    const currentListKey = this._getCurrentListKey();
    const globals = window as unknown as Record<string, unknown>;
    const existingOwner = globals[OWNER_KEY] as
      | { instance: AaDocumentUploadCommandSet; listKey: string }
      | undefined;

    console.info(`${TAG} init`, {
      list: this._getListInfo(),
      listKey: currentListKey,
      isTargetLibrary: isTarget,
      isClientLibrary: this._isClientLibrary
    });

    if (!isTarget) {
      // Navigated to a non-target library (e.g. Tax, Permanent, Integra, Consulting, Uncategorized):
      // yield any stale owner from a previous library and strip leftover Document Upload / Transfer buttons.
      if (existingOwner && existingOwner.instance !== this) {
        existingOwner.instance._releaseOwnership();
      }
      this._removeProxyDom();
      this._removeSubmitDom();

      // Still keep the bottom scrollbar visible as SharePoint re-renders non-target libraries.
      if (!globals['__aaScrollbarWatcher']) {
        globals['__aaScrollbarWatcher'] = this;
        this._ownsScrollbarWatcher = true;
        this._startObserver();
      }
      return;
    }

    this._sp = spfi().using(SPFx(this.context));

    // The site can register this command set more than once on the same library.
    // Only one instance owns the command-bar button per library; if the user navigated here
    // via SPA from another library, take over ownership from the previous library's instance.
    if (existingOwner && existingOwner.instance !== this) {
      if (existingOwner.listKey === currentListKey && !existingOwner.instance._disposed) {
        return;
      }
      existingOwner.instance._releaseOwnership();
      this._removeProxyDom();
      this._removeSubmitDom();
    }

    globals[OWNER_KEY] = { instance: this, listKey: currentListKey };
    this._ownsProxy = true;
    this._startObserver();
    this._scheduleEnsure(0);

    await this._refreshPerms();

    if (!this._disposed && this._ownsProxy) {
      this.context.listView.listViewStateChangedEvent.add(this, this._onListViewStateChanged);
    }
  }

  private _removeProxyDom(): void {
    document.querySelectorAll(`#${PROXY_ID}, [data-doc-upload-proxy="1"]`).forEach((el) => el.remove());
  }

  private _removeSubmitDom(): void {
    document
      .querySelectorAll(`#${SUBMIT_BAR_ID}, #${SUBMIT_PROXY_ID}, [data-submit-doc-proxy="1"]`)
      .forEach((el) => el.remove());
  }

  private _releaseOwnership(): void {
    if (this._ensureTimer !== undefined) {
      clearTimeout(this._ensureTimer);
      this._ensureTimer = undefined;
    }
    this._observer?.disconnect();
    this._observer = undefined;
    try {
      this.context.listView.listViewStateChangedEvent.remove(this, this._onListViewStateChanged);
    } catch {
      // ignore if already removed
    }
    const globals = window as unknown as Record<string, unknown>;
    const owner = globals[OWNER_KEY] as { instance: AaDocumentUploadCommandSet } | undefined;
    if (owner?.instance === this) {
      delete globals[OWNER_KEY];
    }
    this._ownsProxy = false;
  }

  protected onDispose(): void {
    this._disposed = true;
    if (this._ensureTimer !== undefined) clearTimeout(this._ensureTimer);
    this._scrollbarTimers.forEach((t) => clearTimeout(t));
    this._scrollbarTimers = [];
    if (this._scrollbarInterval !== undefined) {
      clearInterval(this._scrollbarInterval);
      this._scrollbarInterval = undefined;
    }
    window.removeEventListener('resize', this._onWindowResize);
    if (this._activeScroller) {
      this._activeScroller.removeEventListener('scroll', this._onScrollerScroll);
      this._activeScroller = undefined;
    }
    const stickyBar = document.getElementById(STICKY_HSCROLL_ID);
    if (stickyBar) {
      stickyBar.removeEventListener('scroll', this._onStickyBarScroll);
    }
    this._observer?.disconnect();
    this._observer = undefined;
    this._resizeObserver?.disconnect();
    this._resizeObserver = undefined;
    this._observedScrollTarget = undefined;
    try {
      this.context.listView.listViewStateChangedEvent.remove(this, this._onListViewStateChanged);
    } catch {
      // ignore if never attached
    }
    const globals = window as unknown as Record<string, unknown>;
    if (this._ownsScrollbarWatcher) {
      if (globals['__aaScrollbarWatcher'] === this) {
        delete globals['__aaScrollbarWatcher'];
      }
      this._ownsScrollbarWatcher = false;
    }
    if (this._ownsProxy) {
      this._removeProxyDom();
      this._removeSubmitDom();
      const owner = globals[OWNER_KEY] as { instance: AaDocumentUploadCommandSet } | undefined;
      if (owner?.instance === this) {
        delete globals[OWNER_KEY];
      }
      this._ownsProxy = false;
    }
    // Remove the sticky scrollbar only when no active library instance remains on the page.
    if (!globals[OWNER_KEY] && !globals['__aaScrollbarWatcher']) {
      stickyBar?.remove();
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

  private _schedulePostLoadScrollbarChecks(): void {
    window.addEventListener('resize', this._onWindowResize);
    // SharePoint's React list often finishes column layout 1-4s after initial render without
    // triggering a childList mutation on the scroll container. Re-assert scrollbar & toolbar state.
    [300, 1000, 2200, 4500].forEach((ms) => {
      const timer = setTimeout(() => {
        if (!this._disposed) {
          this._ensureScrollbarStyle();
          this._ensureListScrollbar();
          this._hideNativeCreateButton();
        }
      }, ms);
      this._scrollbarTimers.push(timer);
    });
    // Lightweight periodic sync so column resizes / left-nav collapses keep the sticky bar aligned.
    this._scrollbarInterval = setInterval(() => {
      if (!this._disposed) {
        this._ensureListScrollbar();
        this._hideNativeCreateButton();
      }
    }, 1000);
  }

  private _ensureScrollbarStyle(): void {
    if (document.getElementById(SCROLLBAR_STYLE_ID)) return;
    const style = document.createElement('style');
    style.id = SCROLLBAR_STYLE_ID;
    // Render a viewport-pinned synced horizontal scrollbar (#aa-sticky-hscroll) on document.body
    // for Client Documents (where the Transfer Documents bar pushes the native bottom scrollbar
    // below the fold). Never mutate SharePoint's own scroll container styles so there is zero
    // reflow or ResizeObserver feedback loop.
    style.textContent = `
      #${STICKY_HSCROLL_ID} {
        position: fixed !important;
        bottom: 0 !important;
        height: 16px !important;
        overflow-x: scroll !important;
        overflow-y: hidden !important;
        background: #f3f2f1 !important;
        border-top: 1px solid #e1dfdd !important;
        z-index: 9990 !important;
        box-sizing: border-box !important;
        scrollbar-width: auto !important;
        scrollbar-color: #8a8886 #f3f2f1 !important;
      }
      #${STICKY_HSCROLL_ID}::-webkit-scrollbar {
        display: block !important;
        height: 14px !important;
        -webkit-appearance: none !important;
      }
      #${STICKY_HSCROLL_ID}::-webkit-scrollbar-thumb {
        background-color: #8a8886 !important;
        border-radius: 7px !important;
        border: 3px solid #f3f2f1 !important;
      }
      #${STICKY_HSCROLL_ID}::-webkit-scrollbar-thumb:hover {
        background-color: #605e5c !important;
      }
      #${STICKY_HSCROLL_ID}::-webkit-scrollbar-track {
        background-color: #f3f2f1 !important;
      }
    `;
    document.head.appendChild(style);
  }

  private _findListScroller(grid: HTMLElement): HTMLElement | undefined {
    const candidates = new Set<HTMLElement>();

    // 1) Ancestors of the grid (excluding body/html and the sticky scrollbar itself).
    let node: HTMLElement | null = grid;
    for (let depth = 0; depth < 14 && node && node !== document.body && node !== document.documentElement; depth++) {
      if (node.id !== STICKY_HSCROLL_ID && node.clientWidth > 200) {
        candidates.add(node);
      }
      node = node.parentElement;
    }

    // 2) Descendants of ListRoot / grid that are scrollable viewports or overflow horizontally.
    const listRoot = document.querySelector<HTMLElement>('[data-automationid="ListRoot"]') || grid;
    listRoot
      .querySelectorAll<HTMLElement>('[data-is-scrollable="true"], .ms-ScrollablePane--contentContainer, [role="grid"], div')
      .forEach((el) => {
        if (el.id !== STICKY_HSCROLL_ID && el.clientWidth > 200 && el.clientHeight > 60) {
          if (el.scrollWidth > el.clientWidth + 4) {
            candidates.add(el);
          }
        }
      });

    // Pick the candidate with the largest actual horizontal overflow that contains or is inside the grid.
    let bestOverflow: HTMLElement | undefined;
    let bestDelta = 0;

    candidates.forEach((el) => {
      if (!el.contains(grid) && !grid.contains(el) && el !== grid) return;
      const delta = el.scrollWidth - el.clientWidth;
      if (delta > 4 && el.clientHeight > 60) {
        // Prefer the element with the largest overflow; on ties, prefer the one containing the whole grid.
        if (delta > bestDelta || (delta === bestDelta && bestOverflow && el.contains(grid) && !bestOverflow.contains(grid))) {
          bestDelta = delta;
          bestOverflow = el;
        }
      }
    });

    return bestOverflow;
  }

  private _hideStickyScrollbar(): void {
    const stickyBar = document.getElementById(STICKY_HSCROLL_ID);
    if (stickyBar && stickyBar.style.display !== 'none') {
      stickyBar.style.display = 'none';
    }
  }

  private _ensureListScrollbar(): void {
    // Now that Transfer Documents lives in the top command bar, SharePoint's own native
    // horizontal scrollbar is visible on every library (including Client Documents).
    // Remove any leftover sticky scrollbar so only the single native scrollbar is shown.
    document.getElementById(STICKY_HSCROLL_ID)?.remove();
  }

  private _getListInfo(): IListInfo | undefined {
    const pcList = (this.context.pageContext as unknown as { list?: IListInfo }).list;
    const lvList = (this.context.listView as unknown as { list?: IListInfo }).list;
    return pcList ?? lvList;
  }

  private _getDecodedPath(): string {
    let path = window.location.pathname;
    try {
      path = decodeURIComponent(path);
    } catch {
      // keep raw path
    }
    return path.toLowerCase();
  }

  private _getCurrentListKey(): string {
    const path = this._getDecodedPath();
    const list = this._getListInfo();
    const relUrl = (list?.serverRelativeUrl ?? '').replace(/\/+$/, '').toLowerCase();
    // Only trust pageContext/listView serverRelativeUrl when it matches the live URL path.
    if (relUrl && path.indexOf(relUrl) === 0) {
      return relUrl;
    }
    // Fall back to the library root portion of the URL (everything before /forms/).
    const formsIdx = path.indexOf('/forms/');
    return formsIdx !== -1 ? path.slice(0, formsIdx) : path;
  }

  private _matchesLibrary(spec: { titles: string[]; urlSegments: string[] }): boolean {
    const path = this._getDecodedPath();
    const list = this._getListInfo();
    const relUrl = (list?.serverRelativeUrl ?? '').replace(/\/+$/, '').toLowerCase();
    const listMatchesUrl = !!relUrl && path.indexOf(relUrl) === 0;

    if (!listMatchesUrl) {
      // List info is missing or stale during SPA navigation - match directly against the live URL.
      return spec.urlSegments.some((s) => path.indexOf(`/${s.toLowerCase()}/`) !== -1);
    }

    const title = (list?.title ?? list?.displayName ?? '').trim().toLowerCase();
    const lastSegment = relUrl.split('/').pop() ?? '';

    return (
      spec.titles.some((t) => t.toLowerCase() === title) ||
      spec.urlSegments.some((s) => s.toLowerCase() === lastSegment)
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
        el.id !== SUBMIT_PROXY_ID &&
        el.getAttribute('data-doc-upload-proxy') !== '1' &&
        el.getAttribute('data-submit-doc-proxy') !== '1' &&
        !el.closest(`#${PROXY_ID}, [data-doc-upload-proxy="1"], #${SUBMIT_PROXY_ID}, [data-submit-doc-proxy="1"]`)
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

      // Remove the copied icons (including any drop-down arrow) and put the upload logo in front of the label.
      button.querySelectorAll('i, svg, img').forEach((icon) => icon.remove());
      const holder = document.createElement('span');
      holder.className = 'aa-upload-icon-holder';
      holder.style.display = 'inline-flex';
      holder.style.alignItems = 'center';
      holder.style.justifyContent = 'center';
      holder.style.flex = '0 0 auto';
      holder.style.marginRight = '8px';
      holder.style.color = '#323130';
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
        if (!this._canShowCommand || (button as HTMLButtonElement).disabled) return;
        this.openFormDialogPlain();
      };
    }

    proxy.id = PROXY_ID;
    proxy.setAttribute('data-doc-upload-proxy', '1');
    return proxy;
  }

  private _ensureProxy(): void {
    if (this._disposed || !this._ownsProxy) return;

    if (!this._matchesLibrary(TARGET_LIBRARY)) {
      this._removeProxyDom();
      this._removeSubmitDom();
      return;
    }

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

    // Re-check library on every pass so SPA navigation never leaves Transfer Documents on another library.
    this._isClientLibrary = this._matchesLibrary(CLIENT_DOCUMENT_LIBRARY);
    if (this._isClientLibrary) {
      this._ensureSubmitProxy(proxy);
    } else {
      this._removeSubmitDom();
      this._setUploadProxyDisabled(false);
    }
    this._hideNativeCreateButton();
  }

  /**
   * Hides SharePoint's native "+ Create or upload" button across all document libraries.
   * Skips buttons inside modal dialogs so no dialog action buttons are affected.
   */
  private _hideNativeCreateButton(): void {
    const createLabel = /^\+?\s*(create or upload|create|new)(\s|$)/;
    document.querySelectorAll<HTMLElement>('button').forEach((el) => {
      if (el.id === PROXY_ID || el.id === SUBMIT_PROXY_ID) return;
      if (el.getAttribute('data-doc-upload-proxy') === '1' || el.getAttribute('data-submit-doc-proxy') === '1') return;
      if (el.closest('[role="dialog"], .ms-Dialog, .dms-modal, .sdoc-modal')) return;
      if (!createLabel.test(labelOf(el))) return;
      const host = this._itemOf(el);
      if (host.style.display !== 'none') {
        host.style.display = 'none';
        console.info(`${TAG} native "Create or upload" button hidden on this library`);
      }
    });
  }

  private _createSubmitProxy(): HTMLButtonElement {
    const btn = document.createElement('button');
    btn.id = SUBMIT_PROXY_ID;
    btn.setAttribute('data-submit-doc-proxy', '1');
    btn.setAttribute('data-id', 'SubmitDocumentProxy');
    btn.setAttribute('data-automationid', 'SubmitDocumentProxy');
    btn.setAttribute('type', 'button');
    btn.setAttribute('aria-label', 'Transfer Documents');
    Object.assign(btn.style, {
      display: 'inline-flex',
      alignItems: 'center',
      gap: '6px',
      padding: '6px 16px',
      marginRight: '8px',
      flex: '0 0 auto',
      borderRadius: '16px',
      border: 'none',
      backgroundColor: '#0047bb',
      color: '#ffffff',
      fontSize: '13px',
      fontWeight: '600',
      fontFamily: 'inherit',
      cursor: 'pointer',
      whiteSpace: 'nowrap',
      lineHeight: '20px',
      boxShadow: '0 1px 3px rgba(0, 71, 187, 0.25)'
    });

    const iconHolder = document.createElement('span');
    iconHolder.style.display = 'inline-flex';
    iconHolder.style.alignItems = 'center';
    iconHolder.style.justifyContent = 'center';
    iconHolder.style.flex = '0 0 auto';

    const iconImg = document.createElement('img');
    iconImg.src = TRANSFER_ICON_URL;
    iconImg.alt = '';
    iconImg.setAttribute('aria-hidden', 'true');
    Object.assign(iconImg.style, {
      width: '16px',
      height: '16px',
      objectFit: 'contain',
      display: 'block'
    });
    iconHolder.appendChild(iconImg);

    const labelSpan = document.createElement('span');
    labelSpan.className = 'submit-doc-label';
    labelSpan.textContent = 'Transfer Documents';

    btn.appendChild(iconHolder);
    btn.appendChild(labelSpan);

    btn.onmouseenter = () => {
      if (!btn.disabled) btn.style.backgroundColor = '#003a8f';
    };
    btn.onmouseleave = () => {
      btn.style.backgroundColor = '#0047bb';
    };
    btn.onclick = (e) => {
      e.preventDefault();
      e.stopPropagation();
      if (!this._canShowCommand || btn.disabled) return;
      this._openSubmitDocumentDialog();
    };

    return btn;
  }

  private _ensureSubmitProxy(uploadProxy: HTMLElement): void {
    // Remove any legacy standalone bar wrapper if present.
    document.querySelectorAll<HTMLElement>(`#${SUBMIT_BAR_ID}`).forEach((el) => el.remove());

    const existingBtns = Array.from(
      document.querySelectorAll<HTMLElement>(`#${SUBMIT_PROXY_ID}, [data-submit-doc-proxy="1"]`)
    );
    let btn: HTMLElement | undefined = existingBtns[0];
    existingBtns.slice(1).forEach((extra) => extra.remove());

    if (!btn) {
      btn = this._createSubmitProxy();
      console.info(`${TAG} Transfer Documents button added beside Document Upload`);
    } else {
      // Re-bind click handler to the current live instance in case the DOM node survived SPA navigation.
      const btnEl = btn as HTMLButtonElement;
      btnEl.onclick = (e) => {
        e.preventDefault();
        e.stopPropagation();
        if (!this._canShowCommand || btnEl.disabled) return;
        this._openSubmitDocumentDialog();
      };
    }

    // Place Transfer Documents immediately to the left of Document Upload in the command bar.
    if (uploadProxy.previousElementSibling !== btn) {
      uploadProxy.insertAdjacentElement('beforebegin', btn);
    }

    const desiredDisplay = this._canShowCommand ? 'inline-flex' : 'none';
    if (btn.style.display !== desiredDisplay) {
      btn.style.display = desiredDisplay;
    }

    this._updateSubmitButtonLabel(btn);
  }

  private _setUploadProxyDisabled(disabled: boolean): void {
    const proxy = document.getElementById(PROXY_ID);
    if (!proxy) return;
    const uploadBtn = (proxy.tagName === 'BUTTON' ? proxy : proxy.querySelector('button')) as HTMLButtonElement | null;
    if (!uploadBtn) return;

    const applyDisabledStyles = (): void => {
      uploadBtn.disabled = disabled;
      uploadBtn.setAttribute('aria-disabled', disabled ? 'true' : 'false');
      uploadBtn.style.cursor = disabled ? 'not-allowed' : '';
      uploadBtn.style.pointerEvents = disabled ? 'none' : '';
      // Keep full opacity so the label/icon stay readable; use solid gray tones instead.
      uploadBtn.style.opacity = '1';
      if (disabled) {
        uploadBtn.style.color = '#605e5c';
        uploadBtn.style.backgroundColor = '#f3f2f1';
        uploadBtn.style.borderColor = '#c8c6c4';
        uploadBtn.style.borderStyle = 'solid';
        uploadBtn.style.borderWidth = uploadBtn.style.borderWidth || '1px';
      } else {
        uploadBtn.style.color = '';
        uploadBtn.style.backgroundColor = '';
        uploadBtn.style.borderColor = '';
        uploadBtn.style.borderStyle = '';
        uploadBtn.style.borderWidth = '';
      }

      uploadBtn.querySelectorAll<HTMLElement>('span, label').forEach((el) => {
        if (el.classList.contains('aa-upload-icon-holder') || el.querySelector('img, svg, i')) return;
        el.style.color = disabled ? '#605e5c' : '';
      });

      const iconHolder = uploadBtn.querySelector<HTMLElement>('.aa-upload-icon-holder');
      if (iconHolder) {
        iconHolder.style.color = disabled ? '#605e5c' : '#323130';
        iconHolder.style.opacity = '1';
      }
    };

    if (uploadBtn.disabled !== disabled) {
      applyDisabledStyles();
    } else if (disabled) {
      // Re-assert gray styles if SharePoint re-rendered the cloned button chrome.
      applyDisabledStyles();
    }
  }

  private _updateSubmitButtonLabel(btn?: HTMLElement): void {
    const target = (btn ?? document.getElementById(SUBMIT_PROXY_ID) ?? undefined) as HTMLButtonElement | undefined;
    const count = this._getSelectedDocuments().length;

    // Disable Document Upload while one or more documents are selected in Client Documents.
    this._setUploadProxyDisabled(this._isClientLibrary && count > 0);

    if (!target) return;
    const labelSpan = target.querySelector<HTMLElement>('.submit-doc-label');
    if (labelSpan && labelSpan.textContent !== 'Transfer Documents') {
      labelSpan.textContent = 'Transfer Documents';
    }
    const shouldDisable = count === 0;
    if (target.disabled !== shouldDisable) {
      target.disabled = shouldDisable;
      target.style.opacity = shouldDisable ? '0.45' : '1';
      target.style.cursor = shouldDisable ? 'not-allowed' : 'pointer';
      if (shouldDisable) {
        target.style.backgroundColor = '#0047bb';
      }
    }
  }

  private _getSelectedDocuments(): ISelectedDocument[] {
    const rows = this.context.listView.selectedRows ?? [];
    const docs: ISelectedDocument[] = [];
    rows.forEach((row) => {
      const fsObjType = String(row.getValueByName('FSObjType') ?? '0');
      if (fsObjType === '1') return;
      const serverRelativeUrl = String(row.getValueByName('FileRef') ?? '').trim();
      const name = String(row.getValueByName('FileLeafRef') ?? '').trim();
      const id = Number(row.getValueByName('ID') ?? 0);
      if (serverRelativeUrl && name) {
        docs.push({ id, name, serverRelativeUrl });
      }
    });
    return docs;
  }

  private _showSelectPrompt(message: string): void {
    const overlay = document.createElement('div');
    Object.assign(overlay.style, {
      position: 'fixed',
      inset: '0',
      background: 'rgba(0, 0, 0, 0.35)',
      display: 'flex',
      alignItems: 'center',
      justifyContent: 'center',
      zIndex: '10002',
      padding: '16px'
    });
    const card = document.createElement('div');
    Object.assign(card.style, {
      background: '#fff',
      borderRadius: '10px',
      padding: '24px 28px',
      maxWidth: '420px',
      width: '100%',
      boxShadow: '0 12px 36px rgba(0, 0, 0, 0.25)',
      fontFamily: '"Segoe UI", -apple-system, BlinkMacSystemFont, Roboto, sans-serif'
    });
    const title = document.createElement('h4');
    title.textContent = 'Transfer Documents';
    Object.assign(title.style, { margin: '0 0 10px', fontSize: '18px', color: '#0047bb' });
    const body = document.createElement('p');
    body.textContent = message;
    Object.assign(body.style, { margin: '0 0 18px', fontSize: '14px', color: '#333', lineHeight: '1.5' });
    const okBtn = document.createElement('button');
    okBtn.type = 'button';
    okBtn.textContent = 'OK';
    Object.assign(okBtn.style, {
      background: '#0047bb',
      color: '#fff',
      border: 'none',
      borderRadius: '6px',
      padding: '9px 20px',
      fontSize: '13px',
      fontWeight: '600',
      cursor: 'pointer',
      float: 'right'
    });
    okBtn.onclick = () => overlay.remove();
    card.appendChild(title);
    card.appendChild(body);
    card.appendChild(okBtn);
    overlay.appendChild(card);
    document.body.appendChild(overlay);
  }

  private _openSubmitDocumentDialog(): void {
    const selectedDocuments = this._getSelectedDocuments();
    if (selectedDocuments.length === 0) {
      this._showSelectPrompt(
        'Please select at least one document using the checkboxes on the left before clicking Transfer Documents.'
      );
      return;
    }

    const list = this._getListInfo();
    const currentLibraryRelativeUrl =
      list?.serverRelativeUrl ?? `${this.context.pageContext.web.serverRelativeUrl}/Shared Documents`;
    const currentLibraryTitle = list?.title || list?.displayName || 'Document';

    const dlg = new SubmitDocumentDialog({
      context: this.context,
      currentLibraryTitle,
      currentLibraryRelativeUrl,
      selectedDocuments,
      onCompleted: (targetLibraryUrl?: string) => {
        if (targetLibraryUrl) {
          // Open the target library through SharePoint's in-page navigation (no page load).
          window.setTimeout(() => this._openLibraryWithoutReload(targetLibraryUrl), 100);
        } else {
          window.setTimeout(() => this._refreshLibraryView(), 100);
        }
      }
    });

    dlg.show().catch(console.error);
  }

  private _scheduleEnsure(delay: number): void {
    if (this._ensureTimer !== undefined || this._disposed) return;
    this._ensureTimer = setTimeout(() => {
      this._ensureTimer = undefined;
      this._ensureListScrollbar();
      this._hideNativeCreateButton();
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
    this._updateSubmitButtonLabel();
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
      onCompleted: () => {
        // The dialog closes first. Then SharePoint's own Refresh command reloads
        // the library rows so the new file appears, without reloading the page.
        window.setTimeout(() => this._refreshLibraryView(), 100);
      },
      servicePreset: {
        label: libraryTitle ?? '',
        lock: true
      }
    });

    dlg.show().catch(console.error);
  }

  /** Reloads the library rows so a new upload appears. Uses SharePoint's Refresh command, not a full page load. */
  private _refreshLibraryView(): void {
    if (this._clickRefreshCommand()) {
      console.info(`${TAG} library view refreshed`);
      return;
    }

    const overflow = this._findOverflowButton();
    if (!overflow) {
      this._reloadLibraryPage();
      return;
    }

    overflow.click();
    window.setTimeout(() => {
      if (this._clickRefreshCommand()) {
        console.info(`${TAG} library view refreshed`);
        return;
      }
      document.body.click();
      this._reloadLibraryPage();
    }, 250);
  }

  /**
   * Opens another library the way a click on the site's left navigation does: SharePoint swaps the
   * library inside the page, so there is no full page load. If no matching link exists, or the
   * navigation does not happen, it falls back to a normal browser navigation so the user still
   * lands on the target library.
   */
  private _openLibraryWithoutReload(targetServerRelativeUrl: string): void {
    const norm = (p: string): string => {
      let s = p;
      try {
        s = decodeURIComponent(p);
      } catch {
        // keep the raw path
      }
      return s.replace(/\/+$/, '').toLowerCase();
    };
    const target = norm(targetServerRelativeUrl);
    const isTargetPath = (path: string): boolean => {
      const n = norm(path);
      return n === target || n.indexOf(`${target}/`) === 0;
    };

    const links = Array.from(document.querySelectorAll<HTMLAnchorElement>('a[href]')).filter((a) => {
      if (a.target && a.target !== '_self') return false;
      if (a.closest('[role="grid"], .ms-DetailsList')) return false;
      try {
        const url = new URL(a.href, window.location.href);
        return url.origin === window.location.origin && isTargetPath(url.pathname);
      } catch {
        return false;
      }
    });
    const navLink =
      links.find((a) => a.closest('nav, [role="navigation"], [data-automationid="SiteNav"], .ms-Nav')) ?? links[0];

    const fallback = (): void => {
      if (isTargetPath(window.location.pathname)) return;
      console.warn(`${TAG} in-page navigation did not happen; opening the target library normally`);
      window.location.href = targetServerRelativeUrl;
    };

    if (!navLink) {
      console.info(`${TAG} no navigation link for the target library; opening it normally`);
      window.location.href = targetServerRelativeUrl;
      return;
    }

    navLink.click();
    window.setTimeout(fallback, 3000);
  }

  private _reloadLibraryPage(): void {
    console.warn(`${TAG} Refresh command not found; reloading the library page so the new file appears`);
    window.location.reload();
  }

  private _clickRefreshCommand(): boolean {
    const control = this._findRefreshControl();
    if (!control) return false;
    control.click();
    return true;
  }

  private _findRefreshControl(): HTMLElement | undefined {
    const named = document.querySelector<HTMLElement>(
      'button[data-automationid="refreshCommand"], button[data-automation-id="refreshCommand"], button[data-automationid="Refresh"], button[name="Refresh"], button[data-id="Refresh"], button[data-id="refresh"], [role="menuitem"][name="Refresh"]'
    );
    if (named) return named;

    const byLabel = Array.from(document.querySelectorAll<HTMLElement>('button, [role="menuitem"]')).find((el) => {
      const explicit = el.getAttribute('aria-label') || el.getAttribute('title') || el.getAttribute('name') || '';
      const label = (explicit || el.textContent || '').replace(/\s+/g, ' ').trim().toLowerCase();
      return label === 'refresh' || label === 'refresh this view' || label === 'refresh list';
    });
    if (byLabel) return byLabel;

    const host = document.querySelector<HTMLElement>('[data-icon-name="Refresh"]')?.closest('button, [role="menuitem"]');
    return host instanceof HTMLElement ? host : undefined;
  }

  private _findOverflowButton(): HTMLButtonElement | undefined {
    const bar = this._getCommandBar();
    const scoped = bar?.querySelector<HTMLButtonElement>(
      'button[data-automationid="overflowButton"], button[aria-label="More commands"], button[aria-label="More"], button[title="More commands"]'
    );
    if (scoped) return scoped;

    const direct = document.querySelector<HTMLButtonElement>(
      'button[data-automationid="overflowButton"], button[aria-label="More commands"], button[aria-label="More"], button[title="More commands"]'
    );
    if (direct) return direct;

    const host = document.querySelector<HTMLElement>('[data-icon-name="More"]')?.closest('button');
    return host instanceof HTMLButtonElement ? host : undefined;
  }
}
