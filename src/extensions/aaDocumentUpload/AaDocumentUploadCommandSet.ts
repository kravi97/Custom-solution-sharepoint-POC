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
const STICKY_HSCROLL_SPACER_ID = 'aa-sticky-hscroll-spacer';

/** The command-bar button is placed immediately before the command whose label contains this text. */
const ANCHOR_LABEL = 'add shortcut to onedrive';
/** Simple commands (no drop-down arrow) whose look is copied for the button; first one found is used. */
const STYLE_SOURCE_LABELS = ['forms', 'classify and extract'];

const UPLOAD_ICON_SVG =
  '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 16 16" fill="none" ' +
  'stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" ' +
  'aria-hidden="true" style="margin-right:8px;flex:0 0 auto">' +
  '<path d="M8 11V2.5M4.5 6L8 2.5L11.5 6M2.5 10.5V13a.5.5 0 0 0 .5.5h10a.5.5 0 0 0 .5-.5v-2.5"/></svg>';

const SUBMIT_ICON_SVG =
  '<svg xmlns="http://www.w3.org/2000/svg" width="15" height="15" viewBox="0 0 16 16" fill="none" ' +
  'stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" ' +
  'aria-hidden="true" style="flex:0 0 auto">' +
  '<path d="M2 8h10M8.5 4.5L12 8l-3.5 3.5M14 3v10"/></svg>';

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
    // Keep the real list container horizontally scrollable while rendering an always-visible,
    // viewport-pinned synced horizontal scrollbar (#aa-sticky-hscroll) on document.body so
    // SharePoint's React re-renders and overflow:hidden ancestors can never hide or clip it.
    style.textContent = `
      [data-aa-scroller="1"] {
        overflow-x: auto !important;
        scrollbar-width: none !important;
      }
      [data-aa-scroller="1"]::-webkit-scrollbar:horizontal {
        height: 0 !important;
        display: none !important;
      }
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
    const grid =
      document.querySelector<HTMLElement>('[role="grid"]') ||
      document.querySelector<HTMLElement>('.ms-DetailsList') ||
      document.querySelector<HTMLElement>('[data-automationid="ListRoot"]');
    if (!grid) {
      this._hideStickyScrollbar();
      return;
    }

    const scroller = this._findListScroller(grid);
    if (!scroller || scroller.scrollWidth <= scroller.clientWidth + 4) {
      this._hideStickyScrollbar();
      return;
    }

    // If SharePoint's native horizontal scrollbar is already visible inside the viewport
    // (as on A&A, Tax, Permanent, Integra, Consulting, Uncategorized), do not render a
    // second sticky scrollbar on top of it.
    const rect = scroller.getBoundingClientRect();
    const nativeOx = window.getComputedStyle(scroller).overflowX;
    const nativeBarVisible =
      rect.bottom <= window.innerHeight - 2 &&
      rect.bottom > 0 &&
      (nativeOx === 'auto' || nativeOx === 'scroll');

    if (nativeBarVisible) {
      if (scroller.getAttribute('data-aa-scroller') === '1') {
        scroller.removeAttribute('data-aa-scroller');
        scroller.style.removeProperty('overflow-x');
      }
      this._hideStickyScrollbar();
      return;
    }

    // Clear stale markers if SharePoint mounted a different scroll container after data loaded.
    document.querySelectorAll<HTMLElement>('[data-aa-scroller="1"]').forEach((el) => {
      if (el !== scroller) {
        el.removeAttribute('data-aa-scroller');
        el.style.removeProperty('overflow-x');
      }
    });

    if (scroller.getAttribute('data-aa-scroller') !== '1') {
      scroller.setAttribute('data-aa-scroller', '1');
    }
    if (scroller.style.getPropertyValue('overflow-x') !== 'auto') {
      scroller.style.setProperty('overflow-x', 'auto', 'important');
    }

    // Attach two-way scroll sync to the active scroller.
    if (this._activeScroller !== scroller) {
      if (this._activeScroller) {
        this._activeScroller.removeEventListener('scroll', this._onScrollerScroll);
      }
      this._activeScroller = scroller;
      this._activeScroller.addEventListener('scroll', this._onScrollerScroll, { passive: true });
    }

    // Create or reuse the viewport-pinned horizontal scrollbar on document.body.
    let stickyBar = document.getElementById(STICKY_HSCROLL_ID) as HTMLDivElement | null;
    let spacer = document.getElementById(STICKY_HSCROLL_SPACER_ID) as HTMLDivElement | null;
    if (!stickyBar) {
      stickyBar = document.createElement('div');
      stickyBar.id = STICKY_HSCROLL_ID;
      spacer = document.createElement('div');
      spacer.id = STICKY_HSCROLL_SPACER_ID;
      spacer.style.height = '1px';
      stickyBar.appendChild(spacer);
      document.body.appendChild(stickyBar);
    } else if (!spacer) {
      spacer = document.createElement('div');
      spacer.id = STICKY_HSCROLL_SPACER_ID;
      spacer.style.height = '1px';
      stickyBar.appendChild(spacer);
    }
    stickyBar.removeEventListener('scroll', this._onStickyBarScroll);
    stickyBar.addEventListener('scroll', this._onStickyBarScroll, { passive: true });

    // Position the sticky bar directly under the visible list card.
    const left = Math.max(0, Math.round(rect.left));
    const right = Math.min(window.innerWidth, Math.round(rect.right));
    const width = Math.max(0, right - left);

    if (width < 120 || rect.bottom <= 0 || rect.top >= window.innerHeight) {
      this._hideStickyScrollbar();
      return;
    }

    if (stickyBar.style.display !== 'block') stickyBar.style.display = 'block';
    const leftPx = `${left}px`;
    const widthPx = `${width}px`;
    const spacerPx = `${scroller.scrollWidth}px`;
    if (stickyBar.style.left !== leftPx) stickyBar.style.left = leftPx;
    if (stickyBar.style.width !== widthPx) stickyBar.style.width = widthPx;
    if (spacer.style.width !== spacerPx) spacer.style.width = spacerPx;

    if (!this._syncingScroll && Math.abs(stickyBar.scrollLeft - scroller.scrollLeft) > 1) {
      this._syncingScroll = true;
      stickyBar.scrollLeft = scroller.scrollLeft;
      this._syncingScroll = false;
    }

    // Watch size changes on the grid/scroller so late column renders immediately update the bar.
    if (typeof ResizeObserver !== 'undefined' && this._observedScrollTarget !== scroller) {
      this._resizeObserver?.disconnect();
      this._resizeObserver = new ResizeObserver(() => this._scheduleEnsure(50));
      this._resizeObserver.observe(scroller);
      if (grid !== scroller) {
        this._resizeObserver.observe(grid);
      }
      this._observedScrollTarget = scroller;
    }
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
      this._ensureSubmitProxy(bar);
    } else {
      this._removeSubmitDom();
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
    iconHolder.innerHTML = SUBMIT_ICON_SVG;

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

  private _ensureSubmitProxy(bar: Element): void {
    const existingBars = Array.from(document.querySelectorAll<HTMLElement>(`#${SUBMIT_BAR_ID}`));
    let wrapper: HTMLElement | undefined = existingBars[0];
    existingBars.slice(1).forEach((extra) => extra.remove());

    if (!wrapper) {
      wrapper = document.createElement('div');
      wrapper.id = SUBMIT_BAR_ID;
      Object.assign(wrapper.style, {
        display: 'flex',
        justifyContent: 'flex-end',
        alignItems: 'center',
        width: '100%',
        padding: '6px 20px 2px 0',
        boxSizing: 'border-box'
      });
    }

    const existingBtns = Array.from(
      document.querySelectorAll<HTMLElement>(`#${SUBMIT_PROXY_ID}, [data-submit-doc-proxy="1"]`)
    );
    let btn: HTMLElement | undefined = existingBtns[0];
    existingBtns.slice(1).forEach((extra) => extra.remove());

    if (!btn) {
      btn = this._createSubmitProxy();
      console.info(`${TAG} Transfer Documents button added at top right`);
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

    if (btn.parentElement !== wrapper) {
      wrapper.appendChild(btn);
    }

    // Place the Transfer Documents bar right below the second toolbar and OUTSIDE any
    // horizontally scrolling list container so it stays fixed to the top right corner.
    const listGrid =
      document.querySelector<HTMLElement>('[data-automationid="ListRoot"]') ||
      document.querySelector<HTMLElement>('[role="grid"]') ||
      document.querySelector<HTMLElement>('.ms-DetailsList');

    let anchorContainer: HTMLElement | undefined = listGrid ?? undefined;
    while (anchorContainer && anchorContainer.parentElement) {
      const parent = anchorContainer.parentElement;
      const ox = window.getComputedStyle(parent).overflowX;
      if (ox === 'auto' || ox === 'scroll' || parent.scrollWidth > parent.clientWidth + 4) {
        anchorContainer = parent;
      } else {
        break;
      }
    }

    if (anchorContainer && anchorContainer.parentElement) {
      if (anchorContainer.previousElementSibling !== wrapper) {
        anchorContainer.insertAdjacentElement('beforebegin', wrapper);
      }
    } else if (bar.parentElement && bar.parentElement.nextElementSibling !== wrapper) {
      bar.parentElement.insertAdjacentElement('afterend', wrapper);
    }

    const desiredDisplay = this._canShowCommand ? 'flex' : 'none';
    if (wrapper.style.display !== desiredDisplay) {
      wrapper.style.display = desiredDisplay;
    }

    this._updateSubmitButtonLabel(btn);
  }

  private _updateSubmitButtonLabel(btn?: HTMLElement): void {
    const target = (btn ?? document.getElementById(SUBMIT_PROXY_ID) ?? undefined) as HTMLButtonElement | undefined;
    if (!target) return;
    const count = this._getSelectedDocuments().length;
    const labelSpan = target.querySelector<HTMLElement>('.submit-doc-label');
    const text = count > 0 ? `Transfer Documents (${count})` : 'Transfer Documents';
    if (labelSpan && labelSpan.textContent !== text) {
      labelSpan.textContent = text;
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
          window.location.href = targetLibraryUrl;
        } else {
          window.location.reload();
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
