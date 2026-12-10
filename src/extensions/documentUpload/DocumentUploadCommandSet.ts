import { Log } from '@microsoft/sp-core-library';
import {
  BaseListViewCommandSet,
  type IListViewCommandSetExecuteEventParameters
} from '@microsoft/sp-listview-extensibility';
import { spfi, SPFx, SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/security';
import '@pnp/sp/site-users/web';
import '@pnp/sp/site-groups/web';

import { stripClientLibraryMetadataColumns } from './FormDialog';
import SubmitDocumentDialog, { type ISelectedDocument } from './SubmitDocumentDialog';
import { CLIENT_DOCUMENT_LIBRARY } from './utils/constant';
import TRANSFER_ICON_URL from './assets/data-transfer.png';

export interface IDocumentUploadCommandSetProperties {
  sampleTextOne?: string;
  sampleTextTwo?: string;
}

interface IListInfo {
  id?: string;
  title?: string;
  displayName?: string;
  serverRelativeUrl?: string;
}

const LOG_SOURCE = 'DocumentUploadCommandSet';
const TAG = '[Document Transfer]';

const OWNER_KEY = '__documentUploadOwner';
/** Legacy Document Upload proxy only — always strip. */
const UPLOAD_PROXY_ID = 'document-upload-proxy';
/** Visible Document Transfer button injected into the primary command bar. */
const TRANSFER_PROXY_ID = 'submit-document-proxy';
const SUBMIT_BAR_ID = 'submit-document-bar';
const LEGACY_STICKY_HSCROLL_IDS = ['aa-sticky-hscroll', 'document-upload-sticky-hscroll'];
const LEGACY_SCROLLBAR_STYLE_IDS = ['aa-doc-scrollbar-style', 'document-upload-scrollbar-style'];

function labelOf(el: Element): string {
  return (el.getAttribute('aria-label') ?? el.textContent ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
}

/**
 * Root cause (1.8.75): relying only on native SPFx COMMAND_1 hid Transfer — SharePoint
 * often parks custom commands in overflow / hides them when disabled.
 *
 * Fix: inject a compact Transfer button into the LEFT primary command group (after New),
 * never hide/move Create, never run a heavy MutationObserver that fights the bar layout.
 * Keep COMMAND_1 hidden to avoid a duplicate overflow entry.
 */
export default class DocumentUploadCommandSet extends BaseListViewCommandSet<IDocumentUploadCommandSetProperties> {
  private _sp!: SPFI;
  private _canTransfer = false;
  private _disposed = false;
  private _ownsClient = false;
  private _stripAttempted = false;
  private _ensureTimer?: ReturnType<typeof setTimeout>;
  private _timers: ReturnType<typeof setTimeout>[] = [];
  private _observer?: MutationObserver;
  /** Same teal as Invoice library "Add invoice" button. */
  private _transferBg = '#0f766e';
  private _transferBgHover = '#0d9488';

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized DocumentUploadCommandSet');

    // Native SPFx command stays hidden — the visible Transfer control is the DOM proxy.
    this._setNativeCommandVisible(false);

    this._removeLegacyUploadArtifacts();
    this._clearStaleCreateButtonInlineHide();

    const isClientLibrary = this._matchesLibrary(CLIENT_DOCUMENT_LIBRARY);
    const currentListKey = this._getCurrentListKey();
    const globals = window as unknown as Record<string, unknown>;
    const existingOwner = globals[OWNER_KEY] as
      | { instance: DocumentUploadCommandSet; listKey: string }
      | undefined;

    console.info(`${TAG} init`, {
      list: this._getListInfo(),
      listKey: currentListKey,
      isClientLibrary
    });

    if (!isClientLibrary) {
      if (existingOwner && existingOwner.instance !== this) {
        existingOwner.instance._releaseOwnership();
      }
      this._removeTransferProxy();
      this._removeLegacyUploadArtifacts();
      this._clearStaleCreateButtonInlineHide();
      this._setNativeCommandVisible(false);
      return;
    }

    this._sp = spfi().using(SPFx(this.context));

    if (existingOwner && existingOwner.instance !== this) {
      if (existingOwner.listKey === currentListKey && !existingOwner.instance._disposed) {
        // Another instance owns the bar — still strip columns; do not steal Transfer.
        await this._stripClientMetadataColumns();
        return;
      }
      existingOwner.instance._releaseOwnership();
      this._removeTransferProxy();
    }

    globals[OWNER_KEY] = { instance: this, listKey: currentListKey };
    this._ownsClient = true;

    await this._refreshPerms();
    this._scheduleEnsure(0);
    await this._stripClientMetadataColumns();

    // Re-assert Transfer a few times as SharePoint finishes painting the bar.
    [300, 1000, 2500].forEach((ms) => {
      const t = setTimeout(() => {
        if (!this._disposed && this._ownsClient) {
          this._clearStaleCreateButtonInlineHide();
          this._ensureTransferProxy();
        }
      }, ms);
      this._timers.push(t);
    });

    this._startLightObserver();

    if (!this._disposed && this._ownsClient) {
      this.context.listView.listViewStateChangedEvent.add(this, this._onListViewStateChanged);
    }
  }

  /** One-time clear of display:none left by older packages on New — do not re-parent. */
  private _clearStaleCreateButtonInlineHide(): void {
    document
      .querySelectorAll<HTMLElement>(
        'button[data-automationid="newCommand"], button[data-automationid="New"], button[data-id="New"], [data-automationid="newCommand"]'
      )
      .forEach((el) => {
        if (el.style.display === 'none') {
          el.style.removeProperty('display');
          console.info(`${TAG} cleared stale display:none on New`);
        }
        const parent = el.parentElement;
        if (parent && parent.style.display === 'none' && parent.childElementCount <= 2) {
          parent.style.removeProperty('display');
        }
      });
  }

  private _removeLegacyUploadArtifacts(): void {
    document
      .querySelectorAll(`#${UPLOAD_PROXY_ID}, [data-doc-upload-proxy="1"]`)
      .forEach((el) => el.remove());
    document.querySelectorAll(`#${SUBMIT_BAR_ID}`).forEach((el) => el.remove());
    LEGACY_STICKY_HSCROLL_IDS.forEach((id) => document.getElementById(id)?.remove());
    LEGACY_SCROLLBAR_STYLE_IDS.forEach((id) => document.getElementById(id)?.remove());
  }

  private _removeTransferProxy(): void {
    document
      .querySelectorAll(`#${TRANSFER_PROXY_ID}, [data-submit-doc-proxy="1"]`)
      .forEach((el) => el.remove());
  }

  private _releaseOwnership(): void {
    if (this._ensureTimer !== undefined) {
      clearTimeout(this._ensureTimer);
      this._ensureTimer = undefined;
    }
    this._timers.forEach((t) => clearTimeout(t));
    this._timers = [];
    this._observer?.disconnect();
    this._observer = undefined;
    try {
      this.context.listView.listViewStateChangedEvent.remove(this, this._onListViewStateChanged);
    } catch {
      // ignore
    }
    const globals = window as unknown as Record<string, unknown>;
    const owner = globals[OWNER_KEY] as { instance: DocumentUploadCommandSet } | undefined;
    if (owner?.instance === this) {
      delete globals[OWNER_KEY];
    }
    this._ownsClient = false;
    this._removeTransferProxy();
    this._setNativeCommandVisible(false);
  }

  protected onDispose(): void {
    this._disposed = true;
    this._releaseOwnership();
    this._removeLegacyUploadArtifacts();
    super.onDispose();
  }

  public onExecute(event: IListViewCommandSetExecuteEventParameters): void {
    // COMMAND_1 is hidden; kept as a safe overflow fallback if SharePoint surfaces it.
    if (event.itemId === 'COMMAND_1') {
      if (!this._canTransfer) {
        console.warn(`${TAG} Transfer blocked — user is not a site admin or owner`);
        return;
      }
      this._openSubmitDocumentDialog();
      return;
    }
    throw new Error('Unknown command');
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
      // keep raw
    }
    return path.toLowerCase();
  }

  private _getCurrentListKey(): string {
    const path = this._getDecodedPath();
    const list = this._getListInfo();
    const relUrl = (list?.serverRelativeUrl ?? '').replace(/\/+$/, '').toLowerCase();
    if (relUrl && path.indexOf(relUrl) === 0) {
      return relUrl;
    }
    const formsIdx = path.indexOf('/forms/');
    return formsIdx !== -1 ? path.slice(0, formsIdx) : path;
  }

  private _matchesLibrary(spec: { titles: string[]; urlSegments: string[] }): boolean {
    const path = this._getDecodedPath();
    const list = this._getListInfo();
    const relUrl = (list?.serverRelativeUrl ?? '').replace(/\/+$/, '').toLowerCase();
    const listMatchesUrl = !!relUrl && path.indexOf(relUrl) === 0;

    if (!listMatchesUrl) {
      return spec.urlSegments.some((s) => path.indexOf(`/${s.toLowerCase()}/`) !== -1);
    }

    const title = (list?.title ?? list?.displayName ?? '').trim().toLowerCase();
    const lastSegment = relUrl.split('/').pop() ?? '';

    return (
      spec.titles.some((t) => t.toLowerCase() === title) ||
      spec.urlSegments.some((s) => s.toLowerCase() === lastSegment)
    );
  }

  private _setNativeCommandVisible(visible: boolean): void {
    const cmd = this.tryGetCommand('COMMAND_1');
    if (cmd && cmd.visible !== visible) {
      cmd.visible = visible;
      this.raiseOnChange();
    }
  }

  private _getCommandBar(): Element | undefined {
    return (
      document.querySelector('[data-automationid="commandBarWrapper"]') ||
      document.querySelector('[role="menubar"]') ||
      document.querySelector('.ms-CommandBar') ||
      undefined
    );
  }

  private _itemOf(button: HTMLElement): HTMLElement {
    const host = button.parentElement;
    return host && host.children.length === 1 && host.parentElement ? host : button;
  }

  /** True when the control is painted in the toolbar (not an overflow/template clone). */
  private _isVisiblyRendered(el: HTMLElement): boolean {
    const r = el.getBoundingClientRect();
    if (r.width < 24 || r.height < 24) return false;
    const cs = window.getComputedStyle(el);
    return cs.display !== 'none' && cs.visibility !== 'hidden' && cs.opacity !== '0';
  }

  /**
   * Prefer the visible toolbar "Create or upload" control.
   * Root cause of short Transfer: querySelector returned a hidden/overflow New clone
   * (tiny or unmeasurable) → fallback 32px height while the real Create stayed taller.
   */
  private _findNativeCreateButton(bar: Element): HTMLElement | undefined {
    const candidates: HTMLElement[] = [];
    const add = (raw: Element | null | undefined): void => {
      if (!raw || !(raw instanceof HTMLElement)) return;
      const btn = (raw.closest('button') ?? raw) as HTMLElement;
      if (!(btn instanceof HTMLElement)) return;
      if (btn.id === TRANSFER_PROXY_ID || btn.getAttribute('data-submit-doc-proxy') === '1') return;
      if (!candidates.includes(btn)) candidates.push(btn);
    };

    const collect = (root: ParentNode): void => {
      root
        .querySelectorAll(
          'button[data-automationid="newCommand"], button[data-automationid="New"], button[data-id="New"], [data-automationid="newCommand"]'
        )
        .forEach(add);

      root.querySelectorAll<HTMLElement>('button, [role="menuitem"], [role="button"]').forEach((el) => {
        const auto = (el.getAttribute('data-automationid') ?? el.getAttribute('data-id') ?? '').toLowerCase();
        if (auto === 'newcommand' || auto === 'new') {
          add(el);
          return;
        }
        if (/create or upload/i.test(labelOf(el))) add(el);
      });
    };

    collect(bar);
    // Visible Create can sit just outside the first wrapper we resolved.
    if (bar !== document.body) collect(document.body);

    const visible = candidates.filter((el) => this._isVisiblyRendered(el));
    const pool = visible.length ? visible : candidates;
    if (!pool.length) return undefined;

    // Largest painted control is the toolbar Create the user sees.
    pool.sort((a, b) => {
      const ra = a.getBoundingClientRect();
      const rb = b.getBoundingClientRect();
      return rb.height * rb.width - ra.height * ra.width;
    });
    return pool[0];
  }

  private _scheduleEnsure(delay: number): void {
    if (this._ensureTimer !== undefined || this._disposed || !this._ownsClient) return;
    this._ensureTimer = setTimeout(() => {
      this._ensureTimer = undefined;
      this._ensureTransferProxy();
    }, delay);
  }

  /**
   * Light observer: only re-add Transfer if SharePoint wiped it.
   * Does not touch Create/New styling or placement.
   */
  private _startLightObserver(): void {
    if (this._observer) return;
    this._observer = new MutationObserver(() => {
      if (this._disposed || !this._ownsClient) return;
      if (!document.getElementById(TRANSFER_PROXY_ID)) {
        this._scheduleEnsure(80);
      }
    });
    this._observer.observe(document.body, { childList: true, subtree: true });
  }

  private _ensureTransferProxy(): void {
    if (this._disposed || !this._ownsClient) return;
    if (!this._matchesLibrary(CLIENT_DOCUMENT_LIBRARY)) {
      this._removeTransferProxy();
      return;
    }

    this._setNativeCommandVisible(false);
    this._removeLegacyUploadArtifacts();

    // Site admins / Owners only — never inject the control for everyone else.
    if (!this._canTransfer) {
      this._removeTransferProxy();
      return;
    }

    const bar = this._getCommandBar();
    if (!bar) return;

    const existing = Array.from(
      document.querySelectorAll<HTMLElement>(`#${TRANSFER_PROXY_ID}, [data-submit-doc-proxy="1"]`)
    );
    let btn = existing[0] as HTMLButtonElement | undefined;
    existing.slice(1).forEach((extra) => extra.remove());

    if (!btn) {
      btn = this._createTransferProxy();
      console.info(`${TAG} Transfer button added to primary command bar`);
    } else {
      this._bindTransferClick(btn);
    }

    this._placeTransferBesideCreate(bar, btn);
    this._matchCreateButtonLook(bar, btn);
    this._updateTransferEnabled(btn);
    // Re-measure after layout — Create finishes painting after our first inject.
    requestAnimationFrame(() => {
      if (this._disposed || !btn.isConnected) return;
      this._matchCreateButtonLook(bar, btn);
    });
    // Second pass: SPO often swaps the visible New control shortly after selection.
    const t = setTimeout(() => {
      if (this._disposed || !btn.isConnected) return;
      this._matchCreateButtonLook(bar, btn);
    }, 200);
    this._timers.push(t);
  }

  /**
   * Mirror Create or upload's size/shape onto Document Transfer.
   * Color stays Add-invoice teal (#0f766e) — intentionally not Create's theme blue.
   */
  private _matchCreateButtonLook(bar: Element, btn: HTMLElement): void {
    const createBtn = this._findNativeCreateButton(bar);
    if (!createBtn) {
      this._applyTransferFallbackLook(btn);
      return;
    }

    const rect = createBtn.getBoundingClientRect();
    const cs = window.getComputedStyle(createBtn);
    // Use the largest reliable metric — Fluent sometimes reports a short CSS height
    // while offset/bounding box reflect the taller painted control.
    const measuredHeight = Math.max(
      rect.height,
      createBtn.offsetHeight,
      createBtn.clientHeight,
      parseFloat(cs.height) || 0,
      parseFloat(cs.minHeight) || 0
    );
    const measuredWidth = Math.max(
      rect.width,
      createBtn.offsetWidth,
      createBtn.clientWidth,
      parseFloat(cs.width) || 0,
      parseFloat(cs.minWidth) || 0
    );

    if (measuredHeight < 24 || measuredWidth < 24) {
      this._applyTransferFallbackLook(btn);
      return;
    }

    const height = `${Math.round(measuredHeight)}px`;
    const width = `${Math.round(measuredWidth)}px`;

    const hasBorder = cs.borderTopStyle !== 'none' && parseFloat(cs.borderTopWidth || '0') > 0;
    const border = hasBorder
      ? `${cs.borderTopWidth} ${cs.borderTopStyle} ${cs.borderTopColor}`
      : '1px solid #ffffff';

    // Prefer Create's own padding so vertical rhythm matches (not a flattened 0 16px).
    const padding =
      cs.padding && cs.padding !== '0px' ? cs.padding : `${Math.max(0, Math.round((measuredHeight - 20) / 2))}px 16px`;

    Object.assign(btn.style, {
      height,
      width,
      minHeight: height,
      minWidth: width,
      maxHeight: height,
      boxSizing: 'border-box',
      padding,
      display: btn.style.display === 'none' ? 'none' : 'inline-flex',
      alignItems: 'center',
      justifyContent: 'center',
      gap: '6px',
      borderRadius: cs.borderRadius && cs.borderRadius !== '0px' ? cs.borderRadius : '8px',
      border,
      backgroundColor: this._transferBg,
      color: '#ffffff',
      fontSize: cs.fontSize || '14px',
      fontWeight: cs.fontWeight || '600',
      fontFamily: cs.fontFamily || 'inherit',
      lineHeight: cs.lineHeight && cs.lineHeight !== 'normal' ? cs.lineHeight : 'normal',
      letterSpacing: cs.letterSpacing || 'normal',
      boxShadow: '0 1px 3px rgba(15, 118, 110, 0.28)',
      overflow: 'hidden',
      textOverflow: 'ellipsis',
      whiteSpace: 'nowrap'
    });
  }

  /** When Create is not measurable yet, use a taller primary look closer to SPO Create. */
  private _applyTransferFallbackLook(btn: HTMLElement): void {
    Object.assign(btn.style, {
      height: '40px',
      minHeight: '40px',
      padding: '0 16px',
      boxSizing: 'border-box',
      alignItems: 'center',
      justifyContent: 'center',
      // Create is a rounded rectangle, not a full capsule.
      borderRadius: '8px',
      border: '1px solid #ffffff',
      backgroundColor: this._transferBg,
      color: '#ffffff',
      fontSize: '14px',
      fontWeight: '600',
      lineHeight: 'normal',
      boxShadow: 'none'
    });
  }

  private _placeTransferBesideCreate(bar: Element, btn: HTMLElement): void {
    const createBtn = this._findNativeCreateButton(bar);
    if (createBtn) {
      const createItem = this._itemOf(createBtn);
      // Keep Transfer immediately before Create (matches library toolbar order).
      if (btn.nextElementSibling !== createItem) {
        createItem.insertAdjacentElement('beforebegin', btn);
      }
      return;
    }

    // Fallback: left/primary command group — do not park next to Edit in grid (right side).
    const leftGroup =
      bar.querySelector('.ms-CommandBar-primaryCommand') ||
      bar.querySelector('[class*="primaryCommand"]') ||
      bar.querySelector('[data-automationid="commandBar"]') ||
      bar;

    if (btn.parentElement !== leftGroup || leftGroup.firstElementChild === btn) {
      // Prefer after the first real command if present, else prepend.
      const firstBtn = Array.from(leftGroup.querySelectorAll<HTMLElement>('button')).find(
        (el) => el.id !== TRANSFER_PROXY_ID && el.getAttribute('data-submit-doc-proxy') !== '1'
      );
      if (firstBtn) {
        const host = this._itemOf(firstBtn);
        if (host.nextElementSibling !== btn) {
          host.insertAdjacentElement('afterend', btn);
        }
      } else if (!btn.isConnected || btn.parentElement !== leftGroup) {
        leftGroup.insertBefore(btn, leftGroup.firstChild);
      }
    }
  }

  private _createTransferProxy(): HTMLButtonElement {
    const btn = document.createElement('button');
    btn.id = TRANSFER_PROXY_ID;
    btn.setAttribute('data-submit-doc-proxy', '1');
    btn.setAttribute('data-id', 'SubmitDocumentProxy');
    btn.setAttribute('data-automationid', 'SubmitDocumentProxy');
    btn.setAttribute('type', 'button');
    btn.setAttribute('aria-label', 'Document Transfer');
    Object.assign(btn.style, {
      display: 'inline-flex',
      alignItems: 'center',
      justifyContent: 'center',
      gap: '6px',
      // Defaults match typical SPO Create; overwritten by _matchCreateButtonLook.
      height: '40px',
      minHeight: '40px',
      padding: '0 16px',
      marginLeft: '4px',
      marginRight: '8px',
      flex: '0 0 auto',
      borderRadius: '8px',
      border: '1px solid #ffffff',
      boxSizing: 'border-box',
      backgroundColor: this._transferBg,
      color: '#ffffff',
      fontSize: '14px',
      fontWeight: '600',
      fontFamily: 'inherit',
      cursor: 'pointer',
      whiteSpace: 'nowrap',
      lineHeight: 'normal',
      overflow: 'hidden',
      textOverflow: 'ellipsis',
      boxShadow: 'none'
    });

    const iconHolder = document.createElement('span');
    iconHolder.style.display = 'inline-flex';
    iconHolder.style.alignItems = 'center';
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
    labelSpan.textContent = 'Document Transfer';

    btn.appendChild(iconHolder);
    btn.appendChild(labelSpan);

    btn.onmouseenter = () => {
      if (!btn.disabled) btn.style.backgroundColor = this._transferBgHover;
    };
    btn.onmouseleave = () => {
      btn.style.backgroundColor = this._transferBg;
    };

    this._bindTransferClick(btn);
    return btn;
  }

  private _bindTransferClick(btn: HTMLButtonElement): void {
    btn.onclick = (e) => {
      e.preventDefault();
      e.stopPropagation();
      if (!this._canTransfer || btn.disabled) return;
      this._openSubmitDocumentDialog();
    };
  }

  private _updateTransferEnabled(btn?: HTMLButtonElement): void {
    const target =
      btn ??
      (document.getElementById(TRANSFER_PROXY_ID) as HTMLButtonElement | null) ??
      undefined;
    if (!target) return;

    const count = this._getSelectedDocuments().length;
    // Visible only after one or more documents are selected.
    const visible = this._canTransfer && count > 0;
    target.style.display = visible ? 'inline-flex' : 'none';
    target.disabled = !visible;
    target.style.opacity = '1';
    target.style.cursor = visible ? 'pointer' : 'default';
    target.style.backgroundColor = this._transferBg;

    const labelSpan = target.querySelector<HTMLElement>('.submit-doc-label');
    if (labelSpan && labelSpan.textContent !== 'Document Transfer') {
      labelSpan.textContent = 'Document Transfer';
    }

    // When shown, re-sync size/chrome with Create (Create may have finished layout).
    if (visible) {
      const bar = this._getCommandBar();
      if (bar) this._matchCreateButtonLook(bar, target);
    }
  }

  /**
   * Document Transfer is limited to site collection admins and members of the
   * site Owners group. Fail closed when the check cannot be completed.
   */
  private async _refreshPerms(): Promise<void> {
    try {
      const [me, ownerGroup, myGroups] = await Promise.all([
        this._sp.web.currentUser.select('Id', 'IsSiteAdmin', 'LoginName')(),
        this._sp.web.associatedOwnerGroup.select('Id', 'Title')(),
        this._sp.web.currentUser.groups.select('Id', 'Title')()
      ]);

      const isSiteAdmin = !!me.IsSiteAdmin;
      const isOwner = myGroups.some((g) => g.Id === ownerGroup.Id);
      this._canTransfer = isSiteAdmin || isOwner;

      console.info(`${TAG} canTransfer`, {
        canTransfer: this._canTransfer,
        isSiteAdmin,
        isOwner,
        ownerGroup: ownerGroup.Title,
        login: me.LoginName
      });
    } catch (e) {
      console.warn(`${TAG} permission check failed - hiding Transfer`, e);
      this._canTransfer = false;
    }
  }

  private _getCurrentList(): ReturnType<SPFI['web']['lists']['getById']> {
    const list = this._getListInfo();
    if (list?.id) return this._sp.web.lists.getById(list.id);
    if (list?.serverRelativeUrl) return this._sp.web.getList(list.serverRelativeUrl);
    throw new Error('Could not resolve current library.');
  }

  private async _stripClientMetadataColumns(): Promise<void> {
    if (this._stripAttempted) return;
    this._stripAttempted = true;
    try {
      const list = this._getListInfo();
      const libraryUrl = (list?.serverRelativeUrl ?? '').replace(/\/+$/, '');
      const listId = list?.id;
      const removed = await stripClientLibraryMetadataColumns(this._sp, libraryUrl, listId);
      if (removed) {
        window.setTimeout(() => this._refreshLibraryView(), 500);
        window.setTimeout(() => {
          if (!this._disposed) this._refreshLibraryView();
        }, 2000);
      }
    } catch (e) {
      console.warn(`${TAG} Client Documents metadata strip failed`, e);
      this._stripAttempted = false;
    }
  }

  private _onListViewStateChanged = (): void => {
    if (!this._ownsClient) return;
    this._updateTransferEnabled();
    this._scheduleEnsure(0);
  };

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
      zIndex: '1000002',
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
    title.textContent = 'Document Transfer';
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
    if (!this._canTransfer) {
      console.warn(`${TAG} Transfer blocked — user is not a site admin or owner`);
      return;
    }

    const selectedDocuments = this._getSelectedDocuments();
    if (selectedDocuments.length === 0) {
      this._showSelectPrompt(
        'Please select at least one document using the checkboxes on the left before clicking Document Transfer.'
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
          window.setTimeout(() => this._openLibraryWithoutReload(targetLibraryUrl), 100);
        } else {
          window.setTimeout(() => this._refreshLibraryView(), 100);
        }
      }
    });

    dlg.show().catch(console.error);
  }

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

  private _openLibraryWithoutReload(targetServerRelativeUrl: string): void {
    const norm = (p: string): string => {
      let s = p;
      try {
        s = decodeURIComponent(p);
      } catch {
        // keep raw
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
      window.location.href = targetServerRelativeUrl;
    };

    if (!navLink) {
      window.location.href = targetServerRelativeUrl;
      return;
    }

    navLink.click();
    window.setTimeout(fallback, 3000);
  }

  private _reloadLibraryPage(): void {
    console.warn(`${TAG} Refresh command not found; reloading the library page`);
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
    const direct = document.querySelector<HTMLButtonElement>(
      'button[data-automationid="overflowButton"], button[aria-label="More commands"], button[aria-label="More"], button[title="More commands"]'
    );
    if (direct) return direct;
    const host = document.querySelector<HTMLElement>('[data-icon-name="More"]')?.closest('button');
    return host instanceof HTMLButtonElement ? host : undefined;
  }
}
