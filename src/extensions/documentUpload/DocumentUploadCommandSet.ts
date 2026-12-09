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

import { stripClientLibraryMetadataColumns } from './FormDialog';
import SubmitDocumentDialog, { type ISelectedDocument } from './SubmitDocumentDialog';
import { CLIENT_DOCUMENT_LIBRARY } from './utils/constant';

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
/** Legacy DOM proxies from older packages — strip leftovers only; do not re-inject. */
const PROXY_ID = 'document-upload-proxy';
const SUBMIT_PROXY_ID = 'submit-document-proxy';
const SUBMIT_BAR_ID = 'submit-document-bar';
const LEGACY_STICKY_HSCROLL_IDS = ['aa-sticky-hscroll', 'document-upload-sticky-hscroll'];
const LEGACY_SCROLLBAR_STYLE_IDS = ['aa-doc-scrollbar-style', 'document-upload-scrollbar-style'];

/**
 * Client Documents: native SPFx "Document Transfer" command (no DOM injection).
 * Native SharePoint New / Create or upload is left completely alone so it stays
 * in the primary command bar (not pushed into overflow / cropped at the end).
 */
export default class DocumentUploadCommandSet extends BaseListViewCommandSet<IDocumentUploadCommandSetProperties> {
  private _sp!: SPFI;
  private _canTransfer = false;
  private _disposed = false;
  private _ownsClient = false;
  private _stripAttempted = false;
  private _cleanupTimers: ReturnType<typeof setTimeout>[] = [];

  public async onInit(): Promise<void> {
    Log.info(LOG_SOURCE, 'Initialized DocumentUploadCommandSet');

    // Always start hidden; enable only on Client Documents.
    this._setTransferCommand(false, true);

    this._removeLegacyDomArtifacts();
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
      if (existingOwner?.instance === this || (existingOwner && existingOwner.listKey !== currentListKey)) {
        if (existingOwner?.instance && existingOwner.instance !== this) {
          existingOwner.instance._releaseOwnership();
        }
      }
      this._setTransferCommand(false, true);
      this._removeLegacyDomArtifacts();
      this._clearStaleCreateButtonInlineHide();
      return;
    }

    this._sp = spfi().using(SPFx(this.context));

    if (existingOwner && existingOwner.instance !== this) {
      if (existingOwner.listKey === currentListKey && !existingOwner.instance._disposed) {
        // Another live instance already owns this library — still strip columns once.
        await this._stripClientMetadataColumns();
        return;
      }
      existingOwner.instance._releaseOwnership();
    }

    globals[OWNER_KEY] = { instance: this, listKey: currentListKey };
    this._ownsClient = true;

    await this._refreshPerms();
    this._syncTransferCommandState();
    await this._stripClientMetadataColumns();

    // One-shot leftover cleanup (no MutationObserver — that fought SharePoint and cropped New).
    [400, 1200, 3000].forEach((ms) => {
      const t = setTimeout(() => {
        if (this._disposed) return;
        this._removeLegacyDomArtifacts();
        this._clearStaleCreateButtonInlineHide();
        this._syncTransferCommandState();
      }, ms);
      this._cleanupTimers.push(t);
    });

    if (!this._disposed && this._ownsClient) {
      this.context.listView.listViewStateChangedEvent.add(this, this._onListViewStateChanged);
    }
  }

  /**
   * Root cause of cropped Create/upload: older builds set display:none on New, and
   * DOM-injected Transfer + MutationObserver pushed New into overflow.
   * Only clear inline display:none left on the real New control — never re-parent it.
   */
  private _clearStaleCreateButtonInlineHide(): void {
    const nodes = document.querySelectorAll<HTMLElement>(
      'button[data-automationid="newCommand"], button[data-automationid="New"], ' +
        'button[data-id="New"], [data-automationid="newCommand"]'
    );
    nodes.forEach((el) => {
      if (el.style.display === 'none') {
        el.style.removeProperty('display');
        console.info(`${TAG} cleared stale display:none on New command`);
      }
      const parent = el.parentElement;
      if (parent && parent.style.display === 'none' && parent.childElementCount <= 2) {
        parent.style.removeProperty('display');
      }
    });
  }

  private _removeLegacyDomArtifacts(): void {
    document.querySelectorAll(`#${PROXY_ID}, [data-doc-upload-proxy="1"]`).forEach((el) => el.remove());
    document
      .querySelectorAll(`#${SUBMIT_BAR_ID}, #${SUBMIT_PROXY_ID}, [data-submit-doc-proxy="1"]`)
      .forEach((el) => el.remove());
    LEGACY_STICKY_HSCROLL_IDS.forEach((id) => document.getElementById(id)?.remove());
    LEGACY_SCROLLBAR_STYLE_IDS.forEach((id) => document.getElementById(id)?.remove());
  }

  private _releaseOwnership(): void {
    this._cleanupTimers.forEach((t) => clearTimeout(t));
    this._cleanupTimers = [];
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
    this._setTransferCommand(false, true);
  }

  protected onDispose(): void {
    this._disposed = true;
    this._releaseOwnership();
    this._removeLegacyDomArtifacts();
    super.onDispose();
  }

  public onExecute(event: IListViewCommandSetExecuteEventParameters): void {
    if (event.itemId === 'COMMAND_1') {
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

  private _setTransferCommand(visible: boolean, disabled: boolean): void {
    const cmd = this.tryGetCommand('COMMAND_1');
    if (!cmd) return;
    let changed = false;
    if (cmd.visible !== visible) {
      cmd.visible = visible;
      changed = true;
    }
    if (cmd.disabled !== disabled) {
      cmd.disabled = disabled;
      changed = true;
    }
    if (changed) {
      this.raiseOnChange();
    }
  }

  private _syncTransferCommandState(): void {
    if (!this._ownsClient || this._disposed) {
      this._setTransferCommand(false, true);
      return;
    }
    const hasSelection = this._getSelectedDocuments().length > 0;
    // Visible on Client Documents; enabled only when files are selected.
    this._setTransferCommand(this._canTransfer, !hasSelection);
  }

  private async _refreshPerms(): Promise<void> {
    try {
      const perms = await this._getCurrentList().getCurrentUserEffectivePermissions();
      this._canTransfer = !!this._sp.web.hasPermissions(perms, PermissionKind.AddListItems);
    } catch (e) {
      console.warn(`${TAG} permission check failed - showing Transfer`, e);
      this._canTransfer = true;
    }
    console.info(`${TAG} canTransfer`, this._canTransfer);
  }

  private _getCurrentList(): ReturnType<SPFI['web']['lists']['getById']> {
    const list = this._getListInfo();
    const listId = list?.id;
    if (listId) return this._sp.web.lists.getById(listId);

    const serverRelativeUrl = list?.serverRelativeUrl;
    if (serverRelativeUrl) return this._sp.web.getList(serverRelativeUrl);

    throw new Error('Could not resolve current library.');
  }

  private async _stripClientMetadataColumns(): Promise<void> {
    if (this._stripAttempted) return;
    this._stripAttempted = true;
    try {
      const list = this._getListInfo();
      const libraryUrl = (list?.serverRelativeUrl ?? '').replace(/\/+$/, '');
      const listId = list?.id;
      console.info(`${TAG} stripping metadata columns from Client Documents`, { libraryUrl, listId });
      const removed = await stripClientLibraryMetadataColumns(this._sp, libraryUrl, listId);
      if (removed) {
        // Hard refresh the view so SharePoint drops stale view fields from the grid.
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
    this._syncTransferCommandState();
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
