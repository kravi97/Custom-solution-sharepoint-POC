import type { ListViewCommandSetContext } from '@microsoft/sp-listview-extensibility';
import { spfi, SPFx, SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/files';
import '@pnp/sp/folders';
import '@pnp/sp/items';
import '@pnp/sp/fields';
import '@pnp/sp/site-users/web';

import {
  buildMetadataValues,
  ensureLibraryColumnsAndView,
  nextAvailableName,
  sortByMonthNumber,
  type IMetadataSelection
} from './FormDialog';
import { getFileTypeIconUrl } from './assets/fileTypeIcons';
import { ALLOWED_DESTINATION_LIBRARIES, INTERNAL, OPTIONS, SYSTEM_LIBRARY_TITLES } from './utils/constant';
import type { MmdOption, TermSetFieldName } from './utils/type';
import { selectHtml, selectOptionByLabel, setSelectOptions } from './utils/termStoreUiHelpers';

export interface ISelectedDocument {
  id: number;
  name: string;
  serverRelativeUrl: string;
}

export interface ISubmitDocumentDialogProps {
  context: ListViewCommandSetContext;
  currentLibraryTitle: string;
  currentLibraryRelativeUrl: string;
  selectedDocuments: ISelectedDocument[];
  onCompleted?: (targetLibraryUrl?: string) => void;
}

interface ITargetLibraryOption {
  id: string;
  title: string;
  serverRelativeUrl: string;
}

interface IListQueryResult {
  Id: string;
  Title: string;
  RootFolder?: {
    ServerRelativeUrl?: string;
  };
}

type TransferAction = 'move' | 'copy';
type WizardStep = 1 | 2 | 3 | 4;

interface ICollectedMetadata {
  documentType?: string;
  service?: string;
  month?: string;
  year?: string;
  visibility?: string;
  source?: string;
  project: string;
  notes: string;
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/** Bold + highlight a name/value in confirmation copy and progress logs (no quotes). */
function highlightHtml(value: string): string {
  return `<strong class="sdoc-hl">${escapeHtml(value)}</strong>`;
}

/** Same SharePoint/Fluent file-type icons used in the document library list view. */
function fileTypeIconHtml(fileName: string): string {
  const src = escapeHtml(getFileTypeIconUrl(fileName, 16));
  return (
    `<img class="sdoc-file-icon" src="${src}" alt="" width="16" height="16" ` +
    `aria-hidden="true" draggable="false" />`
  );
}

export default class SubmitDocumentDialog {
  private _props: ISubmitDocumentDialogProps;
  private _sp: SPFI;
  private _host: HTMLDivElement;

  private _libraries: ITargetLibraryOption[] = [];
  private _selectedLibrary?: ITargetLibraryOption;
  private _action?: TransferAction;
  private _metadata: ICollectedMetadata = { project: '', notes: '' };
  private _submitting = false;
  /** Working copy of selected files so the user can remove mistaken picks in the wizard. */
  private _documents: ISelectedDocument[] = [];

  private $step1!: HTMLDivElement;
  private $step2!: HTMLDivElement;
  private $step3!: HTMLDivElement;
  private $step4!: HTMLDivElement;

  private $librarySelect!: HTMLSelectElement;
  private $step1Count!: HTMLParagraphElement;
  private $step1Submit!: HTMLButtonElement;
  private $step1Error!: HTMLDivElement;

  private $step2Summary!: HTMLDivElement;
  private $actionMoveCard!: HTMLDivElement;
  private $actionCopyCard!: HTMLDivElement;
  private $actionMoveRadio!: HTMLInputElement;
  private $actionCopyRadio!: HTMLInputElement;
  private $step2Next!: HTMLButtonElement;

  private $step3Title!: HTMLHeadingElement;
  private $step3Subtitle!: HTMLDivElement;
  private $DocumentType!: HTMLSelectElement;
  private $Service!: HTMLSelectElement;
  private $Month!: HTMLSelectElement;
  private $Year!: HTMLSelectElement;
  private $DocumentVisibility!: HTMLSelectElement;
  private $RegulatoryFlags!: HTMLSelectElement;
  private $DocumentStatus!: HTMLSelectElement;
  private $DocumentSource!: HTMLSelectElement;
  private $project!: HTMLInputElement;
  private $notes!: HTMLTextAreaElement;
  private $step3Submit!: HTMLButtonElement;
  private $step3Warning!: HTMLDivElement;
  private $step3Error!: HTMLDivElement;

  private $step4Heading!: HTMLHeadingElement;
  private $step4ActionBadge!: HTMLSpanElement;
  private $step4LibraryName!: HTMLSpanElement;
  private $step4DocList!: HTMLUListElement;
  private $step4Metadata!: HTMLDivElement;
  private $step4ConfirmCheckbox!: HTMLInputElement;
  private $step4ConfirmLabel!: HTMLSpanElement;
  private $step4Confirm!: HTMLButtonElement;

  private $progressOverlay!: HTMLDivElement;
  private $progressTitle!: HTMLParagraphElement;
  private $progressFill!: HTMLDivElement;
  private $progressPct!: HTMLSpanElement;
  private $progressMessages!: HTMLDivElement;

  public constructor(props: ISubmitDocumentDialogProps) {
    this._props = props;
    this._documents = (props.selectedDocuments || []).slice();
    this._sp = spfi().using(SPFx(props.context));
    this._host = document.createElement('div');
    this._host.className = 'dmsx-submit-dialog-host';

    Object.assign(this._host.style, {
      position: 'fixed',
      inset: '0',
      background: 'rgba(0, 0, 0, 0.4)',
      display: 'flex',
      alignItems: 'flex-start',
      justifyContent: 'center',
      zIndex: '1000001',
      overflowY: 'auto',
      padding: '40px 16px'
    });

    document.body.appendChild(this._host);
  }

  public async show(): Promise<void> {
    this._render();
    await this._loadLibraries();
  }

  private _close(): void {
    if (this._submitting) return;
    if (this._host.parentElement) {
      this._host.parentElement.removeChild(this._host);
    }
  }

  private _shieldNativeSelect($sel: HTMLSelectElement): void {
    const eat = (e: Event): void => {
      e.stopPropagation();
      if (e.stopImmediatePropagation) e.stopImmediatePropagation();
    };
    $sel.addEventListener('pointerdown', eat, true);
    $sel.addEventListener('mousedown', eat, true);
    $sel.addEventListener('click', eat, true);
    $sel.addEventListener('touchstart', eat, true);
    $sel.addEventListener('touchend', eat, true);
  }

  private _renderDocChipsHtml(): string {
    const removeIcon =
      `<svg class="sdoc-chip-remove-icon" width="8" height="8" viewBox="0 0 8 8" aria-hidden="true" focusable="false">` +
      `<path d="M1.2 1.2 L6.8 6.8 M6.8 1.2 L1.2 6.8" stroke="currentColor" stroke-width="1.6" ` +
      `stroke-linecap="round"/></svg>`;

    return this._documents
      .map(
        (d) =>
          `<span class="sdoc-chip" title="${escapeHtml(d.name)}" data-doc-url="${escapeHtml(d.serverRelativeUrl)}">` +
          `${fileTypeIconHtml(d.name)}` +
          `<span class="sdoc-chip-name">${escapeHtml(d.name)}</span>` +
          `<button type="button" class="sdoc-chip-remove" data-doc-url="${escapeHtml(d.serverRelativeUrl)}" ` +
          `aria-label="Remove ${escapeHtml(d.name)}" title="Remove">${removeIcon}</button>` +
          `</span>`
      )
      .join('');
  }

  private _docWord(count: number = this._documents.length): string {
    return count === 1 ? 'document' : 'documents';
  }

  /** Multi-file note only — single-file transfers show no count subtitle. */
  private _updateStep1CountMessage(): void {
    if (!this.$step1Count) return;
    const count = this._documents.length;
    if (count > 1) {
      this.$step1Count.textContent =
        'Selected documents will transfer to a single library with the same metadata and notes.';
      this.$step1Count.classList.add('visible');
    } else {
      this.$step1Count.textContent = '';
      this.$step1Count.classList.remove('visible');
    }
  }

  private _bindDocChipRemoveHandlers(): void {
    this._host.querySelectorAll<HTMLButtonElement>('.sdoc-chip-remove').forEach((btn) => {
      btn.onclick = (e) => {
        e.preventDefault();
        e.stopPropagation();
        if (this._submitting) return;
        const url = btn.getAttribute('data-doc-url') || '';
        this._removeDocument(url);
      };
    });
  }

  private _removeDocument(serverRelativeUrl: string): void {
    if (!serverRelativeUrl || this._submitting) return;
    this._documents = this._documents.filter((d) => d.serverRelativeUrl !== serverRelativeUrl);
    if (this._documents.length === 0) {
      this._close();
      return;
    }
    this._refreshDocSelectionUi();
  }

  private _refreshDocSelectionUi(): void {
    const count = this._documents.length;
    const docWord = this._docWord(count);

    this._host.querySelectorAll<HTMLElement>('.sdoc-chips').forEach((el) => {
      el.innerHTML = this._renderDocChipsHtml();
    });
    this._bindDocChipRemoveHandlers();

    this._updateStep1CountMessage();
    if (this.$step1Submit) {
      this.$step1Submit.disabled = !this._selectedLibrary || count === 0;
    }

    if (this._selectedLibrary) {
      this.$step2Summary.textContent = `Target library: ${this._selectedLibrary.title} (${count} ${docWord} selected)`;
    }

    if (this.$step4?.classList.contains('active')) {
      const docsLabel = this._host.querySelector<HTMLElement>('#sdoc-step4-docs-label');
      if (docsLabel) {
        docsLabel.textContent = `Selected Documents (${count})`;
      }
      this.$step4DocList.innerHTML = this._documents
        .map((d) => `<li>${fileTypeIconHtml(d.name)}<span>${escapeHtml(d.name)}</span></li>`)
        .join('');
      if (this.$step4ConfirmCheckbox && this.$step4Confirm) {
        this.$step4Confirm.disabled = !this.$step4ConfirmCheckbox.checked || this._submitting;
      }
    }
  }

  private _render(): void {
    const count = this._documents.length;
    const docWord = this._docWord(count);

    this._host.innerHTML = `
      <style>
        .sdoc-root {
          width: 720px;
          max-width: 95vw;
          max-height: calc(100vh - 80px);
          display: flex;
          flex-direction: column;
          overflow: hidden;
          margin: 30px auto;
          background: #fff;
          border-radius: 4px;
          box-shadow: 0 14px 44px rgba(0, 0, 0, 0.28);
          color: #222;
          font-family: "Segoe UI", -apple-system, BlinkMacSystemFont, Roboto, sans-serif;
          position: relative;
        }
        .sdoc-modal-header {
          display: flex;
          align-items: center;
          justify-content: space-between;
          padding: 18px 24px;
          background: #f5f5f4;
          border-bottom: 1px solid #e5e7eb;
          flex: 0 0 auto;
        }
        .sdoc-modal-header h2 {
          margin: 0;
          font-size: 20px;
          font-weight: 700;
          color: #1f2937;
          letter-spacing: -0.2px;
        }
        .sdoc-modal-close {
          box-sizing: border-box;
          width: 28px;
          height: 28px;
          min-width: 28px;
          min-height: 28px;
          margin: 0;
          padding: 0;
          display: inline-flex;
          align-items: center;
          justify-content: center;
          flex: 0 0 auto;
          background: transparent;
          border: none;
          color: #4b5563;
          font-size: 20px;
          line-height: 1;
          cursor: pointer;
          border-radius: 4px;
        }
        .sdoc-modal-close:hover,
        .sdoc-modal-close:focus {
          background: #e5e7eb;
          color: #111827;
          outline: none;
        }
        .sdoc-modal-close:focus-visible {
          outline: 2px solid #0047bb;
          outline-offset: 1px;
        }
        .sdoc-modal-body {
          padding: 20px 24px 0;
          overflow-x: hidden;
          overflow-y: auto;
          flex: 1 1 auto;
          min-height: 0;
          background: #fff;
          -webkit-overflow-scrolling: touch;
        }
        .sdoc-root h3 {
          margin: 0 0 8px;
          font-size: 21px;
          font-weight: 700;
          color: #0047bb;
          letter-spacing: -0.3px;
        }
        .sdoc-subtitle {
          margin: 0 0 18px;
          font-size: 13px;
          color: #555;
        }
        .sdoc-stepper {
          display: flex;
          align-items: stretch;
          margin-bottom: 22px;
          font-size: 13px;
          border-radius: 10px;
          overflow: hidden;
          filter: drop-shadow(0 1px 2px rgba(15, 23, 42, 0.06));
        }
        .sdoc-step-pill {
          flex: 1;
          display: flex;
          align-items: center;
          justify-content: center;
          gap: 8px;
          padding: 10px 16px 10px 24px;
          background: #f8fafc;
          color: #64748b;
          font-weight: 600;
          position: relative;
          margin-left: -10px;
          clip-path: polygon(0 0, calc(100% - 12px) 0, 100% 50%, calc(100% - 12px) 100%, 0 100%, 12px 50%);
          transition: background 0.2s ease, color 0.2s ease;
        }
        .sdoc-step-pill:first-child {
          margin-left: 0;
          padding-left: 14px;
          clip-path: polygon(0 0, calc(100% - 12px) 0, 100% 50%, calc(100% - 12px) 100%, 0 100%);
        }
        .sdoc-step-pill:last-child {
          padding-right: 14px;
          clip-path: polygon(0 0, 100% 0, 100% 100%, 0 100%, 12px 50%);
        }
        .sdoc-step-badge {
          width: 22px;
          height: 22px;
          border-radius: 50%;
          display: inline-flex;
          align-items: center;
          justify-content: center;
          font-size: 12px;
          font-weight: 700;
          background: #94a3b8;
          color: #fff;
          flex-shrink: 0;
        }
        .sdoc-step-pill.active {
          background: #e8f1ff;
          color: #0047bb;
        }
        .sdoc-step-pill.active .sdoc-step-badge {
          background: #0047bb;
          color: #fff;
        }
        .sdoc-step-pill.done {
          background: #ecfdf5;
          color: #15803d;
        }
        .sdoc-step-pill.done .sdoc-step-badge {
          background: #16a34a;
          color: #fff;
        }
        .sdoc-chips {
          display: flex;
          flex-wrap: wrap;
          gap: 6px;
          margin-bottom: 18px;
          max-height: 110px;
          overflow-y: auto;
          padding: 10px;
          background: #f8fafc;
          border: 1px solid #e2e8f0;
          border-radius: 8px;
        }
        .sdoc-chip {
          display: inline-flex;
          align-items: center;
          gap: 8px;
          padding: 5px 8px 5px 8px;
          background: #e8f0ff;
          border: 1px solid #bfdbfe;
          border-radius: 6px;
          font-size: 12px;
          font-weight: 500;
          color: #0047bb;
          max-width: 280px;
          overflow: hidden;
          white-space: nowrap;
        }
        .sdoc-chip-name {
          overflow: hidden;
          text-overflow: ellipsis;
          white-space: nowrap;
          min-width: 0;
        }
        .sdoc-chip-remove {
          flex: 0 0 auto;
          box-sizing: border-box;
          width: 18px;
          height: 18px;
          margin: 0;
          padding: 0;
          border: 1px solid #c5c9d1;
          border-radius: 50%;
          background: #e8eaed;
          color: #5f6368;
          cursor: pointer;
          display: inline-flex;
          align-items: center;
          justify-content: center;
          align-self: center;
          transition: background 0.12s ease, border-color 0.12s ease, color 0.12s ease;
        }
        .sdoc-chip-remove-icon {
          display: block;
          pointer-events: none;
        }
        .sdoc-chip-remove:hover {
          background: #fde8e8;
          border-color: #f5b5b5;
          color: #e53935;
        }
        .sdoc-chip-remove:focus-visible {
          outline: 2px solid #0047bb;
          outline-offset: 1px;
        }
        .sdoc-file-icon {
          width: 16px;
          height: 16px;
          flex: 0 0 auto;
          object-fit: contain;
          display: block;
        }
        .sdoc-root label {
          display: block;
          margin-bottom: 6px;
          font-size: 13px;
          font-weight: 600;
          color: #1a1a1a;
        }
        .sdoc-root select,
        .sdoc-root input[type="text"],
        .sdoc-root textarea {
          width: 100%;
          padding: 0.75rem 0.875rem;
          border: 1.5px solid #d0d0d0;
          border-radius: 6px;
          font-size: 14px;
          font-family: inherit;
          box-sizing: border-box;
          background: #fff;
          color: #1a1a1a;
          transition: border-color 0.2s ease, box-shadow 0.2s ease;
        }
        .sdoc-root select {
          cursor: pointer;
          appearance: none;
          background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='8' viewBox='0 0 12 8'%3E%3Cpath fill='%230047bb' d='M1 1l5 5 5-5'/%3E%3C/svg%3E");
          background-repeat: no-repeat;
          background-position: right 0.875rem center;
          padding-right: 2.5rem;
        }
        .sdoc-root select:focus,
        .sdoc-root input[type="text"]:focus,
        .sdoc-root textarea:focus {
          outline: none;
          border-color: #0047bb;
          box-shadow: 0 0 0 3px rgba(0, 71, 187, 0.1);
        }
        .sdoc-root select:disabled {
          opacity: 0.65;
          cursor: not-allowed;
          background-color: #f5f5f5;
        }
        .sdoc-root textarea {
          resize: vertical;
          min-height: 90px;
        }
        #sdoc-step1-count {
          display: none;
          margin: 0 0 14px;
          padding: 12px 14px;
          border-radius: 8px;
          border: 1.5px solid #f59e0b;
          background: linear-gradient(135deg, #fffbeb 0%, #fef3c7 100%);
          color: #92400e;
          font-size: 13px;
          font-weight: 600;
          line-height: 1.45;
          box-shadow: 0 1px 4px rgba(245, 158, 11, 0.18);
        }
        #sdoc-step1-count.visible {
          display: block;
        }
        .sdoc-action-grid {
          display: grid;
          grid-template-columns: 1fr 1fr;
          gap: 14px;
          margin: 18px 0 8px;
        }
        .sdoc-action-card {
          border: 2px solid #d1d5db;
          border-radius: 10px;
          padding: 18px;
          cursor: pointer;
          transition: all 0.2s ease;
          background: #fff;
        }
        .sdoc-action-card:hover {
          border-color: #0047bb;
          background: #f8fbff;
        }
        .sdoc-action-card.selected {
          border-color: #0047bb;
          background: #eef4ff;
          box-shadow: 0 0 0 3px rgba(0, 71, 187, 0.12);
        }
        .sdoc-action-card-header {
          display: flex;
          align-items: center;
          gap: 10px;
          margin-bottom: 8px;
        }
        .sdoc-action-card-header input[type="radio"] {
          width: 17px;
          height: 17px;
          accent-color: #0047bb;
          cursor: pointer;
        }
        .sdoc-action-card-title {
          font-size: 15px;
          font-weight: 700;
          color: #111827;
        }
        .sdoc-action-card-desc {
          font-size: 13px;
          color: #4b5563;
          line-height: 1.45;
          margin: 0;
        }
        .sdoc-form-grid {
          display: grid;
          grid-template-columns: 1fr 1fr;
          gap: 14px;
          margin-bottom: 16px;
        }
        .sdoc-form-group {
          display: flex;
          flex-direction: column;
        }
        .sdoc-form-section {
          margin-bottom: 16px;
        }
        .sdoc-label-row {
          display: flex;
          align-items: center;
          gap: 4px;
        }
        .sdoc-req {
          color: #d93025;
          font-weight: 700;
        }
        .sdoc-summary-card {
          display: flex;
          align-items: center;
          gap: 32px;
          flex-wrap: wrap;
          padding: 16px 18px;
          background: #f8fbff;
          border: 1.5px solid #bfdbfe;
          border-radius: 8px;
          margin-bottom: 16px;
        }
        .sdoc-summary-row {
          display: flex;
          align-items: center;
          gap: 10px;
          margin-bottom: 0;
          font-size: 14px;
        }
        .sdoc-badge {
          display: inline-block;
          padding: 3px 10px;
          border-radius: 999px;
          font-size: 12px;
          font-weight: 700;
          background: #0047bb;
          color: #fff;
        }
        .sdoc-meta-card {
          margin: 0 0 16px;
          padding: 16px 18px 8px;
          background: #fff;
          border: 1px solid #e8ecf1;
          border-radius: 14px;
          box-shadow: 0 8px 24px rgba(15, 23, 42, 0.06);
        }
        .sdoc-meta-card-header {
          display: flex;
          align-items: center;
          gap: 12px;
          margin: 0 0 8px;
          padding: 0 2px 12px;
          border-bottom: 1px solid #f1f5f9;
        }
        .sdoc-meta-card-header-icon {
          width: 40px;
          height: 40px;
          border-radius: 10px;
          background: #2563eb;
          color: #fff;
          display: inline-flex;
          align-items: center;
          justify-content: center;
          flex-shrink: 0;
        }
        .sdoc-meta-card-header-icon svg {
          width: 20px;
          height: 20px;
          display: block;
        }
        .sdoc-meta-card-header-text {
          flex: 1 1 auto;
          min-width: 0;
        }
        .sdoc-meta-card-title {
          margin: 0;
          font-size: 16px;
          font-weight: 700;
          color: #0f172a;
          line-height: 1.25;
        }
        .sdoc-meta-card-subtitle {
          margin: 2px 0 0;
          font-size: 12px;
          color: #94a3b8;
          line-height: 1.3;
        }
        .sdoc-meta-field-count {
          display: inline-flex;
          align-items: center;
          padding: 4px 10px;
          border-radius: 999px;
          background: #f1f5f9;
          color: #64748b;
          font-size: 12px;
          font-weight: 600;
          white-space: nowrap;
          flex-shrink: 0;
        }
        .sdoc-meta-list {
          list-style: none;
          margin: 0;
          padding: 0;
        }
        .sdoc-meta-row {
          display: flex;
          align-items: center;
          gap: 12px;
          padding: 12px 6px;
          border-bottom: 1px solid #f1f5f9;
          border-radius: 8px;
        }
        .sdoc-meta-row:last-child {
          border-bottom: none;
        }
        .sdoc-meta-row:hover {
          background: #f8fafc;
        }
        .sdoc-meta-row-icon {
          width: 34px;
          height: 34px;
          border-radius: 9px;
          background: #eef2ff;
          color: #6366f1;
          display: inline-flex;
          align-items: center;
          justify-content: center;
          flex-shrink: 0;
        }
        .sdoc-meta-row-icon svg {
          width: 16px;
          height: 16px;
          display: block;
        }
        .sdoc-meta-row-label {
          flex: 1 1 auto;
          min-width: 0;
          font-size: 13px;
          font-weight: 500;
          color: #64748b;
        }
        .sdoc-meta-row-value {
          flex: 0 1 auto;
          max-width: 55%;
          text-align: right;
          font-size: 13px;
          font-weight: 700;
          color: #0f172a;
          word-break: break-word;
        }
        .sdoc-meta-row-value.empty {
          color: #94a3b8;
          font-weight: 500;
          font-style: italic;
        }
        .sdoc-meta-pill {
          display: inline-flex;
          align-items: center;
          gap: 6px;
          padding: 4px 10px;
          border-radius: 999px;
          font-size: 12px;
          font-weight: 700;
          line-height: 1.2;
          max-width: 100%;
        }
        .sdoc-meta-pill-service {
          background: #ede9fe;
          color: #5b21b6;
        }
        .sdoc-meta-pill-visibility {
          background: #fef3c7;
          color: #92400e;
        }
        .sdoc-meta-pill-visibility .sdoc-meta-pill-dot {
          width: 7px;
          height: 7px;
          border-radius: 50%;
          background: #f59e0b;
          flex-shrink: 0;
        }
        .sdoc-meta-pill-source {
          background: #f1f5f9;
          color: #334155;
        }
        .sdoc-confirm-box {
          margin: 0 0 16px;
          padding: 14px 16px;
          background: #f0f6ff;
          border: 1.5px solid #93c5fd;
          border-radius: 8px;
        }
        .sdoc-checkbox-row {
          display: flex !important;
          align-items: flex-start;
          gap: 10px;
          cursor: pointer;
          margin: 0 !important;
          font-weight: 500;
          font-size: 14px;
          line-height: 1.45;
          color: #1e3a8a;
        }
        .sdoc-checkbox-row input[type="checkbox"] {
          width: 18px;
          height: 18px;
          margin: 2px 0 0;
          cursor: pointer;
          accent-color: #0047bb;
          flex-shrink: 0;
        }
        .sdoc-hl {
          font-weight: 700;
          background: #fef08a;
          color: inherit;
          padding: 1px 5px;
          border-radius: 3px;
          box-decoration-break: clone;
          -webkit-box-decoration-break: clone;
        }
        .sdoc-doc-list {
          list-style: none;
          margin: 0 0 18px;
          padding: 0;
          max-height: 210px;
          overflow-y: auto;
          border: 1px solid #e5e7eb;
          border-radius: 8px;
        }
        @media (max-width: 600px) {
          .sdoc-meta-row-value { max-width: 48%; }
          .sdoc-meta-card-subtitle { display: none; }
        }
        .sdoc-doc-list li {
          padding: 10px 14px;
          border-bottom: 1px solid #f3f4f6;
          font-size: 13px;
          color: #1f2937;
          display: flex;
          align-items: center;
          gap: 8px;
        }
        .sdoc-doc-list li:last-child {
          border-bottom: none;
        }
        .sdoc-buttons {
          display: flex;
          justify-content: flex-end;
          align-items: center;
          gap: 8px;
          margin: 22px -24px 0;
          padding: 10px 24px;
          background: #f5f5f4;
          border-top: 1px solid #e5e7eb;
          position: sticky;
          bottom: 0;
          z-index: 2;
          flex: 0 0 auto;
        }
        .sdoc-btn {
          padding: 5px 14px;
          height: 30px;
          min-height: 30px;
          box-sizing: border-box;
          border-radius: 3px;
          font-size: 12px;
          font-weight: 600;
          line-height: 1;
          cursor: pointer;
          border: none;
          transition: all 0.2s ease;
        }
        .sdoc-btn-primary {
          background: #0f4c9c;
          color: #fff;
        }
        .sdoc-btn-primary:hover:not(:disabled) {
          background: #0a3a7a;
        }
        .sdoc-btn-primary:disabled {
          opacity: 0.5;
          cursor: not-allowed;
        }
        .sdoc-btn-secondary {
          background: #ffffff;
          color: #242424;
          border: 1px solid #8a8886;
        }
        .sdoc-btn-secondary:hover:not(:disabled) {
          background: #f3f2f1;
          border-color: #605e5c;
        }
        .sdoc-error {
          display: none;
          margin-top: 14px;
          padding: 12px 14px;
          border-radius: 6px;
          border: 1.5px solid #fca5a5;
          background: #fef2f2;
          color: #991b1b;
          font-size: 13px;
          font-weight: 500;
        }
        .sdoc-error.visible {
          display: block;
        }
        .sdoc-warning {
          display: none;
          margin-bottom: 16px;
          padding: 12px 14px;
          border-radius: 6px;
          border: 1.5px solid #f59e0b;
          background: #fffbeb;
          color: #92400e;
          font-size: 13px;
          font-weight: 500;
          line-height: 1.45;
        }
        .sdoc-warning.visible {
          display: block;
        }
        .sdoc-step-panel {
          display: none;
        }
        .sdoc-step-panel.active {
          display: block;
        }
        .sdoc-progress-overlay {
          position: fixed;
          inset: 0;
          background: rgba(0, 0, 0, 0.6);
          display: none;
          align-items: center;
          justify-content: center;
          z-index: 10002;
          backdrop-filter: blur(2px);
        }
        .sdoc-progress-overlay.active {
          display: flex;
        }
        .sdoc-progress-card {
          background: #fff;
          border-radius: 12px;
          padding: 36px;
          width: 90%;
          max-width: 500px;
          box-shadow: 0 20px 60px rgba(0, 0, 0, 0.3);
          text-align: center;
        }
        .sdoc-spinner {
          width: 44px;
          height: 44px;
          border: 3px solid #e5e7eb;
          border-top-color: #0047bb;
          border-radius: 50%;
          animation: sdoc-spin 0.8s linear infinite;
          margin: 0 auto 14px;
        }
        @keyframes sdoc-spin { to { transform: rotate(360deg); } }
        .sdoc-progress-bar {
          height: 10px;
          background: #e5e7eb;
          border-radius: 5px;
          overflow: hidden;
          margin: 14px 0 10px;
        }
        .sdoc-progress-fill {
          height: 100%;
          width: 0%;
          background: linear-gradient(90deg, #0047bb, #0056d2);
          transition: width 0.25s ease;
        }
        .sdoc-progress-pct {
          font-size: 14px;
          font-weight: 700;
          color: #0047bb;
          margin-bottom: 14px;
        }
        .sdoc-progress-messages {
          display: none;
          max-height: 200px;
          overflow-y: auto;
          text-align: left;
          font-size: 12px;
          color: #444;
          background: #f9fafb;
          border: 1px solid #e5e7eb;
          border-radius: 8px;
          padding: 12px;
          line-height: 1.6;
        }
        .sdoc-progress-messages.has-content {
          display: block;
        }
        .sdoc-progress-messages > div {
          margin-bottom: 6px;
        }
        .sdoc-progress-messages > div:last-child {
          margin-bottom: 0;
        }
        .sdoc-progress-messages .sdoc-log-success {
          color: #166534;
        }
        .sdoc-progress-messages .sdoc-log-success > strong:first-child {
          font-weight: 700;
        }
        .sdoc-progress-messages .sdoc-log-error {
          color: #991b1b;
        }
        .sdoc-progress-messages .sdoc-log-warn {
          color: #92400e;
        }
        .sdoc-progress-title .sdoc-hl {
          font-size: 0.95em;
        }
        @media (max-width: 600px) {
          .sdoc-action-grid, .sdoc-form-grid { grid-template-columns: 1fr; }
        }
      </style>

      <div class="sdoc-root">
        <div class="sdoc-modal-header">
          <h2>Transfer Documents</h2>
          <button type="button" id="sdoc-header-close" class="sdoc-modal-close" aria-label="Close">×</button>
        </div>
        <div class="sdoc-modal-body">
          <div class="sdoc-stepper">
          <div class="sdoc-step-pill active" data-pill="1"><span class="sdoc-step-badge">1</span><span>Select Library</span></div>
          <div class="sdoc-step-pill" data-pill="2"><span class="sdoc-step-badge">2</span><span>Move / Copy</span></div>
          <div class="sdoc-step-pill" data-pill="3"><span class="sdoc-step-badge">3</span><span>Metadata</span></div>
          <div class="sdoc-step-pill" data-pill="4"><span class="sdoc-step-badge">4</span><span>Confirm</span></div>
        </div>

        <!-- STEP 1: Select Destination Library -->
        <div id="sdoc-step-1" class="sdoc-step-panel active">
          <h3>Transfer Documents</h3>
          <p id="sdoc-step1-count" class="sdoc-subtitle${count > 1 ? ' visible' : ''}">${
            count > 1
              ? 'Selected documents will transfer to a single library with the same metadata and notes.'
              : ''
          }</p>
          <div class="sdoc-chips">${this._renderDocChipsHtml()}</div>

          <div class="sdoc-form-section">
            <div class="sdoc-label-row">
              <label for="sdoc-library-select">Select Destination Library</label>
              <span class="sdoc-req">*</span>
            </div>
            <select id="sdoc-library-select">
              <option value="">Loading libraries...</option>
            </select>
          </div>

          <div id="sdoc-step1-error" class="sdoc-error"></div>

          <div class="sdoc-buttons">
            <button type="button" id="sdoc-step1-cancel" class="sdoc-btn sdoc-btn-secondary">Cancel</button>
            <button type="button" id="sdoc-step1-submit" class="sdoc-btn sdoc-btn-primary" disabled>Submit</button>
          </div>
        </div>

        <!-- STEP 2: Choose Move or Copy -->
        <div id="sdoc-step-2" class="sdoc-step-panel">
          <h3>Choose Action</h3>
          <div id="sdoc-step2-summary" class="sdoc-subtitle"></div>

          <div class="sdoc-action-grid">
            <div id="sdoc-card-move" class="sdoc-action-card" role="button" tabindex="0">
              <div class="sdoc-action-card-header">
                <input type="radio" name="sdoc-action" id="sdoc-radio-move" value="move" />
                <span class="sdoc-action-card-title">Move Documents</span>
              </div>
              <p class="sdoc-action-card-desc">
                Moves the selected ${docWord} to the target library and removes them from the current library.
              </p>
            </div>
            <div id="sdoc-card-copy" class="sdoc-action-card" role="button" tabindex="0">
              <div class="sdoc-action-card-header">
                <input type="radio" name="sdoc-action" id="sdoc-radio-copy" value="copy" />
                <span class="sdoc-action-card-title">Copy Documents</span>
              </div>
              <p class="sdoc-action-card-desc">
                Copies the selected ${docWord} to the target library while keeping the originals in the current library.
              </p>
            </div>
          </div>

          <div class="sdoc-buttons">
            <button type="button" id="sdoc-step2-back" class="sdoc-btn sdoc-btn-secondary">Back</button>
            <button type="button" id="sdoc-step2-cancel" class="sdoc-btn sdoc-btn-secondary">Cancel</button>
            <button type="button" id="sdoc-step2-next" class="sdoc-btn sdoc-btn-primary" disabled>Continue</button>
          </div>
        </div>

        <!-- STEP 3: Metadata Selection (same form as Document Upload) -->
        <div id="sdoc-step-3" class="sdoc-step-panel">
          <h3 id="sdoc-step3-title">Upload Document Metadata</h3>
          <div id="sdoc-step3-subtitle" class="sdoc-subtitle"></div>
          <div class="sdoc-chips">${this._renderDocChipsHtml()}</div>
          <div id="sdoc-step3-warning" class="sdoc-warning"></div>

          <div class="sdoc-form-grid">
            <div class="sdoc-form-group">
              <div class="sdoc-label-row">
                <label>Document Type</label><span class="sdoc-req">*</span>
              </div>
              ${selectHtml('sdoc-DocumentType', [], 'Select Document Type')}
            </div>
            <div class="sdoc-form-group">
              <label>Service</label>
              ${selectHtml('sdoc-Service', [], 'Select Service', true, true)}
            </div>
            <div class="sdoc-form-group">
              <label>Month</label>
              ${selectHtml('sdoc-Month', [], 'Select Month')}
            </div>
            <div class="sdoc-form-group">
              <div class="sdoc-label-row">
                <label>Year</label><span class="sdoc-req">*</span>
              </div>
              ${selectHtml('sdoc-Year', [], 'Select Year')}
            </div>
            <div class="sdoc-form-group">
              <div class="sdoc-label-row">
                <label>Document Visibility</label><span class="sdoc-req">*</span>
              </div>
              ${selectHtml('sdoc-DocumentVisibility', [], 'Select Document Visibility')}
            </div>
            <div class="sdoc-form-group" style="display:none;">
              <label>Regulatory Flags</label>
              ${selectHtml('sdoc-RegulatoryFlags', [], 'Select Regulatory Flags', false, true)}
            </div>
            <div class="sdoc-form-group" style="display:none;">
              <label>Document Status</label>
              ${selectHtml('sdoc-DocumentStatus', [], 'Select Document Status', false, true)}
            </div>
            <div class="sdoc-form-group">
              <label>Document Source</label>
              ${selectHtml('sdoc-DocumentSource', [], 'Select Document Source')}
            </div>
          </div>

          <div class="sdoc-form-section">
            <label for="sdoc-Project">Project</label>
            <input id="sdoc-Project" type="text" placeholder="Enter project name" />
          </div>
          <div class="sdoc-form-section">
            <label for="sdoc-Notes">Notes</label>
            <textarea id="sdoc-Notes" placeholder="Add any additional notes (optional)"></textarea>
          </div>

          <div id="sdoc-step3-error" class="sdoc-error"></div>

          <div class="sdoc-buttons">
            <button type="button" id="sdoc-step3-back" class="sdoc-btn sdoc-btn-secondary">Back</button>
            <button type="button" id="sdoc-step3-cancel" class="sdoc-btn sdoc-btn-secondary">Cancel</button>
            <button type="button" id="sdoc-step3-submit" class="sdoc-btn sdoc-btn-primary">Move Documents</button>
          </div>
        </div>

        <!-- STEP 4: Final Confirmation -->
        <div id="sdoc-step-4" class="sdoc-step-panel">
          <h3 id="sdoc-step4-heading">Confirm Submission</h3>
          <p class="sdoc-subtitle">Please review the target library, metadata, and selected ${docWord} before confirming.</p>

          <div class="sdoc-summary-card">
            <div class="sdoc-summary-row">
              <strong>Action:</strong>
              <span id="sdoc-step4-action" class="sdoc-badge"></span>
            </div>
            <div class="sdoc-summary-row">
              <strong>Target Library:</strong>
              <span id="sdoc-step4-library" style="font-weight:700;color:#0047bb;"></span>
            </div>
          </div>

          <div class="sdoc-meta-card">
            <div id="sdoc-step4-metadata"></div>
          </div>

          <label id="sdoc-step4-docs-label">Selected Documents (${count})</label>
          <ul id="sdoc-step4-doc-list" class="sdoc-doc-list"></ul>

          <div class="sdoc-confirm-box">
            <label class="sdoc-checkbox-row" for="sdoc-step4-confirm-checkbox">
              <input id="sdoc-step4-confirm-checkbox" type="checkbox" />
              <span id="sdoc-step4-confirm-label">I confirm that I want to transfer the selected documents with the metadata shown above.</span>
            </label>
          </div>

          <div class="sdoc-buttons">
            <button type="button" id="sdoc-step4-back" class="sdoc-btn sdoc-btn-secondary">Back</button>
            <button type="button" id="sdoc-step4-cancel" class="sdoc-btn sdoc-btn-secondary">Cancel</button>
            <button type="button" id="sdoc-step4-confirm" class="sdoc-btn sdoc-btn-primary" disabled>Confirm</button>
          </div>
        </div>
        </div>
      </div>

      <!-- Progress Overlay -->
      <div id="sdoc-progress-overlay" class="sdoc-progress-overlay">
        <div class="sdoc-progress-card">
          <div class="sdoc-spinner"></div>
          <p id="sdoc-progress-title" class="sdoc-progress-title" style="margin:0;font-size:18px;font-weight:700;color:#0047bb;">Processing documents</p>
          <div class="sdoc-progress-bar">
            <div id="sdoc-progress-fill" class="sdoc-progress-fill"></div>
          </div>
          <div id="sdoc-progress-pct" class="sdoc-progress-pct">0%</div>
          <div id="sdoc-progress-messages" class="sdoc-progress-messages"></div>
        </div>
      </div>
    `;

    const q = <T extends HTMLElement>(sel: string): T => this._host.querySelector(sel) as T;

    this.$step1 = q<HTMLDivElement>('#sdoc-step-1');
    this.$step2 = q<HTMLDivElement>('#sdoc-step-2');
    this.$step3 = q<HTMLDivElement>('#sdoc-step-3');
    this.$step4 = q<HTMLDivElement>('#sdoc-step-4');

    this.$librarySelect = q<HTMLSelectElement>('#sdoc-library-select');
    this.$step1Count = q<HTMLParagraphElement>('#sdoc-step1-count');
    this.$step1Submit = q<HTMLButtonElement>('#sdoc-step1-submit');
    this.$step1Error = q<HTMLDivElement>('#sdoc-step1-error');

    this.$step2Summary = q<HTMLDivElement>('#sdoc-step2-summary');
    this.$actionMoveCard = q<HTMLDivElement>('#sdoc-card-move');
    this.$actionCopyCard = q<HTMLDivElement>('#sdoc-card-copy');
    this.$actionMoveRadio = q<HTMLInputElement>('#sdoc-radio-move');
    this.$actionCopyRadio = q<HTMLInputElement>('#sdoc-radio-copy');
    this.$step2Next = q<HTMLButtonElement>('#sdoc-step2-next');

    this.$step3Title = q<HTMLHeadingElement>('#sdoc-step3-title');
    this.$step3Subtitle = q<HTMLDivElement>('#sdoc-step3-subtitle');
    this.$DocumentType = q<HTMLSelectElement>('#sdoc-DocumentType');
    this.$Service = q<HTMLSelectElement>('#sdoc-Service');
    this.$Month = q<HTMLSelectElement>('#sdoc-Month');
    this.$Year = q<HTMLSelectElement>('#sdoc-Year');
    this.$DocumentVisibility = q<HTMLSelectElement>('#sdoc-DocumentVisibility');
    this.$RegulatoryFlags = q<HTMLSelectElement>('#sdoc-RegulatoryFlags');
    this.$DocumentStatus = q<HTMLSelectElement>('#sdoc-DocumentStatus');
    this.$DocumentSource = q<HTMLSelectElement>('#sdoc-DocumentSource');
    this.$project = q<HTMLInputElement>('#sdoc-Project');
    this.$notes = q<HTMLTextAreaElement>('#sdoc-Notes');
    this.$step3Submit = q<HTMLButtonElement>('#sdoc-step3-submit');
    this.$step3Warning = q<HTMLDivElement>('#sdoc-step3-warning');
    this.$step3Error = q<HTMLDivElement>('#sdoc-step3-error');

    this.$step4Heading = q<HTMLHeadingElement>('#sdoc-step4-heading');
    this.$step4ActionBadge = q<HTMLSpanElement>('#sdoc-step4-action');
    this.$step4LibraryName = q<HTMLSpanElement>('#sdoc-step4-library');
    this.$step4DocList = q<HTMLUListElement>('#sdoc-step4-doc-list');
    this.$step4Metadata = q<HTMLDivElement>('#sdoc-step4-metadata');
    this.$step4ConfirmCheckbox = q<HTMLInputElement>('#sdoc-step4-confirm-checkbox');
    this.$step4ConfirmLabel = q<HTMLSpanElement>('#sdoc-step4-confirm-label');
    this.$step4Confirm = q<HTMLButtonElement>('#sdoc-step4-confirm');

    this.$progressOverlay = q<HTMLDivElement>('#sdoc-progress-overlay');
    this.$progressTitle = q<HTMLParagraphElement>('#sdoc-progress-title');
    this.$progressFill = q<HTMLDivElement>('#sdoc-progress-fill');
    this.$progressPct = q<HTMLSpanElement>('#sdoc-progress-pct');
    this.$progressMessages = q<HTMLDivElement>('#sdoc-progress-messages');

    [
      this.$librarySelect,
      this.$DocumentType,
      this.$Service,
      this.$Month,
      this.$Year,
      this.$DocumentVisibility,
      this.$RegulatoryFlags,
      this.$DocumentStatus,
      this.$DocumentSource
    ].forEach((el) => this._shieldNativeSelect(el));

    this.$librarySelect.addEventListener('change', () => {
      const selectedId = this.$librarySelect.value;
      this._selectedLibrary = this._libraries.find((l) => l.id === selectedId);
      this.$step1Submit.disabled = !this._selectedLibrary || this._documents.length === 0;
    });

    this._bindDocChipRemoveHandlers();

    q<HTMLButtonElement>('#sdoc-header-close')?.addEventListener('click', () => this._close());
    q<HTMLButtonElement>('#sdoc-step1-cancel').addEventListener('click', () => this._close());
    this.$step1Submit.addEventListener('click', () => {
      if (!this._selectedLibrary || this._documents.length === 0) return;
      const liveCount = this._documents.length;
      const liveDocWord = this._docWord(liveCount);
      this.$step2Summary.textContent = `Target library: ${this._selectedLibrary.title} (${liveCount} ${liveDocWord} selected)`;
      this._goToStep(2);
    });

    const chooseAction = (action: TransferAction): void => {
      this._action = action;
      this.$actionMoveRadio.checked = action === 'move';
      this.$actionCopyRadio.checked = action === 'copy';
      this.$actionMoveCard.classList.toggle('selected', action === 'move');
      this.$actionCopyCard.classList.toggle('selected', action === 'copy');
      this.$step2Next.disabled = false;
    };

    this.$actionMoveCard.addEventListener('click', () => chooseAction('move'));
    this.$actionCopyCard.addEventListener('click', () => chooseAction('copy'));
    this.$actionMoveRadio.addEventListener('change', () => chooseAction('move'));
    this.$actionCopyRadio.addEventListener('change', () => chooseAction('copy'));

    q<HTMLButtonElement>('#sdoc-step2-back').addEventListener('click', () => this._goToStep(1));
    q<HTMLButtonElement>('#sdoc-step2-cancel').addEventListener('click', () => this._close());
    this.$step2Next.addEventListener('click', () => {
      if (!this._action || !this._selectedLibrary) return;
      this._populateMetadataForm();
      this._goToStep(3);
    });

    q<HTMLButtonElement>('#sdoc-step3-back').addEventListener('click', () => this._goToStep(2));
    q<HTMLButtonElement>('#sdoc-step3-cancel').addEventListener('click', () => this._close());
    this.$step3Submit.addEventListener('click', () => this._handleMetadataNext());

    q<HTMLButtonElement>('#sdoc-step4-back').addEventListener('click', () => this._goToStep(3));
    q<HTMLButtonElement>('#sdoc-step4-cancel').addEventListener('click', () => this._close());
    this.$step4ConfirmCheckbox.addEventListener('change', () => {
      this.$step4Confirm.disabled = !this.$step4ConfirmCheckbox.checked || this._submitting;
    });
    this.$step4Confirm.addEventListener('click', () => {
      if (!this.$step4ConfirmCheckbox.checked || this._submitting) return;
      this._executeTransfer().catch(console.error);
    });
  }

  private _goToStep(step: WizardStep): void {
    const panels: Record<WizardStep, HTMLDivElement> = {
      1: this.$step1,
      2: this.$step2,
      3: this.$step3,
      4: this.$step4
    };
    ([1, 2, 3, 4] as WizardStep[]).forEach((s) => {
      panels[s].classList.toggle('active', s === step);
      const pill = this._host.querySelector<HTMLElement>(`[data-pill="${s}"]`);
      if (pill) {
        pill.classList.toggle('active', s === step);
        pill.classList.toggle('done', s < step);
        const badge = pill.querySelector<HTMLElement>('.sdoc-step-badge');
        if (badge) {
          badge.textContent = s < step ? '✓' : String(s);
        }
      }
    });
  }

  private async _loadLibraries(): Promise<void> {
    try {
      const lists = (await this._sp.web.lists
        .filter('BaseTemplate eq 101 and Hidden eq false')
        .select('Id', 'Title', 'RootFolder/ServerRelativeUrl')
        .expand('RootFolder')()) as IListQueryResult[];

      const currentUrl = this._props.currentLibraryRelativeUrl.replace(/\/+$/, '').toLowerCase();
      const currentTitle = this._props.currentLibraryTitle.trim().toLowerCase();

      this._libraries = lists
        .map((l) => ({
          id: l.Id,
          title: l.Title,
          serverRelativeUrl: (l.RootFolder?.ServerRelativeUrl ?? '').replace(/\/+$/, '')
        }))
        .filter((l) => {
          if (!l.serverRelativeUrl) return false;
          const t = l.title.trim().toLowerCase();
          if (SYSTEM_LIBRARY_TITLES.has(t)) return false;
          if (!ALLOWED_DESTINATION_LIBRARIES.has(t)) return false;
          if (l.serverRelativeUrl.toLowerCase() === currentUrl) return false;
          if (t === currentTitle) return false;
          return true;
        })
        .sort((a, b) => a.title.localeCompare(b.title));

      if (this._libraries.length === 0) {
        this.$librarySelect.innerHTML = '<option value="">No target libraries found on this site</option>';
        this._showStepError(this.$step1Error, 'No other document libraries were found on this site.');
        return;
      }

      this.$librarySelect.innerHTML = [
        '<option value="">-- Select a library --</option>',
        ...this._libraries.map(
          (l) => `<option value="${escapeHtml(l.id)}">${escapeHtml(l.title)}</option>`
        )
      ].join('');
    } catch (e) {
      console.error('[Document Upload] Failed to load site libraries', e);
      this.$librarySelect.innerHTML = '<option value="">Could not load libraries</option>';
      this._showStepError(this.$step1Error, 'Could not load document libraries from this site.');
    }
  }

  private _populateMetadataForm(): void {
    const targetTitle = this._selectedLibrary?.title ?? '';
    const isMove = this._action === 'move';
    const actionLabel = isMove ? 'Move Documents' : 'Copy Documents';

    this.$step3Title.textContent = 'Document Metadata';
    this.$step3Subtitle.innerHTML = `${escapeHtml(actionLabel)} to ${highlightHtml(targetTitle)}`;
    this.$step3Submit.textContent = actionLabel;

    const PLACEHOLDER: Record<TermSetFieldName, string> = {
      DocumentType: 'Select Document Type',
      Service: 'Select Service',
      Month: 'Select Month',
      Year: 'Select Year',
      DocumentVisibility: 'Select Document Visibility',
      RegulatoryFlags: 'Select Regulatory Flags',
      DocumentStatus: 'Select Document Status',
      DocumentSource: 'Select Document Source'
    };
    const DEFAULTS: Partial<Record<TermSetFieldName, string>> = {
      DocumentVisibility: 'Internal',
      DocumentSource: 'Uploaded (to the DMS)'
    };

    const filterDocumentTypes = (list: MmdOption[]): MmdOption[] => {
      if (!targetTitle) return list;
      const filtered = list.filter((dt) => dt.label.toLowerCase().startsWith(`${targetTitle.toLowerCase()} :`));
      return filtered.length > 0 ? filtered : list;
    };

    const fill = (fieldName: TermSetFieldName, $sel: HTMLSelectElement): void => {
      let list = OPTIONS[fieldName];
      if (fieldName === 'Month') list = sortByMonthNumber(list);
      if (fieldName === 'DocumentType') {
        setSelectOptions($sel, filterDocumentTypes(list), PLACEHOLDER[fieldName]);
        return;
      }
      setSelectOptions($sel, list, PLACEHOLDER[fieldName], DEFAULTS[fieldName]);
    };

    fill('DocumentType', this.$DocumentType);
    fill('Service', this.$Service);
    fill('Month', this.$Month);
    fill('Year', this.$Year);
    fill('DocumentVisibility', this.$DocumentVisibility);
    fill('RegulatoryFlags', this.$RegulatoryFlags);
    fill('DocumentStatus', this.$DocumentStatus);
    fill('DocumentSource', this.$DocumentSource);

    if (targetTitle && selectOptionByLabel(this.$Service, targetTitle)) {
      this.$Service.disabled = true;
    } else {
      this.$Service.disabled = false;
    }

    this.$project.value = '';
    this.$notes.value = '';
    this.$step3Warning.textContent = '';
    this.$step3Warning.classList.remove('visible');

    this._prefillMetadataFromSelectedDocuments().catch((e) => {
      console.warn('[Document Upload] Could not prefill metadata from selected documents', e);
    });
  }

  private _extractFieldValue(raw: unknown): string {
    if (raw === undefined || raw === null) return '';
    if (typeof raw === 'string') return raw.trim();
    if (typeof raw === 'number' || typeof raw === 'boolean') return String(raw);
    if (typeof raw === 'object') {
      const obj = raw as { Label?: string; label?: string; Value?: string };
      if (typeof obj.Label === 'string') return obj.Label.trim();
      if (typeof obj.label === 'string') return obj.label.trim();
      if (typeof obj.Value === 'string') return obj.Value.trim();
    }
    return '';
  }

  private async _prefillMetadataFromSelectedDocuments(): Promise<void> {
    const docs = this._documents;
    if (docs.length === 0) return;

    const currentUrl = this._props.currentLibraryRelativeUrl.replace(/\/+$/, '');
    const list = this._sp.web.getList(currentUrl);
    const fields = (await list.fields
      .select('InternalName', 'Title', 'Hidden', 'ReadOnlyField')()) as Array<{
      InternalName: string;
      Title?: string;
      Hidden?: boolean;
      ReadOnlyField?: boolean;
    }>;

    const byInternal = new Map<string, string>();
    const byTitle = new Map<string, string>();
    fields.forEach((f) => {
      byInternal.set(f.InternalName.toLowerCase(), f.InternalName);
      if (!f.Hidden && !f.ReadOnlyField && f.Title) {
        const key = f.Title.trim().toLowerCase();
        if (!byTitle.has(key)) byTitle.set(key, f.InternalName);
      }
    });

    const fieldDefs: Array<{
      key: string;
      label: string;
      select?: HTMLSelectElement;
      input?: HTMLInputElement | HTMLTextAreaElement;
      locked?: boolean;
    }> = [
      { key: INTERNAL.DocumentType, label: 'Document Type', select: this.$DocumentType },
      { key: INTERNAL.Service, label: 'Service', select: this.$Service, locked: this.$Service.disabled },
      { key: INTERNAL.Month, label: 'Month', select: this.$Month },
      { key: INTERNAL.Year, label: 'Year', select: this.$Year },
      { key: INTERNAL.DocumentVisibility, label: 'Document Visibility', select: this.$DocumentVisibility },
      { key: INTERNAL.DocumentSource, label: 'Document Source', select: this.$DocumentSource },
      { key: INTERNAL.Project, label: 'Project', input: this.$project },
      { key: INTERNAL.CustomNotes, label: 'Notes', input: this.$notes }
    ];

    const resolvedNames = new Map<string, string>();
    fieldDefs.forEach((def) => {
      const realName = byInternal.get(def.key.toLowerCase()) ?? byTitle.get(def.label.toLowerCase());
      if (realName) resolvedNames.set(def.key, realName);
    });

    if (resolvedNames.size === 0) return;

    const selectCols = Array.from(new Set(resolvedNames.values()));
    const items = await Promise.all(
      docs.map(async (doc) => {
        try {
          const item = await this._sp.web
            .getFileByServerRelativePath(doc.serverRelativeUrl)
            .getItem();
          return (await item.select(...selectCols)()) as Record<string, unknown>;
        } catch {
          return {} as Record<string, unknown>;
        }
      })
    );

    const conflictingLabels: string[] = [];

    for (const def of fieldDefs) {
      if (def.locked) continue;
      const realName = resolvedNames.get(def.key);
      if (!realName) continue;

      const values = items.map((it) => {
        const raw = this._extractFieldValue(it[realName]);
        // Normalize legacy prefixed Document Type values (e.g. "A&A : Financial Statements" -> "Financial Statements")
        if (def.key === INTERNAL.DocumentType && raw) {
          return raw.replace(/^[^:]+:\s*/, '').trim();
        }
        return raw;
      });
      const unique = Array.from(new Set(values));

      if (unique.length === 1) {
        const val = unique[0];
        if (!val) continue;
        if (def.select) {
          selectOptionByLabel(def.select, val);
        } else if (def.input) {
          def.input.value = val;
        }
      } else {
        // Selected documents have different values -> leave blank and warn the user.
        conflictingLabels.push(def.label);
        if (def.select) {
          def.select.selectedIndex = 0;
        } else if (def.input) {
          def.input.value = '';
        }
      }
    }

    if (conflictingLabels.length > 0) {
      this.$step3Warning.textContent =
        `⚠️ Selected documents have different values for: ${conflictingLabels.join(', ')}. ` +
        'Those fields were left blank - please choose the value(s) you want to apply.';
      this.$step3Warning.classList.add('visible');
    }
  }

  private _getSelectedLabel(el: HTMLSelectElement): string | undefined {
    const val = el.value?.trim();
    if (!val) return undefined;
    return el.options[el.selectedIndex]?.text?.trim() || undefined;
  }

  private _showStepError(box: HTMLDivElement, msg: string): void {
    box.textContent = msg;
    box.classList.add('visible');
    setTimeout(() => {
      box.classList.remove('visible');
    }, 5000);
  }

  private _handleMetadataNext(): void {
    const required: HTMLSelectElement[] = [this.$DocumentType, this.$Year, this.$DocumentVisibility];
    for (const el of required) {
      if (!el.value) {
        this._showStepError(this.$step3Error, 'Please fill in all mandatory fields (*).');
        el.focus();
        return;
      }
    }

    this._metadata = {
      documentType: this._getSelectedLabel(this.$DocumentType),
      service: this._getSelectedLabel(this.$Service),
      month: this._getSelectedLabel(this.$Month),
      year: this._getSelectedLabel(this.$Year),
      visibility: this._getSelectedLabel(this.$DocumentVisibility),
      source: this._getSelectedLabel(this.$DocumentSource),
      project: this.$project.value.trim(),
      notes: this.$notes.value.trim()
    };

    const isMove = this._action === 'move';
    const liveCount = this._documents.length;
    const liveDocWord = this._docWord(liveCount);
    const libraryTitle = this._selectedLibrary?.title ?? '';

    this.$step4Heading.textContent = isMove ? 'Confirm Move Documents' : 'Confirm Copy Documents';
    this.$step4ActionBadge.textContent = isMove ? 'Move' : 'Copy';
    this.$step4LibraryName.textContent = libraryTitle;
    this.$step4DocList.innerHTML = this._documents
      .map((d) => `<li>${fileTypeIconHtml(d.name)}<span>${escapeHtml(d.name)}</span></li>`)
      .join('');

    const docsLabel = this._host.querySelector<HTMLElement>('#sdoc-step4-docs-label');
    if (docsLabel) {
      docsLabel.textContent = `Selected Documents (${liveCount})`;
    }

    this._renderStep4Metadata();

    this.$step4ConfirmLabel.innerHTML = `I confirm that I want to ${
      isMove ? 'move' : 'copy'
    } the selected ${escapeHtml(liveDocWord)} to ${highlightHtml(libraryTitle)} with the metadata shown above.`;
    this.$step4ConfirmCheckbox.checked = false;
    this.$step4Confirm.disabled = true;

    this._goToStep(4);
  }

  private _metaIconSvg(kind: string): string {
    const icons: Record<string, string> = {
      document:
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M7 3h7l5 5v13a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z"/><path d="M14 3v5h5"/><path d="M9 13h6M9 17h4"/></svg>',
      briefcase:
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="7" width="18" height="13" rx="2"/><path d="M9 7V5a2 2 0 0 1 2-2h2a2 2 0 0 1 2 2v2"/><path d="M3 12h18"/></svg>',
      calendar:
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="5" width="18" height="16" rx="2"/><path d="M8 3v4M16 3v4M3 10h18"/></svg>',
      eye:
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/></svg>',
      upload:
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 16V5"/><path d="M8 9l4-4 4 4"/><path d="M4 19h16"/></svg>',
      folder:
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 7a2 2 0 0 1 2-2h5l2 2h7a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7z"/></svg>',
      notes:
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 6h16M4 12h12M4 18h8"/></svg>'
    };
    return icons[kind] ?? icons.document;
  }

  private _renderMetaValue(kind: 'text' | 'service' | 'visibility' | 'source', value: string): string {
    const text = value.trim();
    if (!text) {
      return `<span class="sdoc-meta-row-value empty">Not set</span>`;
    }
    if (kind === 'service') {
      return `<span class="sdoc-meta-row-value"><span class="sdoc-meta-pill sdoc-meta-pill-service">${escapeHtml(text)}</span></span>`;
    }
    if (kind === 'visibility') {
      return `<span class="sdoc-meta-row-value"><span class="sdoc-meta-pill sdoc-meta-pill-visibility"><span class="sdoc-meta-pill-dot" aria-hidden="true"></span>${escapeHtml(text)}</span></span>`;
    }
    if (kind === 'source') {
      return `<span class="sdoc-meta-row-value"><span class="sdoc-meta-pill sdoc-meta-pill-source">${escapeHtml(text)}</span></span>`;
    }
    return `<span class="sdoc-meta-row-value">${escapeHtml(text)}</span>`;
  }

  private _renderStep4Metadata(): void {
    const rows: Array<{
      label: string;
      value?: string;
      icon: string;
      valueKind: 'text' | 'service' | 'visibility' | 'source';
    }> = [
      { label: 'Document Type', value: this._metadata.documentType, icon: 'document', valueKind: 'text' },
      { label: 'Service', value: this._metadata.service, icon: 'briefcase', valueKind: 'service' },
      { label: 'Month', value: this._metadata.month, icon: 'calendar', valueKind: 'text' },
      { label: 'Year', value: this._metadata.year, icon: 'calendar', valueKind: 'text' },
      {
        label: 'Document Visibility',
        value: this._metadata.visibility,
        icon: 'eye',
        valueKind: 'visibility'
      },
      { label: 'Document Source', value: this._metadata.source, icon: 'upload', valueKind: 'source' },
      { label: 'Project', value: this._metadata.project, icon: 'folder', valueKind: 'text' },
      { label: 'Notes', value: this._metadata.notes, icon: 'notes', valueKind: 'text' }
    ];

    const fieldCount = rows.length;
    const body = rows
      .map(
        (row) => `
        <li class="sdoc-meta-row">
          <span class="sdoc-meta-row-icon">${this._metaIconSvg(row.icon)}</span>
          <span class="sdoc-meta-row-label">${escapeHtml(row.label)}</span>
          ${this._renderMetaValue(row.valueKind, row.value ?? '')}
        </li>`
      )
      .join('');

    this.$step4Metadata.innerHTML = `
      <div class="sdoc-meta-card-header">
        <span class="sdoc-meta-card-header-icon">${this._metaIconSvg('document')}</span>
        <div class="sdoc-meta-card-header-text">
          <p class="sdoc-meta-card-title">Metadata</p>
          <p class="sdoc-meta-card-subtitle">Document details and classification</p>
        </div>
        <span class="sdoc-meta-field-count">${fieldCount} field${fieldCount === 1 ? '' : 's'}</span>
      </div>
      <ul class="sdoc-meta-list" aria-label="Transfer metadata">
        ${body}
      </ul>`;
  }

  /**
   * Append a progress log line. `msg` may include trusted HTML from highlightHtml()/escapeHtml().
   */
  private _appendProgressMsg(
    msg: string,
    tone: 'info' | 'success' | 'error' | 'warn' = 'info'
  ): void {
    const div = document.createElement('div');
    if (tone === 'success') {
      div.className = 'sdoc-log-success';
      // Bold the leading "Success:" label for quick scanning.
      const match = msg.match(/^(Success:\s*)([\s\S]*)$/i);
      if (match) {
        div.innerHTML = `<strong>${match[1]}</strong>${match[2]}`;
      } else {
        div.innerHTML = `<strong>${msg}</strong>`;
      }
    } else {
      if (tone === 'error') div.className = 'sdoc-log-error';
      if (tone === 'warn') div.className = 'sdoc-log-warn';
      div.innerHTML = msg;
    }
    this.$progressMessages.appendChild(div);
    // Show the log panel only after the first message so an empty grey box never flashes.
    if (!this.$progressMessages.classList.contains('has-content')) {
      this.$progressMessages.classList.add('has-content');
    }
    this.$progressMessages.scrollTop = this.$progressMessages.scrollHeight;
  }

  private _setProgress(fraction: number): void {
    const pct = Math.round(Math.max(0, Math.min(1, fraction)) * 100);
    this.$progressFill.style.width = `${pct}%`;
    this.$progressPct.textContent = `${pct}%`;
  }

  private _sleep(ms: number): Promise<void> {
    return new Promise((resolve) => setTimeout(resolve, ms));
  }

  private _isTransientTransferError(err: unknown): boolean {
    const msg = String((err as Error)?.message ?? err ?? '').toLowerCase();
    return (
      msg.indexOf('404') !== -1 ||
      msg.indexOf('not found') !== -1 ||
      msg.indexOf('timeout') !== -1 ||
      msg.indexOf('timed out') !== -1 ||
      msg.indexOf('429') !== -1 ||
      msg.indexOf('throttl') !== -1 ||
      msg.indexOf('503') !== -1 ||
      msg.indexOf('temporarily') !== -1 ||
      msg.indexOf('conflict') !== -1 ||
      msg.indexOf('already exists') !== -1 ||
      msg.indexOf('locked') !== -1 ||
      msg.indexOf('checkout') !== -1
    );
  }

  /**
   * Moves/copies one file with conflict rename + transient retries so one locked/slow file
   * does not leave the rest of the batch half-transferred without a clear retry path.
   */
  private async _transferOneFile(
    doc: ISelectedDocument,
    targetUrl: string,
    isMove: boolean
  ): Promise<{ storedName: string; destPath: string }> {
    let lastError: unknown;

    for (let attempt = 0; attempt < 4; attempt++) {
      try {
        const storedName = await nextAvailableName(this._sp, targetUrl, doc.name);
        const destPath = `${targetUrl}/${storedName}`;
        const sourceFile = this._sp.web.getFileByServerRelativePath(doc.serverRelativeUrl);

        // If the source is checked out to the current user, check it in first so move/copy can proceed.
        try {
          const info = (await sourceFile.select('CheckOutType')()) as { CheckOutType?: number };
          if (info.CheckOutType !== undefined && info.CheckOutType !== 0) {
            await sourceFile.checkin('Checked in before Transfer Documents', 1);
          }
        } catch {
          // Ignore check-in probe failures; move/copy may still succeed with ShouldBypassSharedLocks.
        }

        if (isMove) {
          await sourceFile.moveByPath(destPath, false, {
            KeepBoth: false,
            RetainEditorAndModifiedOnMove: false,
            ShouldBypassSharedLocks: true
          });
        } else {
          await sourceFile.copyByPath(destPath, false, {
            KeepBoth: false,
            ResetAuthorAndCreatedOnCopy: false,
            ShouldBypassSharedLocks: true
          });
        }

        return { storedName, destPath };
      } catch (err) {
        lastError = err;
        if (!this._isTransientTransferError(err) || attempt === 3) {
          break;
        }
        await this._sleep(400 * (attempt + 1));
      }
    }

    throw lastError instanceof Error ? lastError : new Error(String(lastError));
  }

  private _editorClaimFromUser(user: { LoginName?: string; Email?: string }): string | undefined {
    const login = (user.LoginName ?? '').trim();
    if (login) return login;
    const email = (user.Email ?? '').trim();
    if (!email) return undefined;
    return email.indexOf('|') !== -1 ? email : `i:0#.f|membership|${email}`;
  }

  /**
   * After move/copy, SharePoint Online can briefly return 404 for the destination item.
   * Retry getItem with short backoff before applying metadata.
   */
  private async _getDestItemWithRetry(destPath: string): Promise<{
    item: Awaited<ReturnType<ReturnType<SPFI['web']['getFileByServerRelativePath']>['getItem']>>;
    destFile: ReturnType<SPFI['web']['getFileByServerRelativePath']>;
  }> {
    let lastError: unknown;
    for (let attempt = 0; attempt < 5; attempt++) {
      try {
        const destFile = this._sp.web.getFileByServerRelativePath(destPath);
        const item = await destFile.getItem();
        return { item, destFile };
      } catch (err) {
        lastError = err;
        await this._sleep(250 * (attempt + 1));
      }
    }
    throw lastError instanceof Error ? lastError : new Error(String(lastError));
  }

  /**
   * Applies Title + metadata to a transferred file. Tries a few strategies so a single
   * bad field (e.g. Editor claim) never blocks the whole metadata save.
   */
  private async _applyTransferMetadata(
    destPath: string,
    storedName: string,
    metadataValues: Array<{ FieldName: string; FieldValue: string }>,
    editorClaim?: string
  ): Promise<{ failedFields: string[] }> {
    const { item, destFile } = await this._getDestItemWithRetry(destPath);
    const titleFromName = storedName.replace(/\.[^.]+$/, '');
    const baseValues: Array<{ FieldName: string; FieldValue: string }> = [
      { FieldName: INTERNAL.Title, FieldValue: titleFromName },
      ...metadataValues
    ];

    const collectFailed = (
      results: Array<{ FieldName?: string; HasException?: boolean }> | undefined
    ): string[] =>
      (results || [])
        .filter((r) => !!r.HasException)
        .map((r) => r.FieldName || 'Unknown')
        .filter(Boolean);

    let failedFields: string[] = [];

    // Strategy 1: batch update with Editor (same pattern as Document Upload for new docs).
    if (editorClaim) {
      try {
        const withEditor = [
          ...baseValues,
          { FieldName: 'Editor', FieldValue: JSON.stringify([{ Key: editorClaim }]) }
        ];
        failedFields = collectFailed(await item.validateUpdateListItem(withEditor, true));
      } catch (err) {
        console.warn('[Document Upload] Batch metadata+Editor failed; retrying without Editor:', err);
        failedFields = baseValues.map((v) => v.FieldName);
      }
    } else {
      failedFields = baseValues.map((v) => v.FieldName);
    }

    // Strategy 2: batch update without Editor (safer after move/copy between libraries).
    if (failedFields.length > 0) {
      try {
        failedFields = collectFailed(await item.validateUpdateListItem(baseValues, false));
      } catch (err) {
        console.warn('[Document Upload] Batch metadata failed; applying fields individually:', err);
        failedFields = baseValues.map((v) => v.FieldName);
      }
    }

    // Strategy 3: apply remaining fields one-by-one so one bad column cannot block the rest.
    if (failedFields.length > 0) {
      const remaining = Array.from(new Set(failedFields));
      const stillFailed: string[] = [];
      for (const fieldName of remaining) {
        const value = baseValues.find((v) => v.FieldName === fieldName);
        if (!value) continue;
        try {
          const one = collectFailed(await item.validateUpdateListItem([value], false));
          if (one.length > 0) stillFailed.push(fieldName);
        } catch (err) {
          console.warn(`[Document Upload] Could not set field "${fieldName}":`, err);
          stillFailed.push(fieldName);
        }
      }
      failedFields = stillFailed;
    }

    // Check-in is optional and must never fail the metadata step.
    try {
      const fileInfo = (await destFile.select('CheckOutType')()) as { CheckOutType?: number };
      if (fileInfo.CheckOutType !== undefined && fileInfo.CheckOutType !== 0) {
        await destFile.checkin('Metadata updated via Transfer Documents', 1);
      }
    } catch (checkinErr) {
      console.warn('[Document Upload] Check-in after transfer metadata skipped:', checkinErr);
    }

    return { failedFields };
  }

  private async _executeTransfer(): Promise<void> {
    if (this._submitting || !this._selectedLibrary || !this._action) return;
    this._submitting = true;
    this.$step4Confirm.disabled = true;

    const isMove = this._action === 'move';
    const targetUrl = this._selectedLibrary.serverRelativeUrl.replace(/\/+$/, '');
    const targetTitle = this._selectedLibrary.title;

    this.$progressTitle.innerHTML = isMove
      ? `Moving documents to ${highlightHtml(targetTitle)}`
      : `Copying documents to ${highlightHtml(targetTitle)}`;
    this.$progressMessages.innerHTML = '';
    this.$progressMessages.classList.remove('has-content');
    this._setProgress(0);
    this.$progressOverlay.classList.add('active');

    try {
      const selections: IMetadataSelection[] = [
        { field: INTERNAL.DocumentType, label: this._metadata.documentType ?? '' },
        { field: INTERNAL.Service, label: this._metadata.service ?? '' },
        { field: INTERNAL.Month, label: this._metadata.month ?? '' },
        { field: INTERNAL.Year, label: this._metadata.year ?? '' },
        { field: INTERNAL.DocumentVisibility, label: this._metadata.visibility ?? '' },
        { field: INTERNAL.DocumentSource, label: this._metadata.source ?? '' },
        { field: INTERNAL.Project, label: this._metadata.project },
        { field: INTERNAL.CustomNotes, label: this._metadata.notes }
      ].filter((s) => !!s.label);

      // Ensure target library columns exist before the transfer loop.
      await ensureLibraryColumnsAndView(this._sp, targetUrl);

      const metadata = await buildMetadataValues(this._sp, targetUrl, selections);
      if (metadata.skipped.length > 0) {
        console.warn('[Document Upload] Metadata values skipped on target library:', metadata.skipped);
        this._appendProgressMsg(
          `Note: Some metadata values could not be prepared: ${escapeHtml(metadata.skipped.join('; '))}`,
          'warn'
        );
      }

      const currentUser = await this._sp.web.currentUser.select('Id', 'LoginName', 'Email')();
      const editorClaim = this._editorClaimFromUser(currentUser);

      const docs = this._documents;
      let completed = 0;
      let successCount = 0;
      let failCount = 0;
      const actionVerb = isMove ? 'move' : 'copy';
      const actionPast = isMove ? 'Moved' : 'Copied';

      for (const doc of docs) {
        this._appendProgressMsg(
          `Transferring ${highlightHtml(doc.name)} to ${highlightHtml(targetTitle)}`
        );

        try {
          const { storedName, destPath } = await this._transferOneFile(doc, targetUrl, isMove);

          try {
            const { failedFields } = await this._applyTransferMetadata(
              destPath,
              storedName,
              metadata.values,
              editorClaim
            );

            if (failedFields.length > 0) {
              // File is already in the destination; only metadata partially failed.
              this._appendProgressMsg(
                `Success: ${actionPast} ${highlightHtml(storedName)}. Metadata was applied, but these columns could not be set: ${escapeHtml(failedFields.join(', '))}.`,
                'success'
              );
            } else if (storedName !== doc.name) {
              this._appendProgressMsg(
                `Success: ${actionPast} and saved as ${highlightHtml(storedName)} (renamed to avoid a name conflict). Metadata applied.`,
                'success'
              );
            } else {
              this._appendProgressMsg(
                `Success: ${actionPast} ${highlightHtml(storedName)} and applied metadata.`,
                'success'
              );
            }
            successCount++;
          } catch (metaErr) {
            console.warn('[Document Upload] Metadata update failed after transfer:', metaErr);
            const detail = (metaErr as Error)?.message ?? String(metaErr);
            this._appendProgressMsg(
              `Success: ${actionPast} ${highlightHtml(storedName)}, but metadata could not be updated (${escapeHtml(detail)}).`,
              'success'
            );
            // Count as success for the file transfer itself; metadata is best-effort after move/copy.
            successCount++;
          }
        } catch (fileErr) {
          failCount++;
          console.error(`[Document Upload] Failed to ${this._action} ${doc.name}:`, fileErr);
          this._appendProgressMsg(
            `Failed: Could not ${actionVerb} ${highlightHtml(doc.name)}. ${escapeHtml((fileErr as Error)?.message ?? String(fileErr))}`,
            'error'
          );
        }

        completed++;
        this._setProgress(completed / docs.length);
      }

      if (failCount > 0) {
        this._appendProgressMsg(
          `Finished: ${successCount} succeeded, ${failCount} failed. Opening ${highlightHtml(targetTitle)}.`,
          successCount > 0 ? 'warn' : 'error'
        );
      } else {
        this._appendProgressMsg(
          `Success: All ${successCount} document(s) transferred. Opening ${highlightHtml(targetTitle)}.`,
          'success'
        );
      }

      setTimeout(() => {
        this._submitting = false;
        this.$progressOverlay.classList.remove('active');
        this._props.onCompleted?.(targetUrl);
        this._close();
      }, 1500);
    } catch (err) {
      console.error('[Document Upload] Transfer failed:', err);
      this._appendProgressMsg(
        `Failed: ${escapeHtml((err as Error)?.message ?? String(err))}`,
        'error'
      );
      setTimeout(() => {
        this._submitting = false;
        this.$step4Confirm.disabled = !this.$step4ConfirmCheckbox.checked;
        this.$progressOverlay.classList.remove('active');
      }, 3000);
    }
  }
}
