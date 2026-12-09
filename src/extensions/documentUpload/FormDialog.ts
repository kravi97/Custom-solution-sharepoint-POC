import type { ListViewCommandSetContext } from '@microsoft/sp-listview-extensibility';

import { spfi, SPFx, SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/files';
import '@pnp/sp/folders';
import '@pnp/sp/items';
import '@pnp/sp/fields';
import '@pnp/sp/views';
import '@pnp/sp/site-users/web';
import type { IFolder } from '@pnp/sp/folders';

import { getFileTypeIconUrl } from './assets/fileTypeIcons';
import { INTERNAL, OPTIONS } from './utils/constant';
import type { IFormDialogPlainProps, MmdOption, TermSetFieldName } from './utils/type';
import { fetchAllTermsInSet } from './utils/termstore';
import { selectHtml, selectOptionByLabel, setSelectOptions } from './utils/termStoreUiHelpers';

let _sp: SPFI | undefined;
function getSP(ctx?: ListViewCommandSetContext): SPFI {
  if (!_sp && ctx) _sp = spfi().using(SPFx(ctx));
  if (!_sp) throw new Error('SP not initialized');
  return _sp;
}

function splitName(name: string): { stem: string; ext: string } {
  const m = name.match(/^(.*?)(\.[^.]+)?$/);
  return { stem: m?.[1] ?? name, ext: m?.[2] ?? '' };
}

async function fileExists(sp: SPFI, serverRelPath: string): Promise<boolean> {
  try {
    await sp.web.getFileByServerRelativePath(serverRelPath).select('UniqueId')();
    return true;
  } catch {
    return false;
  }
}

export async function nextAvailableName(sp: SPFI, folderUrl: string, originalName: string): Promise<string> {
  const baseUrl = folderUrl.replace(/\/$/, '');
  const { stem, ext } = splitName(originalName);
  let candidate = `${stem}${ext}`;
  if (!(await fileExists(sp, `${baseUrl}/${candidate}`))) return candidate;
  let n = 2;
  for (;;) {
    candidate = `${stem}_${n}${ext}`;
    if (!(await fileExists(sp, `${baseUrl}/${candidate}`))) return candidate;
    n++;
  }
}

const LARGE_FILE_THRESHOLD = 10 * 1024 * 1024;
const MAX_FILES = 20;

async function addWithCollisionRename(
  sp: SPFI,
  folder: IFolder,
  folderUrl: string,
  file: File,
  onProgress?: (bytesUploaded: number) => void
): Promise<{ storedName: string }> {
  let name = file.name;
  let attempts = 0;
  while (attempts < 100) {
    attempts++;
    try {
      if (file.size > LARGE_FILE_THRESHOLD) {
        await folder.files.addChunked(name, file, {
          progress: (data: { stage: string; offset: number }) => {
            if (onProgress && data.stage !== 'finishing') {
              onProgress(Math.min(data.offset, file.size * 0.95));
            }
          },
          Overwrite: false
        });
      } else {
        let simulated = 0;
        let timer: ReturnType<typeof setInterval> | undefined;
        if (onProgress && file.size > 0) {
          const cap = file.size * 0.95;
          const step = cap / 20;
          timer = setInterval(() => {
            simulated = Math.min(simulated + step, cap);
            onProgress(simulated);
          }, 150);
        }
        try {
          await folder.files.addUsingPath(name, file, { Overwrite: false });
        } finally {
          if (timer !== undefined) clearInterval(timer);
        }
      }
      return { storedName: name };
    } catch (e) {
      const err = e as { message?: string; status?: number };
      const msg = String(err?.message ?? '');
      const conflict = msg.includes('already exists') || err?.status === 409;
      if (!conflict) throw e;
      if (attempts === 1) {
        name = await nextAvailableName(sp, folderUrl, file.name);
      } else {
        const { stem, ext } = splitName(name);
        const m = stem.match(/^(.*)_(\d+)$/);
        name = m ? `${m[1]}_${Number(m[2]) + 1}${ext}` : `${stem}_2${ext}`;
      }
    }
  }
  throw new Error(`Failed to upload file after 100 attempts: ${name}`);
}

interface IColumnInfo {
  InternalName: string;
  Title?: string;
  TypeAsString: string;
  TermSetId?: string;
  Hidden?: boolean;
  ReadOnlyField?: boolean;
}

export interface IMetadataSelection {
  field: string;
  label: string;
}

export interface IMetadataValue {
  FieldName: string;
  FieldValue: string;
}

const EMPTY_GUID = '00000000-0000-0000-0000-000000000000';

const METADATA_COLUMNS: ReadonlyArray<{ internalName: string; displayName: string; multiline?: boolean }> = [
  { internalName: INTERNAL.DocumentType, displayName: 'Document Type' },
  { internalName: INTERNAL.Service, displayName: 'Service' },
  { internalName: INTERNAL.Month, displayName: 'Month' },
  { internalName: INTERNAL.Year, displayName: 'Year' },
  { internalName: INTERNAL.DocumentVisibility, displayName: 'Document Visibility' },
  { internalName: INTERNAL.DocumentSource, displayName: 'Document Source' },
  { internalName: INTERNAL.Project, displayName: 'Project' },
  { internalName: INTERNAL.CustomNotes, displayName: 'Notes', multiline: true }
];

const _ensuredLibraries = new Set<string>();

/**
 * Ensures all 8 Upload Document metadata columns exist on the target library and are
 * visible in its default view. Idempotent: checks both InternalName and Title
 * (case-insensitive) and runs at most once per library per session so columns are
 * never duplicated.
 */
export async function ensureLibraryColumnsAndView(sp: SPFI, libraryUrl: string): Promise<void> {
  const cacheKey = libraryUrl.replace(/\/+$/, '').toLowerCase();
  if (_ensuredLibraries.has(cacheKey)) return;

  try {
    const list = sp.web.getList(libraryUrl);
    const existingFields = (await list.fields.select('InternalName', 'Title')()) as Array<{
      InternalName: string;
      Title?: string;
    }>;
    const existingInternal = new Set(existingFields.map((f) => f.InternalName.toLowerCase()));
    const existingTitles = new Set(existingFields.map((f) => (f.Title ?? '').trim().toLowerCase()));

    for (const col of METADATA_COLUMNS) {
      const internalLower = col.internalName.toLowerCase();
      const titleLower = col.displayName.trim().toLowerCase();
      if (!existingInternal.has(internalLower) && !existingTitles.has(titleLower)) {
        const schemaXml = col.multiline
          ? `<Field Type="Note" Name="${col.internalName}" StaticName="${col.internalName}" DisplayName="${col.displayName}" NumLines="4" RichText="FALSE" />`
          : `<Field Type="Text" Name="${col.internalName}" StaticName="${col.internalName}" DisplayName="${col.displayName}" MaxLength="255" />`;
        await list.fields.createFieldAsXml(schemaXml);
        existingInternal.add(internalLower);
        existingTitles.add(titleLower);
      }
    }

    const viewFieldsResult = (await list.defaultView.fields()) as { Items?: string[] } | string[];
    const rawItems = Array.isArray(viewFieldsResult) ? viewFieldsResult : (viewFieldsResult?.Items ?? []);

    const titleByInternal = new Map<string, string>();
    existingFields.forEach((f) => titleByInternal.set(f.InternalName.toLowerCase(), (f.Title ?? '').trim().toLowerCase()));
    const metadataTitles = new Set(METADATA_COLUMNS.map((c) => c.displayName.trim().toLowerCase()));

    // Remove any duplicate metadata columns already present in the default view.
    const seenInternal = new Set<string>();
    const seenMetadataTitles = new Set<string>();
    for (const fieldName of rawItems) {
      const lower = fieldName.toLowerCase();
      const titleLower = titleByInternal.get(lower) ?? '';
      const isDuplicateInternal = seenInternal.has(lower);
      const isDuplicateMetadataTitle = !!titleLower && metadataTitles.has(titleLower) && seenMetadataTitles.has(titleLower);
      if (isDuplicateInternal || isDuplicateMetadataTitle) {
        try {
          await list.defaultView.fields.remove(fieldName);
        } catch {
          // ignore if SharePoint already removed it
        }
        continue;
      }
      seenInternal.add(lower);
      if (titleLower && metadataTitles.has(titleLower)) {
        seenMetadataTitles.add(titleLower);
      }
    }

    for (const col of METADATA_COLUMNS) {
      const internalLower = col.internalName.toLowerCase();
      const titleLower = col.displayName.trim().toLowerCase();
      if (existingInternal.has(internalLower) && !seenInternal.has(internalLower) && !seenMetadataTitles.has(titleLower)) {
        await list.defaultView.fields.add(col.internalName);
        seenInternal.add(internalLower);
        seenMetadataTitles.add(titleLower);
      }
    }

    _ensuredLibraries.add(cacheKey);
  } catch (e) {
    console.warn('[AA Upload] Could not ensure metadata columns/view (continuing upload):', e);
  }
}

/**
 * Works out what to save for the labels picked in the (static) dropdowns, based on the
 * library's real columns:
 *  - managed-metadata column: needs a term id, looked up by label in the column's own term set
 *  - any other column type: the label is saved as text
 *  - missing column / term not found: skipped and reported (the upload itself is never blocked)
 */
export async function buildMetadataValues(
  sp: SPFI,
  libraryUrl: string,
  selections: IMetadataSelection[]
): Promise<{ values: IMetadataValue[]; skipped: string[] }> {
  const values: IMetadataValue[] = [];
  const skipped: string[] = [];
  if (selections.length === 0) return { values, skipped };

  // Create any missing metadata columns and add them to the library's default view first.
  await ensureLibraryColumnsAndView(sp, libraryUrl);

  let columns: IColumnInfo[];
  try {
    columns = (await sp.web
      .getList(libraryUrl)
      .fields.select('InternalName', 'Title', 'TypeAsString', 'TermSetId', 'Hidden', 'ReadOnlyField')()) as IColumnInfo[];
  } catch (e) {
    console.warn('[AA Upload] Could not read the library columns', e);
    return { values, skipped: selections.map((s) => `${s.field} (columns could not be read)`) };
  }

  const byInternal = new Map<string, IColumnInfo>();
  const byTitle = new Map<string, IColumnInfo>();
  columns.forEach((c) => {
    byInternal.set(c.InternalName.toLowerCase(), c);
    if (!c.Hidden && !c.ReadOnlyField && c.Title) {
      const titleKey = c.Title.trim().toLowerCase();
      if (!byTitle.has(titleKey)) {
        byTitle.set(titleKey, c);
      }
    }
  });

  const displayTitleByField = new Map<string, string>();
  METADATA_COLUMNS.forEach((m) => displayTitleByField.set(m.internalName.toLowerCase(), m.displayName.trim().toLowerCase()));

  const termCache = new Map<string, Array<{ id: string; labels: string[]; displayLabel: string }>>();
  const escapeColons = (s: string): string => s.replace(/:/g, '\\:');
  // Normalize "A&A : Financial Statements" and "Financial Statements" to the same key.
  const normalizeLabel = (s: string): string =>
    s
      .trim()
      .toLowerCase()
      .replace(/^[^:]+:\s*/, '')
      .replace(/\s+/g, ' ');

  for (const sel of selections) {
    const fieldLower = sel.field.toLowerCase();
    const expectedTitle = displayTitleByField.get(fieldLower);
    const column = byInternal.get(fieldLower) ?? (expectedTitle ? byTitle.get(expectedTitle) : undefined);
    if (!column) {
      skipped.push(`${sel.field} (no such column in this library)`);
      continue;
    }

    const targetFieldName = column.InternalName;
    // Always persist the UI-selected label for text/choice/note columns (never keep a stale
    // inherited "A&A : ..." value after move/copy).
    const plainValue = sel.label.trim();

    if (column.TypeAsString.indexOf('TaxonomyFieldType') !== 0) {
      values.push({ FieldName: targetFieldName, FieldValue: plainValue });
      continue;
    }

    try {
      const termSetId = column.TermSetId;
      if (!termSetId || termSetId === EMPTY_GUID) {
        // Fall back to plain text write when the managed-metadata column is unbound.
        values.push({ FieldName: targetFieldName, FieldValue: plainValue });
        continue;
      }
      let terms = termCache.get(termSetId);
      if (!terms) {
        const all = await fetchAllTermsInSet(termSetId);
        terms = all.map((t) => ({
          id: t.id,
          labels: (t.labels ?? []).map((l) => (l.name ?? '').trim().toLowerCase()),
          displayLabel: (t.labels ?? []).map((l) => (l.name ?? '').trim()).find((n) => !!n) || ''
        }));
        termCache.set(termSetId, terms);
      }
      const needle = normalizeLabel(sel.label);
      const match =
        terms.find((t) => t.labels.some((l) => normalizeLabel(l) === needle)) ??
        terms.find((t) => t.labels.indexOf(sel.label.trim().toLowerCase()) !== -1);
      if (!match) {
        // Last resort: write the selected label as text so the destination is never left with
        // a stale inherited value from the source library after move/copy.
        values.push({ FieldName: targetFieldName, FieldValue: plainValue });
        console.warn(
          `[AA Upload] Term not found for ${sel.field} ("${sel.label}"); writing plain label to ${targetFieldName}`
        );
        continue;
      }
      const suffix = column.TypeAsString === 'TaxonomyFieldTypeMulti' ? ';' : '';
      // Prefer the UI label (without legacy prefix) so libraries stay consistent going forward.
      const writeLabel = plainValue || match.displayLabel || sel.label.trim();
      values.push({
        FieldName: targetFieldName,
        FieldValue: `${escapeColons(writeLabel)}|${match.id}${suffix}`
      });
    } catch (e) {
      console.warn(`[AA Upload] Could not resolve the term for ${sel.field}`, e);
      values.push({ FieldName: targetFieldName, FieldValue: plainValue });
    }
  }

  return { values, skipped };
}

export const sortByMonthNumber = (list: MmdOption[]): MmdOption[] =>
  list.slice().sort((a, b) => Number.parseInt(a.label, 10) - Number.parseInt(b.label, 10));

export default class FormDialogPlain {
  private _props: IFormDialogPlainProps;
  private _host: HTMLDivElement;

  private $project!: HTMLInputElement;
  private $notes!: HTMLTextAreaElement;

  private $DocumentType!: HTMLSelectElement;
  private $Service!: HTMLSelectElement;
  private $Month!: HTMLSelectElement;
  private $Year!: HTMLSelectElement;
  private $DocumentVisibility!: HTMLSelectElement;
  private $RegulatoryFlags!: HTMLSelectElement;
  private $DocumentStatus!: HTMLSelectElement;
  private $DocumentSource!: HTMLSelectElement;

  private $file!: HTMLInputElement;
  private $submit!: HTMLButtonElement;
  private $close!: HTMLButtonElement;
  private $msgs!: HTMLDivElement;
  private $loadingOverlay!: HTMLDivElement;
  private $loadingOverlaySubmit!: HTMLDivElement;
  private $uploadProgressFill!: HTMLDivElement;
  private $uploadProgressPct!: HTMLSpanElement;
  private $uploadMessages!: HTMLDivElement;
  private $formContent!: HTMLDivElement;

  private _selectedFiles: File[] = [];
  private _submitting = false;
  private _updateFileInput!: () => void;

  public constructor(props: IFormDialogPlainProps) {
    this._props = props;
    this._host = document.createElement('div');
    this._host.className = 'dmsx-dialog-host';

    Object.assign(this._host.style, {
      position: 'fixed',
      inset: '0',
      background: 'rgba(0, 0, 0, 0.35)',
      display: 'flex',
      alignItems: 'flex-start',
      justifyContent: 'center',
      zIndex: '10000',
      overflowY: 'auto',
      padding: '40px 16px'
    });

    document.body.appendChild(this._host);
  }

  public async show(): Promise<void> {
    this.render();
  }

  private close(): void {
    if (this._host && this._host.parentElement) {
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

  private render(): void {
    getSP(this._props.context);
    this._host.innerHTML = `
      <style>
        .dms-root { color: #333; }
        .dms-root h3 {
          margin: 0 0 24px;
          font-size: 22px;
          font-weight: 700;
          color: #0047bb;
          letter-spacing: -0.5px;
        }
        .dms-root label {
          display: block;
          margin-bottom: 8px;
          font-size: 13px;
          font-weight: 600;
          color: #1a1a1a;
        }
        .dms-root input[type="text"],
        .dms-root textarea {
          width: 100%;
          padding: 0.875rem;
          border: 1.5px solid #d0d0d0;
          border-radius: 6px;
          font-size: 13px;
          font-family: inherit;
          box-sizing: border-box;
          transition: all 0.2s ease;
          background: #fff;
        }
        .dms-root input[type="text"]:focus,
        .dms-root textarea:focus {
          outline: none;
          border-color: #0047bb;
          box-shadow: 0 0 0 3px rgba(0, 71, 187, 0.1);
          background: #fafbff;
        }
        .dms-root textarea {
          resize: vertical;
          min-height: 100px;
          font-family: inherit;
        }
        .dms-root select {
          width: 100%;
          padding: 0.875rem 0.875rem 0.875rem 0.875rem;
          border: 1.5px solid #d0d0d0;
          border-radius: 6px;
          font-size: 14px;
          font-weight: 500;
          font-family: inherit;
          box-sizing: border-box;
          transition: all 0.2s ease;
          background: linear-gradient(135deg, #ffffff 0%, #fafbff 100%);
          color: #1a1a1a;
          cursor: pointer;
          appearance: none;
          background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='8' viewBox='0 0 12 8'%3E%3Cpath fill='%230047bb' d='M1 1l5 5 5-5'/%3E%3C/svg%3E");
          background-repeat: no-repeat;
          background-position: right 0.875rem center;
          padding-right: 2.5rem;
        }
        .dms-root select:hover {
          border-color: #0047bb;
          box-shadow: 0 2px 8px rgba(0, 71, 187, 0.08);
        }
        .dms-root select:focus {
          outline: none;
          border-color: #0047bb;
          box-shadow: 0 0 0 3px rgba(0, 71, 187, 0.1);
          background-color: #fafbff;
        }
        .dms-root select:disabled {
          opacity: 0.6;
          cursor: not-allowed;
          background-color: #f5f5f5;
        }
        .dms-file-input-wrapper { position: relative; margin-bottom: 20px; }
        .dms-file-input-label { display: block; margin-bottom: 10px; font-size: 13px; font-weight: 600; color: #1a1a1a; }
        .dms-file-drop-zone {
          border: 2px dashed #b3d9ff;
          border-radius: 8px;
          padding: 28px;
          text-align: center;
          cursor: pointer;
          transition: all 0.25s ease;
          background: #f8fbff;
        }
        .dms-file-drop-zone:hover { border-color: #0047bb; background: #f0f5ff; box-shadow: 0 2px 8px rgba(0, 71, 187, 0.08); }
        .dms-file-drop-zone.drag-over { border-color: #0047bb; background: #e8f0ff; box-shadow: 0 4px 12px rgba(0, 71, 187, 0.15); transform: scale(1.01); }
        .dms-file-drop-zone-icon { font-size: 36px; margin-bottom: 10px; display: block; }
        .dms-file-drop-zone-text { font-size: 14px; font-weight: 600; color: #0047bb; margin: 0; }
        .dms-file-drop-zone-hint { font-size: 12px; color: #666; margin-top: 6px; }
        #f-file { display: none; }
        .dms-file-list { margin-top: 12px; display: flex; flex-wrap: wrap; gap: 8px; }
        .dms-file-item {
          display: inline-flex; align-items: center; gap: 8px; padding: 8px 12px;
          background: linear-gradient(135deg, #e8f0ff 0%, #f0f5ff 100%);
          border: 1.5px solid #b3d9ff; border-radius: 6px; font-size: 13px;
          font-weight: 500; color: #0047bb; animation: slideIn 0.2s ease;
          box-shadow: 0 1px 3px rgba(0, 71, 187, 0.08); max-width: 100%;
        }
        .dms-file-item-name {
          flex: 1;
          min-width: 0;
          overflow: hidden;
          text-overflow: ellipsis;
          white-space: nowrap;
          display: inline-flex;
          align-items: center;
          gap: 8px;
        }
        .dms-file-item-icon {
          width: 16px;
          height: 16px;
          flex: 0 0 auto;
          object-fit: contain;
        }
        .dms-file-item-remove {
          flex-shrink: 0; width: 20px; height: 20px; display: flex; align-items: center; justify-content: center;
          background: rgba(0, 71, 187, 0.1); border: none; border-radius: 4px; color: #0047bb;
          cursor: pointer; font-size: 14px; font-weight: 600; transition: all 0.2s ease; padding: 0; line-height: 1;
        }
        .dms-file-item-remove:hover { background: #0047bb; color: white; transform: scale(1.1); }
        .dms-file-item-remove:active { transform: scale(0.95); }
        @keyframes slideIn { from { opacity: 0; transform: translateY(-4px); } to { opacity: 1; transform: translateY(0); } }
        .dms-form-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; margin-bottom: 20px; }
        .dms-form-group { display: flex; flex-direction: column; animation: fadeIn 0.3s ease; position: relative; z-index: 1; }
        .dms-form-group label { font-size: 0.875rem; }
        .dms-form-section label { font-size: 0.875rem; }
        @keyframes fadeIn { from { opacity: 0; } to { opacity: 1; } }
        .dms-form-section { margin-bottom: 1.5rem; }
        .dms-modal-header { display: flex; align-items: center; justify-content: space-between; padding: 18px 24px; background: #f5f5f4; border-bottom: 1px solid #e5e7eb; flex: 0 0 auto; }
        .dms-modal-header h3 { margin: 0; font-size: 20px; font-weight: 700; color: #1f2937; letter-spacing: -0.2px; }
        .dms-modal-close {
          box-sizing: border-box !important;
          width: 28px !important;
          height: 28px !important;
          min-width: 28px !important;
          min-height: 28px !important;
          margin: 0 !important;
          padding: 0 !important;
          display: inline-flex !important;
          align-items: center !important;
          justify-content: center !important;
          flex: 0 0 auto !important;
          background: transparent !important;
          border: none !important;
          color: #4b5563 !important;
          font-size: 20px !important;
          line-height: 1 !important;
          cursor: pointer;
          border-radius: 4px !important;
        }
        .dms-modal-close:hover,
        .dms-modal-close:focus { background: #e5e7eb !important; color: #111827 !important; outline: none !important; }
        .dms-modal-close:focus-visible { outline: 2px solid #0047bb !important; outline-offset: 1px !important; }
        .dms-modal-body { padding: 20px 24px; overflow-y: auto; flex: 1 1 auto; background: #fff; }
        .dms-modal-footer { display: flex; justify-content: flex-end; align-items: center; gap: 8px; padding: 10px 24px; background: #f5f5f4; border-top: 1px solid #e5e7eb; flex: 0 0 auto; }
        .dms-root button { padding: 5px 14px; height: 30px; min-height: 30px; box-sizing: border-box; border: none; border-radius: 3px; font-size: 12px; font-weight: 600; line-height: 1; cursor: pointer; transition: all 0.2s ease; }
        .dms-root #btn-submit { background-color: #0f4c9c; color: white; }
        .dms-root #btn-submit:hover:not(:disabled) { background-color: #0a3a7a; }
        .dms-root #btn-submit:disabled { opacity: 0.6; cursor: not-allowed; }
        .dms-root #btn-close { background-color: #ffffff; color: #242424; border: 1px solid #8a8886; padding: 5px 14px; }
        .dms-root #btn-close:hover { background-color: #f3f2f1; border-color: #605e5c; }
        #msgs {
          margin-top: 16px; max-height: 200px; overflow-y: auto;
          border: 1.5px solid #fca5a5; border-radius: 8px; padding: 14px 16px;
          background: linear-gradient(135deg, #fef2f2 0%, #fef8f8 100%);
          font-size: 1rem; line-height: 1.5; display: none;
          box-shadow: 0 2px 8px rgba(220, 38, 38, 0.1); animation: slideDown 0.3s ease;
        }
        @keyframes slideDown { from { opacity: 0; transform: translateY(-8px); } to { opacity: 1; transform: translateY(0); } }
        #msgs.active { display: block; }
        #msgs > div { margin-bottom: 10px; color: #991b1b; font-weight: 500; display: flex; align-items: flex-start; gap: 10px; animation: slideIn 0.2s ease; }
        #msgs > div:last-child { margin-bottom: 0; }
        #msgs > div::before { content: '⚠️'; flex-shrink: 0; font-size: 16px; }
        .dms-loading-overlay { position: fixed; top: 0; left: 0; right: 0; bottom: 0; background: rgba(0, 0, 0, 0.3); display: none; align-items: center; justify-content: center; z-index: 9998; backdrop-filter: blur(2px); }
        .dms-loading-overlay.active { display: flex; }
        .dms-spinner-container { background: white; padding: 36px; border-radius: 12px; box-shadow: 0 10px 40px rgba(0, 0, 0, 0.15); text-align: center; }
        .dms-spinner { width: 44px; height: 44px; border: 3px solid #e0e0e0; border-top-color: #0047bb; border-radius: 50%; animation: dms-spin 0.8s linear infinite; margin: 0 auto 14px; }
        .dms-spinner-text { font-size: 14px; color: #666; font-weight: 600; }
        @keyframes dms-spin { to { transform: rotate(360deg); } }
        #loading-overlay-submit { position: fixed; top: 0; left: 0; right: 0; bottom: 0; background: rgba(0, 0, 0, 0.6); display: none; align-items: center; justify-content: center; z-index: 9999; backdrop-filter: blur(3px); animation: fadeIn 0.2s ease; }
        #loading-overlay-submit.active { display: flex; }
        .dms-upload-status { background: white; border-radius: 14px; padding: 44px; max-width: 520px; width: 90%; box-shadow: 0 20px 60px rgba(0, 0, 0, 0.3); text-align: center; }
        .dms-upload-status-header { display: flex; align-items: center; justify-content: center; gap: 16px; margin-bottom: 28px; }
        .dms-upload-spinner { width: 52px; height: 52px; border: 3px solid #e0e0e0; border-top-color: #0047bb; border-radius: 50%; animation: dms-spin 0.8s linear infinite; flex-shrink: 0; }
        .dms-upload-status-title { font-size: 19px; font-weight: 700; color: #0047bb; margin: 0; }
        .dms-upload-progress-bar { height: 10px; background: #e8e8e8; border-radius: 5px; overflow: hidden; margin-bottom: 14px; box-shadow: inset 0 1px 3px rgba(0, 0, 0, 0.08); }
        #upload-progress-fill { height: 10px; width: 0%; background: linear-gradient(90deg, #0047bb, #0056d2); transition: width 0.3s ease; border-radius: 5px; box-shadow: 0 0 8px rgba(0, 71, 187, 0.3); }
        .dms-upload-progress-text { font-size: 15px; color: #0047bb; font-weight: 700; margin-bottom: 18px; }
        #upload-messages { max-height: 220px; overflow-y: auto; font-size: 12px; color: #555; line-height: 1.7; background: #f9f9f9; padding: 14px; border-radius: 8px; text-align: left; border: 1px solid #e0e0e0; }
        #upload-messages > div { margin-bottom: 8px; animation: slideIn 0.2s ease; padding: 4px 0; }
        #upload-messages > div:last-child { margin-bottom: 0; }
        @media (max-width: 600px) {
          .dms-form-grid { grid-template-columns: 1fr; }
          .dms-upload-status { padding: 28px; }
          .dms-root h3 { font-size: 20px; }
          .dms-buttons { flex-direction: column; }
          .dms-root #btn-submit, .dms-root #btn-close { flex: 1; }
        }
        .dms-form-label-with-indicator { display: flex; align-items: center; gap: 4px; justify-content: flex-start; }
        .dms-required-indicator { color: #d93025; font-size: 15px; display: block; margin-bottom: 7px; }
      </style>
      <div class="dms-root" style="width:720px;max-width:95vw;max-height:calc(100vh - 80px);display:flex;flex-direction:column;overflow:hidden;margin:30px auto;background:#fff;border-radius:4px;box-shadow:0 12px 40px rgba(0,0,0,0.25);position:relative;z-index:10000;">
        <div id="loading-overlay-init" class="dms-loading-overlay">
          <div class="dms-spinner-container">
            <div class="dms-spinner"></div>
            <div class="dms-spinner-text">Loading form...</div>
          </div>
        </div>
        <div id="loading-overlay-submit">
          <div class="dms-upload-status">
            <div class="dms-upload-status-header">
              <div class="dms-upload-spinner"></div>
              <p class="dms-upload-status-title">Uploading files...</p>
            </div>
            <div class="dms-upload-progress-bar">
              <div id="upload-progress-fill"></div>
            </div>
            <div class="dms-upload-progress-text">
              <span id="upload-progress-pct">0%</span>
            </div>
            <div id="upload-messages"></div>
          </div>
        </div>
        <div class="dms-modal-header">
          <h3>Upload Document</h3>
          <button type="button" id="btn-header-close" class="dms-modal-close" aria-label="Close">×</button>
        </div>
        <div id="form-content" class="dms-modal-body">
          <div class="dms-form-grid">
            <div class="dms-form-group">
              <div class="dms-form-label-with-indicator">
                <label>Document Type</label><span class="dms-required-indicator">*</span>
              </div>
              ${selectHtml('f-DocumentType', [], 'Select Document Type')}
            </div>
            <div class="dms-form-group"><label>Service</label>${selectHtml('f-Service', [], 'Select Service', true, true)}</div>
            <div class="dms-form-group">
              <label>Month</label>
              ${selectHtml('f-Month', [], 'Select Month')}
            </div>
            <div class="dms-form-group">
              <div class="dms-form-label-with-indicator">
                <label>Year</label><span class="dms-required-indicator">*</span>
              </div>
              ${selectHtml('f-Year', [], 'Select Year')}
            </div>
            <div class="dms-form-group">
              <div class="dms-form-label-with-indicator">
                <label>Document Visibility</label><span class="dms-required-indicator">*</span>
              </div>
              ${selectHtml('f-DocumentVisibility', [], 'Select Document Visibility')}
            </div>
            <div class="dms-form-group" style="display:none;"><label>Regulatory Flags</label>${selectHtml('f-RegulatoryFlags', [], 'Select Regulatory Flags', false, true)}</div>
            <div class="dms-form-group" style="display:none;"><label>Document Status</label>${selectHtml('f-DocumentStatus', [], 'Select Document Status', false, true)}</div>
            <div class="dms-form-group">
              <div class="dms-form-label-with-indicator">
                <label>Document Source</label>
              </div>
              ${selectHtml('f-DocumentSource', [], 'Select Document Source')}
            </div>
          </div>
          <div class="dms-form-section">
            <div class="dms-form-label-with-indicator">
              <label>Project</label>
            </div>
            <input id="f-Project" type="text" placeholder="Enter project name" />
          </div>
          <div class="dms-form-section">
            <label>Notes</label>
            <textarea id="f-Notes" placeholder="Add any additional notes (optional)"></textarea>
          </div>
          <div class="dms-file-input-wrapper">
            <div class="dms-form-label-with-indicator">
              <label class="dms-file-input-label">Files</label>
              <span class="dms-required-indicator">*</span>
            </div>
            <div class="dms-file-drop-zone" id="file-drop-zone">
              <span class="dms-file-drop-zone-icon">📁</span>
              <p class="dms-file-drop-zone-text">Drag files here or click to select</p>
              <p class="dms-file-drop-zone-hint">Multiple files supported</p>
            </div>
            <input id="f-file" type="file" multiple />
            <div class="dms-file-list" id="file-list"></div>
          </div>
          <div id="msgs"></div>
        </div>
        <div class="dms-modal-footer">
          <button type="button" id="btn-close">× Cancel</button>
          <button type="button" id="btn-submit">Submit</button>
        </div>
      </div>
    `;

    const q = <T extends HTMLElement>(selector: string): T => this._host.querySelector(selector) as T;

    this.$formContent = q<HTMLDivElement>('#form-content');
    this.$loadingOverlay = q<HTMLDivElement>('#loading-overlay-init');
    this.$loadingOverlaySubmit = q<HTMLDivElement>('#loading-overlay-submit');
    this.$uploadProgressFill = q<HTMLDivElement>('#upload-progress-fill');
    this.$uploadProgressPct = q<HTMLSpanElement>('#upload-progress-pct');
    this.$uploadMessages = q<HTMLDivElement>('#upload-messages');

    this.$DocumentType = q<HTMLSelectElement>('#f-DocumentType');
    this.$Service = q<HTMLSelectElement>('#f-Service');
    this.$Month = q<HTMLSelectElement>('#f-Month');
    this.$Year = q<HTMLSelectElement>('#f-Year');
    this.$DocumentVisibility = q<HTMLSelectElement>('#f-DocumentVisibility');
    this.$RegulatoryFlags = q<HTMLSelectElement>('#f-RegulatoryFlags');
    this.$DocumentStatus = q<HTMLSelectElement>('#f-DocumentStatus');
    this.$DocumentSource = q<HTMLSelectElement>('#f-DocumentSource');

    this.$project = q<HTMLInputElement>('#f-Project');
    this.$notes = q<HTMLTextAreaElement>('#f-Notes');
    this.$file = q<HTMLInputElement>('#f-file');
    this.$submit = q<HTMLButtonElement>('#btn-submit');
    this.$close = q<HTMLButtonElement>('#btn-close');
    this.$msgs = q<HTMLDivElement>('#msgs');

    [
      this.$DocumentType,
      this.$Service,
      this.$Month,
      this.$Year,
      this.$DocumentVisibility,
      this.$RegulatoryFlags,
      this.$DocumentStatus,
      this.$DocumentSource
    ].forEach((el) => this._shieldNativeSelect(el));

    setTimeout(() => this.$project?.focus(), 0);
    this.$submit.addEventListener('click', () => {
      this.onSubmitClick().catch(console.error);
    });
    this.$close.addEventListener('click', () => this.close());
    q<HTMLButtonElement>('#btn-header-close')?.addEventListener('click', () => this.close());

    const $fileDropZone = q<HTMLDivElement>('#file-drop-zone');
    const $fileList = q<HTMLDivElement>('#file-list');

    const updateFileList = (): void => {
      $fileList.innerHTML = '';
      this._selectedFiles.forEach((file, index) => {
        const item = document.createElement('div');
        item.className = 'dms-file-item';

        const nameSpan = document.createElement('span');
        nameSpan.className = 'dms-file-item-name';
        nameSpan.title = file.name;
        const iconImg = document.createElement('img');
        iconImg.className = 'dms-file-item-icon';
        iconImg.src = getFileTypeIconUrl(file.name, 16);
        iconImg.alt = '';
        iconImg.setAttribute('aria-hidden', 'true');
        iconImg.width = 16;
        iconImg.height = 16;
        const nameText = document.createElement('span');
        nameText.textContent = file.name;
        nameSpan.appendChild(iconImg);
        nameSpan.appendChild(nameText);

        const removeBtn = document.createElement('button');
        removeBtn.className = 'dms-file-item-remove';
        removeBtn.textContent = '×';
        removeBtn.type = 'button';
        removeBtn.addEventListener('click', (e) => {
          e.preventDefault();
          e.stopPropagation();
          this._selectedFiles.splice(index, 1);
          this._updateFileInput();
          updateFileList();
        });

        item.appendChild(nameSpan);
        item.appendChild(removeBtn);
        $fileList.appendChild(item);
      });
    };

    const mergeFiles = (newFiles: File[]): File[] => {
      const merged = [...this._selectedFiles];
      newFiles.forEach((newFile) => {
        const existingIndex = merged.findIndex((f) => f.name === newFile.name);
        if (existingIndex >= 0) merged[existingIndex] = newFile;
        else merged.push(newFile);
      });
      if (merged.length > MAX_FILES) {
        this.appendMsg(`Maximum ${MAX_FILES} files allowed. Only the first ${MAX_FILES} files will be kept.`);
        return merged.slice(0, MAX_FILES);
      }
      return merged;
    };

    this._updateFileInput = (): void => {
      const dataTransfer = new DataTransfer();
      this._selectedFiles.forEach((file) => {
        dataTransfer.items.add(file);
      });
      this.$file.files = dataTransfer.files;
    };

    let dragCounter = 0;
    $fileDropZone.addEventListener('click', () => this.$file.click());
    $fileDropZone.addEventListener('dragenter', (e) => {
      e.preventDefault();
      e.stopPropagation();
      dragCounter++;
      $fileDropZone.classList.add('drag-over');
    });
    $fileDropZone.addEventListener('dragover', (e) => {
      e.preventDefault();
      e.stopPropagation();
    });
    $fileDropZone.addEventListener('dragleave', (e) => {
      e.preventDefault();
      e.stopPropagation();
      dragCounter--;
      if (dragCounter === 0) $fileDropZone.classList.remove('drag-over');
    });
    $fileDropZone.addEventListener('drop', (e) => {
      e.preventDefault();
      e.stopPropagation();
      dragCounter = 0;
      $fileDropZone.classList.remove('drag-over');
      if (e.dataTransfer?.files && e.dataTransfer.files.length > 0) {
        this._selectedFiles = mergeFiles(Array.from(e.dataTransfer.files));
        this._updateFileInput();
        updateFileList();
      }
    });

    this.$file.addEventListener('change', () => {
      if (this.$file.files) {
        this._selectedFiles = mergeFiles(Array.from(this.$file.files));
        this._updateFileInput();
        updateFileList();
      }
    });

    this.loadAllTermSetOptions()
      .catch((e) => {
        console.warn('Term set load failed; using fallbacks', e);
      })
      .then(() => {
        this.$loadingOverlay.classList.remove('active');
      })
      .catch(console.error);
  }

  private async loadAllTermSetOptions(): Promise<void> {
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
    const preset = this._props.servicePreset;

    const filterDocumentTypes = (list: MmdOption[]): MmdOption[] => {
      if (!preset?.label) return list;
      const filtered = list.filter((dt) => dt.label.startsWith(`${preset.label} :`));
      return filtered.length > 0 ? filtered : list;
    };

    // Dropdown values are static (see OPTIONS in utils/constant) - nothing is loaded from the term store.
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

    try {
      if (preset && preset.label) {
        const ok = selectOptionByLabel(this.$Service, preset.label);
        if (!ok) {
          this.$Service.disabled = false;
        } else if (preset.lock) {
          this.$Service.disabled = true;
        }
      } else {
        this.$Service.disabled = false;
      }
    } catch (e) {
      console.warn('[AA Upload] Failed to apply service preset', e);
    }

    this.$loadingOverlay.style.display = 'none';
  }

  private appendMsg(m: string): void {
    if (this._submitting) {
      const uploadDiv = document.createElement('div');
      uploadDiv.textContent = m;
      this.$uploadMessages.appendChild(uploadDiv);
      this.$uploadMessages.scrollTop = this.$uploadMessages.scrollHeight;
    } else {
      const div = document.createElement('div');
      div.textContent = m;
      this.$msgs.appendChild(div);
      this.$msgs.classList.add('active');
      this.$msgs.scrollTop = this.$msgs.scrollHeight;
    }
  }

  private setProgress(fraction: number): void {
    const pct = Math.max(0, Math.min(1, fraction));
    if (this._submitting) {
      this.$uploadProgressFill.style.width = `${Math.round(pct * 100)}%`;
      this.$uploadProgressPct.textContent = `${Math.round(pct * 100)}%`;
    }
  }

  private getSelectedFromDom(el?: HTMLSelectElement): { Label: string; TermGuid: string; WssId: number } | undefined {
    if (!el) return undefined;
    const guid = el.value?.trim();
    if (!guid) return undefined;
    const label = el.options[el.selectedIndex]?.text?.trim() ?? '';
    return { Label: label, TermGuid: guid, WssId: -1 };
  }

  private disableFormInputs(disabled: boolean): void {
    const inputs = this.$formContent.querySelectorAll('input, select, textarea, button');
    inputs.forEach((input) => {
      if (input.id !== 'btn-submit' && input.id !== 'btn-close') {
        (input as HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement | HTMLButtonElement).disabled = disabled;
      }
    });
  }

  private showError = (msg: string, el: HTMLElement): void => {
    this.$msgs.innerHTML = '';
    this.appendMsg(msg);
    el.focus();
    el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    setTimeout(() => {
      this.$msgs.innerHTML = '';
      this.$msgs.classList.remove('active');
    }, 5000);
  };

  private async onSubmitClick(): Promise<void> {
    const requiredSelects: HTMLSelectElement[] = [this.$DocumentType, this.$Year, this.$DocumentVisibility];
    for (const el of requiredSelects) {
      if (!el.value) {
        this.showError('Please fill in all the mandatory fields.', el);
        return;
      }
    }
    if (this._submitting) return;
    const files = this.$file.files ?? undefined;
    if (!files || files.length === 0) {
      this.$msgs.innerHTML = '';
      this.appendMsg('Please select at least one file.');
      this.$file.focus();
      return;
    }
    if (files.length > MAX_FILES) {
      this.$msgs.innerHTML = '';
      this.appendMsg(`Please select no more than ${MAX_FILES} files at a time.`);
      this.$file.focus();
      return;
    }
    this.$msgs.innerHTML = '';
    this.$msgs.classList.remove('active');
    this._submitting = true;
    this.$submit.disabled = true;
    this.$close.disabled = true;
    this.disableFormInputs(true);
    this.$loadingOverlaySubmit.classList.add('active');
    this.$uploadMessages.innerHTML = '';
    this.$uploadProgressFill.style.width = '0%';
    this.$uploadProgressPct.textContent = '0%';
    try {
      await this.uploadFiles(files);
    } catch (e) {
      console.error(e);
      this.appendMsg('Error: ' + ((e as Error)?.message ?? String(e)));
    } finally {
      this._submitting = false;
      this.$submit.disabled = false;
      this.$close.disabled = false;
      this.disableFormInputs(false);
      this.$loadingOverlaySubmit.classList.remove('active');
    }
  }

  private async uploadFiles(files: FileList): Promise<void> {
    const sp = getSP(this._props.context);
    const folder = sp.web.getFolderByServerRelativePath(this._props.libraryRelativeUrl);
    const sel = (el: HTMLSelectElement | undefined): ReturnType<FormDialogPlain['getSelectedFromDom']> =>
      this.getSelectedFromDom(el);
    const docType = sel(this.$DocumentType);
    const service = sel(this.$Service);
    const month = sel(this.$Month);
    const year = sel(this.$Year);
    const visibility = sel(this.$DocumentVisibility);
    const source = sel(this.$DocumentSource);
    const selections: IMetadataSelection[] = [
      { field: INTERNAL.DocumentType, label: docType?.Label ?? '' },
      { field: INTERNAL.Service, label: service?.Label ?? '' },
      { field: INTERNAL.Month, label: month?.Label ?? '' },
      { field: INTERNAL.Year, label: year?.Label ?? '' },
      { field: INTERNAL.DocumentVisibility, label: visibility?.Label ?? '' },
      { field: INTERNAL.DocumentSource, label: source?.Label ?? '' },
      { field: INTERNAL.Project, label: this.$project?.value?.trim() ?? '' },
      { field: INTERNAL.CustomNotes, label: this.$notes?.value?.trim() ?? '' }
    ].filter((s) => !!s.label);
    const metadata = await buildMetadataValues(sp, this._props.libraryRelativeUrl, selections);
    if (metadata.skipped.length > 0) {
      console.warn('[AA Upload] Values not saved:', metadata.skipped);
      this.appendMsg(`Note: these values could not be saved: ${metadata.skipped.join('; ')}`);
    }
    const currentUser = await sp.web.currentUser();
    const editorClaim = currentUser.Email ? `i:0#.f|membership|${currentUser.Email}` : undefined;
    this.setProgress(0);
    const libUrl = this._props.libraryRelativeUrl.replace(/\/$/, '');
    const fileArr = Array.from(files);
    const totalBytes = fileArr.reduce((acc, f) => acc + f.size, 0) || 1;
    const perFileBytesUploaded: number[] = new Array(fileArr.length).fill(0);
    const updateProgress = (idx: number, bytes: number): void => {
      perFileBytesUploaded[idx] = bytes;
      const uploaded = perFileBytesUploaded.reduce((a, b) => a + b, 0);
      this.setProgress(uploaded / totalBytes);
    };

    const uploadOne = async (f: File, fileIdx: number): Promise<void> => {
      this.appendMsg(`Uploading ${f.name} ...`);
      const { storedName } = await addWithCollisionRename(sp, folder, libUrl, f, (bytes) =>
        updateProgress(fileIdx, bytes)
      );
      const serverPath = `${libUrl}/${storedName}`;
      const spFile = sp.web.getFileByServerRelativePath(serverPath);
      try {
        const item = await spFile.getItem();
        const titleFromName = storedName.replace(/\.[^.]+$/, '');
        const formValues: Array<{ FieldName: string; FieldValue: string }> = [
          { FieldName: INTERNAL.Title, FieldValue: titleFromName }
        ];
        formValues.push(...metadata.values);
        if (editorClaim) {
          formValues.push({
            FieldName: 'Editor',
            FieldValue: JSON.stringify([{ Key: editorClaim }])
          });
        }
        // The file upload has already created the initial document version. Tell
        // SharePoint this is the metadata update for that newly uploaded document
        // so it is included in that version instead of creating another one. The
        // Editor value is required for SharePoint Online to preserve that version.
        const results = await item.validateUpdateListItem(formValues, true);
        const failed = (results || []).filter((r) => (r as { HasException?: boolean }).HasException);
        if (failed.length > 0) {
          const names = failed.map((r) => r.FieldName).join(', ');
          console.warn('[AA Upload] Some metadata fields could not be saved:', failed);
          this.appendMsg(`Uploaded ${storedName}, but these columns could not be set: ${names}`);
        }
        // Checking in a file that is already checked in publishes a second
        // version. Only check in libraries that require an active checkout.
        const fileInfo = (await spFile.select('CheckOutType')()) as { CheckOutType?: number };
        if (fileInfo.CheckOutType !== undefined && fileInfo.CheckOutType !== 0) {
          await spFile.checkin('Metadata updated via command set', 1);
        }
        if (storedName !== f.name) {
          this.appendMsg(`Existing file detected. Saved as "${storedName}" and tagged.`);
        } else {
          this.appendMsg(`Uploaded & tagged ${storedName}`);
        }
      } catch (metaErr) {
        console.warn('Metadata update failed:', metaErr);
        this.appendMsg(`Metadata update failed for ${f.name}`);
      }
      updateProgress(fileIdx, f.size);
    };

    const CONCURRENCY = 3;
    for (let i = 0; i < fileArr.length; i += CONCURRENCY) {
      await Promise.all(fileArr.slice(i, i + CONCURRENCY).map((f, j) => uploadOne(f, i + j)));
    }

    this._props.onCompleted?.();
    this.close();
  }
}
