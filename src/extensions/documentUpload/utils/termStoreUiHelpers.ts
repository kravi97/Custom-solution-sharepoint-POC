import type { MmdOption } from './type';

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function selectOptionByLabel($sel: HTMLSelectElement, label?: string): boolean {
  if (!label) return false;
  const needle = label.trim().toLowerCase();
  const i = Array.from($sel.options).findIndex((o) => (o.text || '').trim().toLowerCase() === needle);
  if (i >= 0) {
    $sel.selectedIndex = i;
    return true;
  }
  return false;
}

export function selectHtml(
  id: string,
  options: MmdOption[] = [],
  placeholder: string = '- select -',
  visibility: boolean = true,
  disabled?: boolean
): string {
  const opts = [
    `<option value="">${escapeHtml(placeholder)}</option>`,
    ...options.map((o) => `<option value="${escapeHtml(o.guid)}">${escapeHtml(o.label)}</option>`)
  ].join('');
  return `<select id="${id}" style="width:100%;padding:0.875rem;margin-bottom:0.5rem; ${
    visibility ? '' : 'display:none;'
  }" ${disabled ? 'disabled' : ''}>${opts}</select>`;
}

export function setSelectOptions(
  $sel: HTMLSelectElement,
  options: MmdOption[],
  placeholder: string = '- select -',
  defaultValue?: string
): void {
  $sel.innerHTML = [
    `<option value="">${escapeHtml(placeholder)}</option>`,
    ...options.map((o) => `<option value="${escapeHtml(o.guid)}">${escapeHtml(o.label)}</option>`)
  ].join('');
  if (defaultValue) {
    const match = options.find(
      (o) => o.label.trim().toLowerCase() === defaultValue.trim().toLowerCase() || o.guid === defaultValue
    );

    if (match) {
      $sel.value = match.guid;
    }
  }
}
