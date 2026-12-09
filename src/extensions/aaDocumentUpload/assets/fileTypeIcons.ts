/**
 * Uses the same Fluent / SharePoint Online item-type icon CDN as the library view
 * (green X for Excel, orange P for PowerPoint, globe for HTML, etc.).
 */
const ICON_BASE =
  'https://res-1.cdn.office.net/files/fabric-cdn-prod_20230815.002/assets/item-types';

/** Extension -> Fluent item-type icon name (matches SharePoint document library). */
const EXT_TO_ICON: Record<string, string> = {
  // Excel
  xlsx: 'xlsx',
  xlsm: 'xlsx',
  xlsb: 'xlsx',
  xls: 'xls',
  csv: 'csv',
  // Word
  docx: 'docx',
  docm: 'docx',
  doc: 'doc',
  rtf: 'rtf',
  // PowerPoint
  pptx: 'pptx',
  pptm: 'pptx',
  ppsx: 'pptx',
  ppt: 'ppt',
  // PDF / text
  pdf: 'pdf',
  txt: 'txt',
  md: 'txt',
  log: 'txt',
  // Images
  png: 'photo',
  jpg: 'photo',
  jpeg: 'photo',
  gif: 'photo',
  bmp: 'photo',
  webp: 'photo',
  svg: 'photo',
  // Web / code
  html: 'html',
  htm: 'html',
  css: 'code',
  js: 'code',
  json: 'code',
  xml: 'code',
  // Archives
  zip: 'zip',
  rar: 'zip',
  '7z': 'zip',
  // Media
  mp3: 'audio',
  wav: 'audio',
  mp4: 'video',
  mov: 'video',
  avi: 'video',
  wmv: 'video'
};

/**
 * Returns a SharePoint/Fluent file-type icon URL for the given filename.
 * Size 16 matches the document library list view icons.
 */
export function getFileTypeIconUrl(fileName: string, size: 16 | 20 | 24 | 32 | 40 | 48 | 64 | 96 = 16): string {
  const ext = (fileName.split('.').pop() || '').trim().toLowerCase();
  const iconName = EXT_TO_ICON[ext] || 'genericfile';
  return `${ICON_BASE}/${size}/${iconName}.svg`;
}
