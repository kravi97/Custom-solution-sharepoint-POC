import type { MmdOption, TermSetsMap } from './type';

/**
 * Historical target-library titles (kept for reference / compatibility).
 * Document Upload and Document Transfer command buttons only activate on
 * CLIENT_DOCUMENT_LIBRARY; metadata columns are ensured on Transfer destinations.
 */
export const TARGET_LIBRARY = {
  titles: [
    'A&A',
    'Document',
    'Documents',
    'Shared Documents',
    'Client Documents',
    'Tax',
    'Permanent',
    'Integra',
    'Uncategorized',
    'Consulting'
  ],
  urlSegments: [
    'AA',
    'Shared Documents',
    'Documents',
    'Document',
    'Tax',
    'Permanent',
    'Integra',
    'Uncategorized',
    'Consulting'
  ]
};

/**
 * Client Documents library: shows Document Transfer (applies metadata when moving
 * files). Uploads use SharePoint's native Create/upload button.
 */
export const CLIENT_DOCUMENT_LIBRARY = {
  titles: ['Document', 'Documents', 'Shared Documents', 'Client Documents'],
  urlSegments: ['Shared Documents', 'Documents', 'Document', 'Client Documents']
};

/** Built-in SharePoint system libraries excluded from the Submit Document destination dropdown. */
export const SYSTEM_LIBRARY_TITLES: ReadonlySet<string> = new Set([
  'style library',
  'site assets',
  'form templates',
  'site pages',
  'preservation hold library',
  'site collection documents',
  'site collection images'
]);

/** Only these 6 destination libraries are shown in the Submit Document dropdown. */
export const ALLOWED_DESTINATION_LIBRARIES: ReadonlySet<string> = new Set([
  'tax',
  'permanent',
  'integra',
  'a&a',
  'uncategorized',
  'consulting'
]);

/** Internal column names in the target library. */
export const INTERNAL = {
  Title: 'Title',
  Project: 'Project',
  CustomNotes: 'CustomNotes',
  DocumentType: 'DocumentType',
  Service: 'Service',
  Month: 'Month',
  Year: 'Year',
  DocumentVisibility: 'DocumentVisibility',
  RegulatoryFlags: 'RegulatoryFlags',
  DocumentStatus: 'DocumentStatus',
  DocumentSource: 'DocumentSource'
};

/** Builds dropdown options from labels. The value of each option is the label itself (no term ids needed). */
const fromLabels = (labels: string[]): MmdOption[] => labels.map((label) => ({ label, guid: label }));

/**
 * Static dropdown values for the upload form (nothing is read from the term store).
 * Values match the client's taxonomy definitions. Document Type lists only the A&A types.
 */
export const OPTIONS: Record<keyof TermSetsMap, MmdOption[]> = {
  DocumentType: fromLabels([
    'Financial Statements',
    'Client Provided Documents',
    'Engagement Letters',
    'Other'
  ]),
  Service: fromLabels(['Tax', 'A&A', 'Integra', 'Permanent', 'Consulting', 'Uncategorized']),
  Month: fromLabels(['1', '2', '3', '4', '5', '6', '7', '8', '9', '10', '11', '12']),
  Year: fromLabels(['2020', '2021', '2022', '2023', '2024', '2025', '2026']),
  DocumentVisibility: fromLabels(['Client', 'Internal']),
  RegulatoryFlags: fromLabels(['Privileged / Confidential']),
  DocumentStatus: fromLabels(['Draft', 'In Review', 'Final', 'Signed']),
  DocumentSource: fromLabels(['Portal (Aiwyn)', 'Suralink', 'Uploaded (to the DMS)', 'SafeSend', 'TaxCaddy', 'Migrated'])
};
