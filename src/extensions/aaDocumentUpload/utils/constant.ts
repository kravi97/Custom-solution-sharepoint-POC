import type { MmdOption, TermSetsMap } from './type';

/**
 * Library this command set is enabled for. The extension is registered for every
 * document library (list template 101) but only activates on the A&A library.
 * A library matches when its title OR the last segment of its URL matches.
 */
export const TARGET_LIBRARY = {
  titles: ['A&A'],
  urlSegments: ['AA']
};

/** Managed-metadata term group(s) searched (in order) for the upload term sets. */
export const TERM_GROUP_CANDIDATES: string[] = ['AiwynConnectGroup', 'AiwynTermGroup'];

export const TERM_CACHE_KEY_PREFIX = 'aa-upload-termstore';

/** Form field -> term set display name. */
export const TERM_SETS: TermSetsMap = {
  DocumentType: 'DocumentTypeTermSet',
  Service: 'ServiceLinesTermSet',
  Month: 'MonthTermSet',
  Year: 'YearTermSet',
  DocumentVisibility: 'DocumentVisibilityTermSet',
  RegulatoryFlags: 'RegulatoryFlagsTermSet',
  DocumentStatus: 'DocumentStatusTermSet',
  DocumentSource: 'DocumentSourceTermSet'
};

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

/** Static fallback options used only when a term set cannot be loaded. */
export const OPTIONS: Record<keyof TermSetsMap, MmdOption[]> = {
  DocumentType: [],
  Service: [],
  Month: [],
  Year: [],
  DocumentVisibility: [],
  RegulatoryFlags: [],
  DocumentStatus: [],
  DocumentSource: []
};
