import type { ListViewCommandSetContext } from '@microsoft/sp-listview-extensibility';

export type MmdOption = { label: string; guid: string };

export type TermSetFieldName =
  | 'DocumentType'
  | 'Service'
  | 'Month'
  | 'Year'
  | 'DocumentVisibility'
  | 'RegulatoryFlags'
  | 'DocumentStatus'
  | 'DocumentSource';

export type TermSetsMap = Record<TermSetFieldName, string>;

export interface IServicePreset {
  label?: string;
  lock?: boolean;
}

export interface IFormDialogPlainProps {
  context: ListViewCommandSetContext;
  libraryRelativeUrl: string;
  onCompleted?: () => void;
  servicePreset?: IServicePreset;
}
