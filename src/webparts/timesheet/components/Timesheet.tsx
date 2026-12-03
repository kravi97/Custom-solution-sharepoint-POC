import * as React from 'react';
import {
  DatePicker,
  DayOfWeek,
  defaultDatePickerStrings,
  PrimaryButton,
  DefaultButton,
  TextField,
  Spinner,
  SpinnerSize,
  Label,
  DetailsList,
  DetailsListLayoutMode,
  SelectionMode,
  IColumn,
  IDetailsHeaderProps,
  DetailsHeader,
  IRenderFunction
} from '@fluentui/react';
import styles from './Timesheet.module.scss';
import type { ITimesheetProps } from './ITimesheetProps';
import type { ITimesheetListItem } from '../services/TimesheetService';

type SortField = 'WorkDate' | 'Hours' | 'Project' | 'Title' | 'Created';

export interface ITimesheetState {
  workDate: Date | undefined;
  hours: string;
  project: string;
  notes: string;
  submitting: boolean;
  message: string;
  messageType: 'success' | 'error' | '';
  entries: ITimesheetListItem[];
  loadingEntries: boolean;
  filterText: string;
  sortField: SortField;
  sortDesc: boolean;
  fieldErrors: {
    workDate?: string;
    hours?: string;
    project?: string;
  };
}

export default class Timesheet extends React.Component<ITimesheetProps, ITimesheetState> {
  private _columns: IColumn[];

  public constructor(props: ITimesheetProps) {
    super(props);

    this.state = {
      workDate: new Date(),
      hours: '',
      project: '',
      notes: '',
      submitting: false,
      message: '',
      messageType: '',
      entries: [],
      loadingEntries: true,
      filterText: '',
      sortField: 'WorkDate',
      sortDesc: true,
      fieldErrors: {}
    };

    this._columns = [
      {
        key: 'WorkDate',
        name: 'Date',
        fieldName: 'WorkDate',
        minWidth: 110,
        maxWidth: 140,
        isResizable: true,
        isSorted: true,
        isSortedDescending: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: ITimesheetListItem) => this._formatDate(item.WorkDate)
      },
      {
        key: 'Hours',
        name: 'Hours',
        fieldName: 'Hours',
        minWidth: 70,
        maxWidth: 90,
        isResizable: true,
        onColumnClick: this._onColumnClick
      },
      {
        key: 'Project',
        name: 'Project',
        fieldName: 'Project',
        minWidth: 140,
        maxWidth: 220,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: ITimesheetListItem) => item.Project || item.Title
      },
      {
        key: 'Title',
        name: 'Notes',
        fieldName: 'Title',
        minWidth: 180,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: ITimesheetListItem) => this._notesFromTitle(item)
      },
      {
        key: 'Created',
        name: 'Submitted',
        fieldName: 'Created',
        minWidth: 120,
        maxWidth: 160,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: ITimesheetListItem) => this._formatDateTime(item.Created)
      }
    ];
  }

  public componentDidMount(): void {
    this._loadEntries().catch(() => {
      // handled in _loadEntries
    });
  }

  public render(): React.ReactElement<ITimesheetProps> {
    const {
      workDate,
      hours,
      project,
      notes,
      submitting,
      message,
      messageType,
      entries,
      loadingEntries,
      filterText,
      fieldErrors
    } = this.state;

    const columns = this._columnsWithSortState();
    const rows = this._getFilteredSortedEntries();

    return (
      <section className={styles.timesheet}>
        <div className={styles.header}>
          <h2>Timesheet</h2>
          <p>Hello, {this.props.userDisplayName}. Submit your work hours below.</p>
        </div>

        <div className={styles.formPanel}>
          <div className={styles.field}>
            <Label required>Date</Label>
            <DatePicker
              firstDayOfWeek={DayOfWeek.Monday}
              strings={defaultDatePickerStrings}
              placeholder="Select a date"
              ariaLabel="Work date"
              value={workDate}
              onSelectDate={this._onDateChange}
              disabled={submitting}
            />
            {fieldErrors.workDate && (
              <span role="alert" className={styles.error}>{fieldErrors.workDate}</span>
            )}
          </div>

          <div className={styles.field}>
            <TextField
              label="Hours"
              required
              type="number"
              min={0.25}
              max={24}
              step={0.25}
              value={hours}
              onChange={this._onHoursChange}
              errorMessage={fieldErrors.hours}
              disabled={submitting}
              placeholder="e.g. 8"
            />
          </div>

          <div className={styles.field}>
            <TextField
              label="Project"
              required
              value={project}
              onChange={this._onProjectChange}
              errorMessage={fieldErrors.project}
              disabled={submitting}
              placeholder="Project or task name"
              maxLength={255}
            />
          </div>

          <div className={styles.field}>
            <TextField
              label="Notes"
              multiline
              rows={3}
              value={notes}
              onChange={this._onNotesChange}
              disabled={submitting}
              placeholder="Optional notes"
              maxLength={2000}
            />
          </div>

          <div className={styles.actions}>
            <PrimaryButton
              text="Submit timesheet"
              onClick={this._onSubmit}
              disabled={submitting}
            />
            <DefaultButton
              text="Clear"
              onClick={this._onClear}
              disabled={submitting}
            />
            {submitting && <Spinner size={SpinnerSize.small} label="Saving..." />}
          </div>

          {message && (
            <div
              className={`${styles.message} ${messageType === 'success' ? styles.success : styles.error}`}
              role="status"
            >
              {message}
            </div>
          )}
        </div>

        <div className={styles.entries}>
          <h3>Timesheet entries</h3>

          <div className={styles.toolbar}>
            <div className={styles.filterField}>
              <TextField
                label="Filter"
                placeholder="Filter by project, notes, date..."
                value={filterText}
                onChange={this._onFilterChange}
                disabled={loadingEntries}
              />
            </div>
            <DefaultButton
              text="Refresh"
              onClick={this._onRefresh}
              disabled={loadingEntries}
            />
          </div>

          {loadingEntries && <Spinner size={SpinnerSize.small} label="Loading entries..." />}

          {!loadingEntries && entries.length === 0 && (
            <p className={styles.empty}>No timesheet entries yet.</p>
          )}

          {!loadingEntries && entries.length > 0 && rows.length === 0 && (
            <p className={styles.empty}>No entries match the filter.</p>
          )}

          {!loadingEntries && rows.length > 0 && (
            <>
              <div className={styles.tableWrap}>
                <DetailsList
                  items={rows}
                  columns={columns}
                  setKey="timesheet-entries"
                  layoutMode={DetailsListLayoutMode.justified}
                  selectionMode={SelectionMode.none}
                  isHeaderVisible={true}
                  onRenderDetailsHeader={this._onRenderDetailsHeader}
                />
              </div>
              <p className={styles.summary}>
                Showing {rows.length} of {entries.length} entries. Click a column header to sort.
              </p>
            </>
          )}
        </div>
      </section>
    );
  }

  private _onRenderDetailsHeader: IRenderFunction<IDetailsHeaderProps> = (props, defaultRender) => {
    if (!props || !defaultRender) {
      return null;
    }

    return (
      <DetailsHeader
        {...props}
        styles={{
          root: {
            paddingTop: 0
          }
        }}
      />
    );
  };

  private _columnsWithSortState = (): IColumn[] => {
    const { sortField, sortDesc } = this.state;
    return this._columns.map(column => ({
      ...column,
      isSorted: column.key === sortField,
      isSortedDescending: column.key === sortField ? sortDesc : undefined
    }));
  };

  private _getFilteredSortedEntries = (): ITimesheetListItem[] => {
    const { entries, filterText, sortField, sortDesc } = this.state;
    const query = filterText.trim().toLowerCase();

    let rows = entries.slice();

    if (query) {
      rows = rows.filter(item => {
        const haystack = [
          item.Project || '',
          item.Title || '',
          String(item.Hours ?? ''),
          this._formatDate(item.WorkDate),
          this._formatDateTime(item.Created),
          this._notesFromTitle(item)
        ].join(' ').toLowerCase();
        return haystack.indexOf(query) >= 0;
      });
    }

    rows.sort((a, b) => {
      const left = this._sortValue(a, sortField);
      const right = this._sortValue(b, sortField);

      let result = 0;
      if (typeof left === 'number' && typeof right === 'number') {
        result = left - right;
      } else {
        result = String(left).localeCompare(String(right), undefined, { sensitivity: 'base' });
      }

      return sortDesc ? -result : result;
    });

    return rows;
  };

  private _sortValue = (item: ITimesheetListItem, field: SortField): string | number => {
    switch (field) {
      case 'Hours':
        return Number(item.Hours) || 0;
      case 'WorkDate':
        return new Date(item.WorkDate).getTime() || 0;
      case 'Created':
        return new Date(item.Created).getTime() || 0;
      case 'Project':
        return item.Project || item.Title || '';
      case 'Title':
        return this._notesFromTitle(item);
      default:
        return '';
    }
  };

  private _notesFromTitle = (item: ITimesheetListItem): string => {
    if (!item.Title) {
      return '';
    }
    if (item.Project && item.Title === item.Project) {
      return '';
    }
    if (item.Project && item.Title.indexOf(`${item.Project} - `) === 0) {
      return item.Title.substring(item.Project.length + 3);
    }
    return item.Title;
  };

  private _onColumnClick = (_ev: React.MouseEvent<HTMLElement>, column: IColumn): void => {
    const field = column.key as SortField;
    this.setState(prev => ({
      sortField: field,
      sortDesc: prev.sortField === field ? !prev.sortDesc : false
    }));
  };

  private _onFilterChange = (
    _event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue?: string
  ): void => {
    this.setState({ filterText: newValue || '' });
  };

  private _onRefresh = (): void => {
    this._loadEntries().catch(() => {
      // handled in _loadEntries
    });
  };

  private _onDateChange = (date: Date | null | undefined): void => {
    this.setState({
      workDate: date || undefined,
      fieldErrors: { ...this.state.fieldErrors, workDate: undefined },
      message: '',
      messageType: ''
    });
  };

  private _onHoursChange = (
    _event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue?: string
  ): void => {
    this.setState({
      hours: newValue || '',
      fieldErrors: { ...this.state.fieldErrors, hours: undefined },
      message: '',
      messageType: ''
    });
  };

  private _onProjectChange = (
    _event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue?: string
  ): void => {
    this.setState({
      project: newValue || '',
      fieldErrors: { ...this.state.fieldErrors, project: undefined },
      message: '',
      messageType: ''
    });
  };

  private _onNotesChange = (
    _event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue?: string
  ): void => {
    this.setState({
      notes: newValue || '',
      message: '',
      messageType: ''
    });
  };

  private _onClear = (): void => {
    this.setState({
      workDate: new Date(),
      hours: '',
      project: '',
      notes: '',
      fieldErrors: {},
      message: '',
      messageType: ''
    });
  };

  private _validate = (): boolean => {
    const { workDate, hours, project } = this.state;
    const fieldErrors: ITimesheetState['fieldErrors'] = {};

    if (!workDate) {
      fieldErrors.workDate = 'Date is required.';
    }

    const hoursValue = Number(hours);
    if (!hours || Number.isNaN(hoursValue)) {
      fieldErrors.hours = 'Hours is required.';
    } else if (hoursValue <= 0 || hoursValue > 24) {
      fieldErrors.hours = 'Hours must be greater than 0 and at most 24.';
    }

    if (!project.trim()) {
      fieldErrors.project = 'Project is required.';
    }

    this.setState({ fieldErrors });
    return Object.keys(fieldErrors).length === 0;
  };

  private _onSubmit = async (): Promise<void> => {
    if (!this._validate() || !this.state.workDate) {
      return;
    }

    this.setState({ submitting: true, message: '', messageType: '' });

    try {
      await this.props.timesheetService.createEntry({
        workDate: this.state.workDate,
        hours: Number(this.state.hours),
        project: this.state.project.trim(),
        notes: this.state.notes.trim()
      });

      this.setState({
        workDate: new Date(),
        hours: '',
        project: '',
        notes: '',
        fieldErrors: {},
        submitting: false,
        message: 'Timesheet saved successfully.',
        messageType: 'success'
      });

      await this._loadEntries();
    } catch (error) {
      const errMessage = error instanceof Error ? error.message : 'Failed to save timesheet.';
      this.setState({
        submitting: false,
        message: errMessage,
        messageType: 'error'
      });
    }
  };

  private _loadEntries = async (): Promise<void> => {
    this.setState({ loadingEntries: true });

    try {
      const entries = await this.props.timesheetService.getEntries(100);
      this.setState({ entries, loadingEntries: false });
    } catch {
      this.setState({
        entries: [],
        loadingEntries: false
      });
    }
  };

  private _formatDate = (value: string): string => {
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) {
      return value || '';
    }

    return date.toLocaleDateString(undefined, {
      year: 'numeric',
      month: 'short',
      day: 'numeric'
    });
  };

  private _formatDateTime = (value: string): string => {
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) {
      return value || '';
    }

    return date.toLocaleString(undefined, {
      year: 'numeric',
      month: 'short',
      day: 'numeric',
      hour: '2-digit',
      minute: '2-digit'
    });
  };
}
