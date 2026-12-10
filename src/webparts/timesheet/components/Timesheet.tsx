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
  IRenderFunction,
  Icon,
  Modal,
  Dropdown,
  IDropdownOption,
  IButtonStyles,
  mergeStyleSets
} from '@fluentui/react';
import styles from './Timesheet.module.scss';
import type { ITimesheetProps } from './ITimesheetProps';
import type { ITimesheetListItem } from '../services/TimesheetService';

type SortField = 'WorkDate' | 'Hours' | 'Project' | 'Title' | 'Created';

interface IProjectStat {
  name: string;
  hours: number;
  color: string;
  soft: string;
}

const PROJECT_COLORS: Array<{ color: string; soft: string }> = [
  { color: '#0d9488', soft: '#ccfbf1' },
  { color: '#ea580c', soft: '#ffedd5' },
  { color: '#4f46e5', soft: '#eef2ff' },
  { color: '#db2777', soft: '#fce7f3' },
  { color: '#0891b2', soft: '#cffafe' },
  { color: '#2563eb', soft: '#dbeafe' },
  { color: '#7c3aed', soft: '#ede9fe' }
];

const ALL_PROJECTS_KEY = '__all_projects__';
const ALL_MONTHS_KEY = '__all_months__';

// Inline Fluent styles (Modal portals outside CSS-module parent scope).
const primaryButtonStyles: IButtonStyles = {
  root: {
    backgroundColor: '#4f46e5',
    borderColor: '#4f46e5',
    color: '#ffffff',
    borderRadius: 10,
    height: 40,
    minHeight: 40,
    padding: '0 16px',
    selectors: {
      ':hover': {
        backgroundColor: '#4338ca',
        borderColor: '#4338ca',
        color: '#ffffff'
      },
      ':active': {
        backgroundColor: '#3730a3',
        borderColor: '#3730a3',
        color: '#ffffff'
      }
    }
  },
  rootHovered: {
    backgroundColor: '#4338ca',
    borderColor: '#4338ca',
    color: '#ffffff'
  },
  rootPressed: {
    backgroundColor: '#3730a3',
    borderColor: '#3730a3',
    color: '#ffffff'
  },
  rootDisabled: {
    backgroundColor: '#a5b4fc',
    borderColor: '#a5b4fc',
    color: '#ffffff'
  },
  label: {
    color: '#ffffff',
    fontWeight: 600
  },
  icon: {
    color: '#ffffff'
  },
  flexContainer: {
    color: '#ffffff'
  }
};

/** Shared footprint so Submit / Clear / Cancel in the modal are identical in size. */
const MODAL_BUTTON_SIZE = {
  borderRadius: 3,
  height: 30,
  minHeight: 30,
  minWidth: 96,
  padding: '0 14px',
  boxSizing: 'border-box' as const
};

/** Matches Transfer Documents modal primary action. */
const modalPrimaryButtonStyles: IButtonStyles = {
  root: {
    ...MODAL_BUTTON_SIZE,
    backgroundColor: '#0f4c9c',
    borderColor: '#0f4c9c',
    color: '#ffffff'
  },
  rootHovered: {
    backgroundColor: '#0a3a7a',
    borderColor: '#0a3a7a',
    color: '#ffffff'
  },
  rootPressed: {
    backgroundColor: '#083064',
    borderColor: '#083064',
    color: '#ffffff'
  },
  rootDisabled: {
    backgroundColor: '#0f4c9c',
    borderColor: '#0f4c9c',
    color: '#ffffff',
    opacity: 0.5
  },
  label: {
    color: '#ffffff',
    fontWeight: 600,
    fontSize: 12
  },
  flexContainer: {
    color: '#ffffff',
    justifyContent: 'center'
  }
};

const secondaryButtonStyles: IButtonStyles = {
  root: {
    ...MODAL_BUTTON_SIZE,
    border: '1px solid #8a8886',
    backgroundColor: '#ffffff',
    color: '#242424'
  },
  rootHovered: {
    backgroundColor: '#f3f2f1',
    borderColor: '#605e5c',
    color: '#242424'
  },
  rootPressed: {
    backgroundColor: '#edebe9',
    borderColor: '#605e5c',
    color: '#201f1e'
  },
  rootDisabled: {
    backgroundColor: '#f3f2f1',
    borderColor: '#e1dfdd',
    color: '#a19f9d'
  },
  label: {
    fontWeight: 600,
    fontSize: 12
  },
  flexContainer: {
    justifyContent: 'center'
  }
};

/** Header / footer chrome copied from Transfer Documents (.sdoc-modal-*). */
const modalStyles = mergeStyleSets({
  container: {
    display: 'flex',
    flexFlow: 'column nowrap',
    alignItems: 'stretch',
    width: 'min(520px, 92vw)',
    maxHeight: '90vh',
    height: 'auto',
    borderRadius: 12,
    overflow: 'hidden',
    background: '#ffffff',
    boxShadow: '0 14px 44px rgba(0, 0, 0, 0.28)',
    fontFamily: '"Segoe UI", -apple-system, BlinkMacSystemFont, Roboto, sans-serif'
  },
  shell: {
    display: 'flex',
    flexFlow: 'column nowrap',
    flex: '1 1 auto',
    minHeight: 0,
    maxHeight: '90vh',
    overflow: 'hidden'
  },
  header: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    padding: '18px 24px',
    background: '#f5f5f4',
    borderBottom: '1px solid #e5e7eb',
    flex: '0 0 auto',
    flexShrink: 0
  },
  title: {
    margin: 0,
    fontSize: 20,
    fontWeight: 700,
    color: '#1f2937',
    letterSpacing: '-0.2px'
  },
  closeButton: {
    boxSizing: 'border-box',
    width: 28,
    height: 28,
    minWidth: 28,
    minHeight: 28,
    margin: 0,
    padding: 0,
    display: 'inline-flex',
    alignItems: 'center',
    justifyContent: 'center',
    flex: '0 0 auto',
    background: 'transparent',
    border: 'none',
    color: '#4b5563',
    fontSize: 20,
    lineHeight: 1,
    cursor: 'pointer',
    borderRadius: 4,
    fontFamily: 'inherit',
    selectors: {
      ':hover': {
        background: '#e5e7eb',
        color: '#111827'
      },
      ':focus': {
        outline: 'none',
        background: '#e5e7eb',
        color: '#111827'
      },
      ':focus-visible': {
        outline: '2px solid #0047bb',
        outlineOffset: 1
      },
      ':disabled': {
        opacity: 0.5,
        cursor: 'not-allowed'
      }
    }
  },
  body: {
    padding: '20px 24px',
    overflowX: 'hidden',
    overflowY: 'auto',
    background: '#ffffff',
    flex: '1 1 auto',
    minHeight: 0,
    WebkitOverflowScrolling: 'touch'
  },
  footer: {
    display: 'flex',
    justifyContent: 'flex-end',
    alignItems: 'center',
    gap: 8,
    margin: 0,
    padding: '10px 24px',
    background: '#f5f5f4',
    borderTop: '1px solid #e5e7eb',
    flex: '0 0 auto',
    flexShrink: 0
  }
});

export interface ITimesheetState {
  showForm: boolean;
  workDate: Date | undefined;
  hours: string;
  project: string;
  notes: string;
  submitting: boolean;
  message: string;
  messageType: 'success' | 'error' | '';
  entries: ITimesheetListItem[];
  loadingEntries: boolean;
  loadError: string;
  pageMessage: string;
  filterText: string;
  projectFilter: string;
  monthFilter: string;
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
  private _pageMessageTimer: number | undefined;

  public constructor(props: ITimesheetProps) {
    super(props);

    this.state = {
      showForm: false,
      workDate: new Date(),
      hours: '',
      project: '',
      notes: '',
      submitting: false,
      message: '',
      messageType: '',
      entries: [],
      loadingEntries: true,
      loadError: '',
      pageMessage: '',
      filterText: '',
      projectFilter: ALL_PROJECTS_KEY,
      monthFilter: ALL_MONTHS_KEY,
      sortField: 'WorkDate',
      sortDesc: true,
      fieldErrors: {}
    };

    this._columns = [
      {
        key: 'WorkDate',
        name: 'Date',
        fieldName: 'WorkDate',
        minWidth: 120,
        maxWidth: 150,
        isResizable: true,
        isSorted: true,
        isSortedDescending: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: ITimesheetListItem) => this._renderWorkDate(item.WorkDate)
      },
      {
        key: 'Hours',
        name: 'Hours',
        fieldName: 'Hours',
        minWidth: 100,
        maxWidth: 130,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: ITimesheetListItem) => this._renderHours(item.Hours)
      },
      {
        key: 'Project',
        name: 'Project',
        fieldName: 'Project',
        minWidth: 140,
        maxWidth: 200,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: ITimesheetListItem) => this._renderProjectPill(item.Project || item.Title || '')
      },
      {
        key: 'Title',
        name: 'Notes',
        fieldName: 'Title',
        minWidth: 180,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: ITimesheetListItem) => {
          const notes = this._notesFromTitle(item);
          return notes ? notes : <span className={styles.mutedDash}>-</span>;
        }
      },
      {
        key: 'Created',
        name: 'Submitted',
        fieldName: 'Created',
        minWidth: 140,
        maxWidth: 180,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: ITimesheetListItem) => (
          <span className={styles.submittedCell}>
            <Icon iconName="CompletedSolid" className={styles.submittedIcon} />
            {this._formatDate(item.Created)}
          </span>
        )
      }
    ];
  }

  public componentDidMount(): void {
    this._hideSharePointPageTitle();
    this._loadEntries().catch(() => {
      // handled in _loadEntries
    });
  }

  public componentWillUnmount(): void {
    this._clearPageMessageTimer();
    this._restoreSharePointPageTitle();
  }

  /** Hides the SharePoint page "Timesheet" title so only the web part header remains. */
  private _hideSharePointPageTitle(): void {
    document.getElementById('aa-timesheet-hide-page-title')?.remove();
    if (document.getElementById('timesheet-hide-page-title')) return;
    const style = document.createElement('style');
    style.id = 'timesheet-hide-page-title';
    style.textContent = `
      [data-automation-id="pageHeader"],
      [data-automation-id="titleRegion"],
      div[data-sp-feature-tag="Title region"],
      .CanvasZone > .CanvasSection > .ControlZone[data-automation-id="CanvasControl"]:has([data-automation-id="TitleTextId"]),
      .ControlZone:has(#TitleTextId),
      #spPageCanvasContent [id^="TitleTextId"] {
        display: none !important;
      }
      /* Reduce empty gap left by the hidden page title */
      #spPageCanvasContent .CanvasZone:first-of-type {
        margin-top: 0 !important;
        padding-top: 0 !important;
      }
    `;
    document.head.appendChild(style);
  }

  private _restoreSharePointPageTitle(): void {
    document.getElementById('timesheet-hide-page-title')?.remove();
    document.getElementById('aa-timesheet-hide-page-title')?.remove();
  }

  public render(): React.ReactElement<ITimesheetProps> {
    const {
      showForm,
      workDate,
      hours,
      project,
      notes,
      submitting,
      message,
      messageType,
      entries,
      loadingEntries,
      loadError,
      pageMessage,
      filterText,
      projectFilter,
      monthFilter,
      fieldErrors
    } = this.state;

    const columns = this._columnsWithSortState();
    const rows = this._getFilteredSortedEntries();
    const stats = this._getStats(entries);
    const filteredTotalHours = rows.reduce((sum, item) => sum + (Number(item.Hours) || 0), 0);
    const siteLabel = (this.props.siteTitle || '').trim() || 'this site';
    const projectOptions: IDropdownOption[] = [
      { key: ALL_PROJECTS_KEY, text: 'All projects' },
      ...stats.projectNames.map((name) => ({ key: name, text: name }))
    ];
    const monthOptions = this._getMonthOptions(entries);
    const safeMonthFilter =
      monthOptions.some((opt) => String(opt.key) === monthFilter) ? monthFilter : ALL_MONTHS_KEY;
    const safeProjectFilter =
      projectOptions.some((opt) => String(opt.key) === projectFilter)
        ? projectFilter
        : ALL_PROJECTS_KEY;

    return (
      <section className={styles.timesheet}>
        <div className={styles.header}>
          <div>
            <h2>Timesheet</h2>
            <p>Log, review and track hours across projects for {siteLabel}</p>
          </div>
          <div className={styles.headerActions}>
            <PrimaryButton
              text="Add timesheet"
              iconProps={{ iconName: 'Add' }}
              onClick={this._openForm}
              styles={primaryButtonStyles}
            />
          </div>
        </div>

        {pageMessage && (
          <div className={`${styles.message} ${styles.success}`} role="status">
            {pageMessage}
          </div>
        )}

        {loadError && (
          <div className={`${styles.message} ${styles.error}`} role="alert">
            {loadError}
          </div>
        )}

        <div className={styles.statsRow}>
          <div className={styles.statCard}>
            <div className={styles.statCardTop}>
              <div>
                <p className={styles.statLabel}>Total hours</p>
                <p className={styles.statValue}>{this._formatHours(stats.totalHours)}</p>
                <p className={styles.statSub}>
                  {stats.latestDateLabel ? `Latest on ${stats.latestDateLabel}` : 'No entries yet'}
                </p>
              </div>
              <span className={`${styles.statIcon} ${styles.statIconBlue}`} aria-hidden="true">
                <Icon iconName="Clock" />
              </span>
            </div>
          </div>

          <div className={styles.statCard}>
            <div className={styles.statCardTop}>
              <div>
                <p className={styles.statLabel}>Entries</p>
                <p className={styles.statValue}>{stats.entryCount}</p>
                <p className={styles.statSub}>
                  {stats.entryCount === 0
                    ? 'Nothing submitted yet'
                    : `All ${stats.entryCount} submitted`}
                </p>
              </div>
              <span className={`${styles.statIcon} ${styles.statIconGreen}`} aria-hidden="true">
                <Icon iconName="BulletedList2" />
              </span>
            </div>
            <div className={styles.statProgress} aria-hidden="true">
              <div
                className={styles.statProgressFill}
                style={{ width: stats.entryCount > 0 ? '100%' : '0%' }}
              />
            </div>
          </div>

          <div className={styles.statCard}>
            <div className={styles.statCardTop}>
              <div>
                <p className={styles.statLabel}>Projects</p>
                <p className={styles.statValue}>{stats.projectCount}</p>
                {stats.projects.length === 0 ? (
                  <p className={styles.statSub}>No projects yet</p>
                ) : (
                  <div
                    className={styles.projectNameList}
                    title={stats.projectNames.join(', ')}
                  >
                    {stats.projects.slice(0, 4).map((projectStat) => (
                      <span key={projectStat.name} className={styles.projectNameItem}>
                        <span
                          className={styles.projectDot}
                          style={{ background: projectStat.color }}
                          aria-hidden="true"
                        />
                        <span className={styles.projectNameText}>{projectStat.name}</span>
                      </span>
                    ))}
                    {stats.projects.length > 4 && (
                      <span className={styles.projectNameMore}>
                        +{stats.projects.length - 4} more
                      </span>
                    )}
                  </div>
                )}
              </div>
              <span className={`${styles.statIcon} ${styles.statIconIndigo}`} aria-hidden="true">
                <Icon iconName="FabricFolder" />
              </span>
            </div>
          </div>

          <div className={`${styles.statCard} ${styles.statCardWide}`}>
            <div className={styles.statCardTop}>
              <div>
                <p className={styles.statLabel}>Hours by project</p>
                <p className={styles.statValue}>{this._formatHours(stats.totalHours)} total</p>
              </div>
              <span className={`${styles.statIcon} ${styles.statIconIndigo}`} aria-hidden="true">
                <Icon iconName="BarChart4" />
              </span>
            </div>
            <div className={styles.projectBars} aria-hidden={true}>
              {stats.projects.map((projectStat) => (
                <div
                  key={projectStat.name}
                  className={styles.projectBarSeg}
                  style={{
                    width: `${Math.max(
                      4,
                      (projectStat.hours / Math.max(stats.totalHours, 1)) * 100
                    )}%`,
                    background: projectStat.color
                  }}
                  title={`${projectStat.name}: ${this._formatHours(projectStat.hours)}`}
                />
              ))}
            </div>
            <div className={styles.projectLegend}>
              {stats.projects.map((projectStat) => (
                <span key={projectStat.name} className={styles.legendItem}>
                  <span className={styles.legendDot} style={{ background: projectStat.color }} />
                  {projectStat.name} {this._formatHours(projectStat.hours)}
                </span>
              ))}
              {stats.projects.length === 0 && <span>No project split yet</span>}
            </div>
          </div>
        </div>

        <Modal
          isOpen={showForm}
          onDismiss={this._closeForm}
          isBlocking={submitting}
          containerClassName={modalStyles.container}
          styles={{
            main: {
              zIndex: 1000001,
              display: 'flex',
              flexFlow: 'column nowrap',
              maxHeight: '90vh',
              padding: 0,
              overflow: 'hidden'
            },
            scrollableContent: {
              display: 'flex',
              flexFlow: 'column nowrap',
              flexGrow: 1,
              minHeight: 0,
              overflow: 'hidden',
              maxHeight: '90vh'
            }
          }}
          layerProps={{ eventBubblingEnabled: true }}
        >
          <div className={modalStyles.shell}>
          <div className={modalStyles.header}>
            <h2 className={modalStyles.title}>Add Timesheet</h2>
            <button
              type="button"
              className={modalStyles.closeButton}
              aria-label="Close timesheet form"
              onClick={this._closeForm}
              disabled={submitting}
            >
              ×
            </button>
          </div>

          <div className={modalStyles.body}>
            <div className={styles.field}>
              <Label required>Date</Label>
              <DatePicker
                firstDayOfWeek={DayOfWeek.Monday}
                strings={defaultDatePickerStrings}
                placeholder="Select a date"
                ariaLabel="Work date"
                value={workDate}
                onSelectDate={this._onDateChange}
                formatDate={this._formatPickerDate}
                disabled={submitting}
                allowTextInput={false}
                calloutProps={{
                  doNotLayer: false,
                  styles: { root: { zIndex: 1000005 } }
                }}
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

            {message && (
              <div
                className={`${styles.message} ${messageType === 'success' ? styles.success : styles.error}`}
                role="status"
              >
                {message}
              </div>
            )}
          </div>

          <div className={modalStyles.footer}>
            <DefaultButton
              text="Clear"
              onClick={this._onClear}
              disabled={submitting}
              styles={secondaryButtonStyles}
            />
            <DefaultButton
              text="Cancel"
              onClick={this._closeForm}
              disabled={submitting}
              styles={secondaryButtonStyles}
            />
            <PrimaryButton
              text="Submit"
              onClick={this._onSubmit}
              disabled={submitting}
              styles={modalPrimaryButtonStyles}
            />
            {submitting && <Spinner size={SpinnerSize.small} label="Saving..." />}
          </div>
          </div>
        </Modal>

        <div className={styles.entriesCard}>
          <div className={styles.entriesHeader}>
            <div className={styles.entriesTitle}>
              <h3>Timesheet entries</h3>
              <span className={styles.countBadge}>{entries.length}</span>
            </div>
          </div>

          <div className={styles.toolbar}>
            <div className={styles.filterField}>
              <TextField
                placeholder="Search project, notes..."
                value={filterText}
                onChange={this._onFilterChange}
                disabled={loadingEntries}
                iconProps={{ iconName: 'Search' }}
              />
            </div>
            <div className={styles.toolbarSelect}>
              <Dropdown
                selectedKey={safeProjectFilter}
                options={projectOptions}
                onChange={this._onProjectFilterChange}
                disabled={loadingEntries}
                ariaLabel="Filter by project"
              />
            </div>
            <div className={styles.toolbarSelect}>
              <Dropdown
                selectedKey={safeMonthFilter}
                options={monthOptions}
                onChange={this._onMonthFilterChange}
                disabled={loadingEntries}
                ariaLabel="Filter by month"
              />
            </div>
            <div className={styles.toolbarActions}>
              <DefaultButton
                text="Refresh"
                iconProps={{ iconName: 'Refresh' }}
                onClick={this._onRefresh}
                disabled={loadingEntries}
              />
            </div>
          </div>

          {loadingEntries && <Spinner size={SpinnerSize.small} label="Loading entries..." />}

          {!loadingEntries && entries.length === 0 && (
            <p className={styles.empty}>
              No timesheet entries yet. Click <strong>Add timesheet</strong> to create one.
            </p>
          )}

          {!loadingEntries && entries.length > 0 && rows.length === 0 && (
            <p className={styles.empty}>No entries match the current search or filters.</p>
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
              <div className={styles.tableFooter}>
                <span>
                  Showing {rows.length} of {entries.length} entries
                </span>
                <span>
                  Total hours: <strong>{this._formatHours(filteredTotalHours)}</strong>
                </span>
              </div>
            </>
          )}
        </div>
      </section>
    );
  }

  private _getStats = (entries: ITimesheetListItem[]): {
    totalHours: number;
    entryCount: number;
    projectCount: number;
    projectNames: string[];
    projects: IProjectStat[];
    latestDateLabel: string;
  } => {
    const projectMap: { [name: string]: number } = {};
    let totalHours = 0;
    let latestSort = -1;
    let latestDateLabel = '';

    entries.forEach(item => {
      const hoursValue = Number(item.Hours) || 0;
      totalHours += hoursValue;

      const projectName = (item.Project || item.Title || 'Untitled').trim();
      projectMap[projectName] = (projectMap[projectName] || 0) + hoursValue;

      const sortValue = this._dateSortValue(item.WorkDate);
      if (sortValue > latestSort) {
        latestSort = sortValue;
        latestDateLabel = this._formatDate(item.WorkDate);
      }
    });

    const projectNames = Object.keys(projectMap).sort((a, b) => projectMap[b] - projectMap[a]);
    const projects: IProjectStat[] = projectNames.map((name, index) => {
      const palette = PROJECT_COLORS[index % PROJECT_COLORS.length];
      return {
        name,
        hours: projectMap[name],
        color: palette.color,
        soft: palette.soft
      };
    });

    return {
      totalHours,
      entryCount: entries.length,
      projectCount: projectNames.length,
      projectNames,
      projects,
      latestDateLabel
    };
  };

  private _renderWorkDate = (value: string): React.ReactNode => {
    const parsed = this._parseDate(value);
    if (!parsed) {
      return <span className={styles.mutedDash}>-</span>;
    }

    return (
      <span className={styles.dateCell}>
        <span className={styles.dateMain}>
          {parsed.toLocaleDateString('en-US', {
            month: 'short',
            day: 'numeric',
            year: 'numeric'
          })}
        </span>
        <span className={styles.dateWeekday}>
          {parsed.toLocaleDateString('en-US', { weekday: 'long' })}
        </span>
      </span>
    );
  };

  private _renderHours = (hours: number): React.ReactNode => {
    const value = Number(hours) || 0;
    const width = Math.max(8, Math.min(100, (value / 8) * 100));

    return (
      <span className={styles.hoursCell}>
        <span>{this._formatHours(value)}</span>
        <span className={styles.hoursMeter} aria-hidden={true}>
          <span className={styles.hoursMeterFill} style={{ width: `${width}%` }} />
        </span>
      </span>
    );
  };

  private _renderProjectPill = (projectName: string): React.ReactNode => {
    if (!projectName) {
      return '-';
    }

    const palette = this._projectPalette(projectName);
    return (
      <span
        className={styles.projectPill}
        style={{ background: palette.soft, color: palette.color }}
      >
        <span className={styles.projectPillDot} style={{ background: palette.color }} />
        {projectName}
      </span>
    );
  };

  private _projectPalette = (projectName: string): { color: string; soft: string } => {
    let hash = 0;
    for (let i = 0; i < projectName.length; i++) {
      hash = ((hash << 5) - hash) + projectName.charCodeAt(i);
      hash |= 0;
    }
    const index = Math.abs(hash) % PROJECT_COLORS.length;
    return PROJECT_COLORS[index];
  };

  private _formatHours = (hours: number): string => {
    const rounded = Math.round(hours * 100) / 100;
    return `${rounded}h`;
  };

  private _openForm = (): void => {
    this.setState({
      showForm: true,
      message: '',
      messageType: '',
      pageMessage: '',
      workDate: new Date(),
      hours: '',
      project: '',
      notes: '',
      fieldErrors: {}
    });
  };

  private _closeForm = (): void => {
    if (this.state.submitting) {
      return;
    }

    this.setState({
      showForm: false,
      message: '',
      messageType: '',
      fieldErrors: {}
    });
  };

  private _onRenderDetailsHeader: IRenderFunction<IDetailsHeaderProps> = (props) => {
    if (!props) {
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

  private _monthKeyFromDate = (value: string): string => {
    const match = /^(\d{4})-(\d{2})/.exec(value || '');
    if (match) {
      return `${match[1]}-${match[2]}`;
    }
    const date = this._parseDate(value);
    if (!date) {
      return '';
    }
    const month = String(date.getMonth() + 1).padStart(2, '0');
    return `${date.getFullYear()}-${month}`;
  };

  private _getMonthOptions = (entries: ITimesheetListItem[]): IDropdownOption[] => {
    const labels: { [key: string]: string } = {};
    entries.forEach((item) => {
      const key = this._monthKeyFromDate(item.WorkDate);
      if (!key || labels[key]) {
        return;
      }
      const parsed = this._parseDate(item.WorkDate);
      labels[key] = parsed
        ? parsed.toLocaleDateString('en-US', { month: 'short', year: 'numeric' })
        : key;
    });

    const monthKeys = Object.keys(labels).sort((a, b) => (a < b ? 1 : a > b ? -1 : 0));
    return [
      { key: ALL_MONTHS_KEY, text: 'All months' },
      ...monthKeys.map((key) => ({ key, text: labels[key] }))
    ];
  };

  private _getFilteredSortedEntries = (): ITimesheetListItem[] => {
    const { entries, filterText, projectFilter, monthFilter, sortField, sortDesc } = this.state;
    const query = filterText.trim().toLowerCase();
    const knownProjects = new Set(
      entries.map((item) => (item.Project || item.Title || '').trim()).filter(Boolean)
    );
    const knownMonths = new Set(
      entries.map((item) => this._monthKeyFromDate(item.WorkDate)).filter(Boolean)
    );
    const effectiveProject =
      projectFilter !== ALL_PROJECTS_KEY && knownProjects.has(projectFilter)
        ? projectFilter
        : ALL_PROJECTS_KEY;
    const effectiveMonth =
      monthFilter !== ALL_MONTHS_KEY && knownMonths.has(monthFilter)
        ? monthFilter
        : ALL_MONTHS_KEY;

    let rows = entries.slice();

    if (effectiveProject !== ALL_PROJECTS_KEY) {
      rows = rows.filter((item) => {
        const projectName = (item.Project || item.Title || '').trim();
        return projectName === effectiveProject;
      });
    }

    if (effectiveMonth !== ALL_MONTHS_KEY) {
      rows = rows.filter((item) => this._monthKeyFromDate(item.WorkDate) === effectiveMonth);
    }

    if (query) {
      rows = rows.filter(item => {
        const haystack = [
          item.Project || '',
          item.Title || '',
          String(item.Hours ?? ''),
          this._formatDate(item.WorkDate),
          this._formatDate(item.Created),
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
        return this._dateSortValue(item.WorkDate);
      case 'Created':
        return this._dateSortValue(item.Created);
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

  private _onProjectFilterChange = (
    _event: React.FormEvent<HTMLDivElement>,
    option?: IDropdownOption
  ): void => {
    if (!option) {
      return;
    }
    this.setState({ projectFilter: String(option.key) });
  };

  private _onMonthFilterChange = (
    _event: React.FormEvent<HTMLDivElement>,
    option?: IDropdownOption
  ): void => {
    if (!option) {
      return;
    }
    this.setState({ monthFilter: String(option.key) });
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

    const hoursValue = Number(String(hours).trim());
    if (!String(hours).trim() || Number.isNaN(hoursValue)) {
      fieldErrors.hours = 'Hours is required.';
    } else if (hoursValue <= 0 || hoursValue > 24) {
      fieldErrors.hours = 'Hours must be greater than 0 and at most 24.';
    }

    if (!project.trim()) {
      fieldErrors.project = 'Project is required.';
    } else if (project.trim().length > 255) {
      fieldErrors.project = 'Project must be 255 characters or less.';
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
        hours: Number(String(this.state.hours).trim()),
        project: this.state.project.trim(),
        notes: this.state.notes.trim()
      });

      this.setState({
        showForm: false,
        workDate: new Date(),
        hours: '',
        project: '',
        notes: '',
        fieldErrors: {},
        submitting: false,
        message: '',
        messageType: ''
      });
      this._showPageMessage('Timesheet saved successfully.');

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

  private _clearPageMessageTimer = (): void => {
    if (this._pageMessageTimer !== undefined) {
      window.clearTimeout(this._pageMessageTimer);
      this._pageMessageTimer = undefined;
    }
  };

  private _showPageMessage = (text: string): void => {
    this._clearPageMessageTimer();
    this.setState({ pageMessage: text });
    this._pageMessageTimer = window.setTimeout(() => {
      this.setState({ pageMessage: '' });
      this._pageMessageTimer = undefined;
    }, 3000);
  };

  private _loadEntries = async (): Promise<void> => {
    this.setState({ loadingEntries: true, loadError: '' });

    try {
      const entries = await this.props.timesheetService.getEntries(100);
      this.setState({ entries, loadingEntries: false, loadError: '' });
    } catch (error) {
      const errMessage = error instanceof Error
        ? error.message
        : 'Failed to load timesheet entries.';
      this.setState({
        entries: [],
        loadingEntries: false,
        loadError: errMessage
      });
    }
  };

  private _parseDate = (value: string): Date | undefined => {
    if (!value) {
      return undefined;
    }

    const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(value);
    if (match) {
      return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
    }

    const date = new Date(value);
    return Number.isNaN(date.getTime()) ? undefined : date;
  };

  private _dateSortValue = (value: string): number => {
    const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(value || '');
    if (match) {
      return Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
    }

    const date = new Date(value);
    return Number.isNaN(date.getTime()) ? 0 : date.getTime();
  };

  private _formatDate = (value: string): string => {
    const date = this._parseDate(value);
    if (!date) {
      return value || '';
    }

    return date.toLocaleDateString('en-US', {
      month: 'short',
      day: 'numeric',
      year: 'numeric'
    });
  };

  private _formatPickerDate = (date?: Date): string => {
    if (!date) {
      return '';
    }

    return date.toLocaleDateString('en-US', {
      month: 'short',
      day: 'numeric',
      year: 'numeric'
    });
  };
}
