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
  Modal,
  Dropdown,
  IDropdownOption,
  IButtonStyles,
  Icon,
  mergeStyleSets,
  type ITextField
} from '@fluentui/react';
import styles from './Invoice.module.scss';
import type { IInvoiceProps } from './IInvoiceProps';
import type { IInvoiceListItem, InvoiceStatus } from '../services/InvoiceService';

type SortField = 'Title' | 'TransactionId' | 'InvoiceDate' | 'Vendor' | 'Amount' | 'InvoiceStatus' | 'DueDate' | 'Created';
type StatusFilter = 'all' | 'paid' | 'open';

const STATUS_OPTIONS: IDropdownOption[] = [
  { key: 'Draft', text: 'Draft' },
  { key: 'Submitted', text: 'Submitted' },
  { key: 'Approved', text: 'Approved' },
  { key: 'Paid', text: 'Paid' },
  { key: 'Overdue', text: 'Overdue' }
];

const VENDOR_COLORS = [
  '#0d9488',
  '#2563eb',
  '#7c3aed',
  '#db2777',
  '#ea580c',
  '#0891b2',
  '#4f46e5',
  '#059669'
];

// Inline Fluent styles (Modal portals outside CSS-module parent scope).
const primaryButtonStyles: IButtonStyles = {
  root: {
    backgroundColor: '#0f766e',
    borderColor: '#0f766e',
    color: '#ffffff',
    borderRadius: 10,
    height: 40,
    selectors: {
      ':hover': {
        backgroundColor: '#0d9488',
        borderColor: '#0d9488',
        color: '#ffffff'
      },
      ':active': {
        backgroundColor: '#115e59',
        borderColor: '#115e59',
        color: '#ffffff'
      }
    }
  },
  rootHovered: {
    backgroundColor: '#0d9488',
    borderColor: '#0d9488',
    color: '#ffffff'
  },
  rootPressed: {
    backgroundColor: '#115e59',
    borderColor: '#115e59',
    color: '#ffffff'
  },
  rootDisabled: {
    backgroundColor: '#99f6e4',
    borderColor: '#99f6e4',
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

const modalSecondaryButtonStyles: IButtonStyles = {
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
    width: 'min(560px, 94vw)',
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

export interface IInvoiceState {
  showForm: boolean;
  invoiceNumber: string;
  invoiceDate: Date | undefined;
  vendor: string;
  amount: string;
  status: InvoiceStatus;
  dueDate: Date | undefined;
  poNumber: string;
  transactionId: string;
  notes: string;
  submitting: boolean;
  message: string;
  messageType: 'success' | 'error' | '';
  entries: IInvoiceListItem[];
  loadingEntries: boolean;
  loadError: string;
  pageMessage: string;
  filterText: string;
  statusFilter: StatusFilter;
  sortField: SortField;
  sortDesc: boolean;
  fieldErrors: {
    invoiceNumber?: string;
    invoiceDate?: string;
    vendor?: string;
    amount?: string;
  };
}

export default class Invoice extends React.Component<IInvoiceProps, IInvoiceState> {
  private _columns: IColumn[];
  private _pageMessageTimer: number | undefined;
  private _filterFieldRef: React.RefObject<ITextField> = React.createRef();

  public constructor(props: IInvoiceProps) {
    super(props);

    this.state = {
      showForm: false,
      invoiceNumber: '',
      invoiceDate: new Date(),
      vendor: '',
      amount: '',
      status: 'Draft',
      dueDate: undefined,
      poNumber: '',
      transactionId: '',
      notes: '',
      submitting: false,
      message: '',
      messageType: '',
      entries: [],
      loadingEntries: true,
      loadError: '',
      pageMessage: '',
      filterText: '',
      statusFilter: 'all',
      sortField: 'InvoiceDate',
      sortDesc: true,
      fieldErrors: {}
    };

    this._columns = [
      {
        key: 'Title',
        name: 'Invoice #',
        fieldName: 'Title',
        minWidth: 110,
        maxWidth: 140,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: IInvoiceListItem) => (
          <span className={styles.invoiceNumber}>{item.Title}</span>
        )
      },
      {
        key: 'TransactionId',
        name: 'Transaction ID',
        fieldName: 'TransactionId',
        minWidth: 120,
        maxWidth: 160,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: IInvoiceListItem) =>
          item.TransactionId ? (
            item.TransactionId
          ) : (
            <span className={styles.mutedDash}>-</span>
          )
      },
      {
        key: 'InvoiceDate',
        name: 'Date',
        fieldName: 'InvoiceDate',
        minWidth: 110,
        maxWidth: 140,
        isResizable: true,
        isSorted: true,
        isSortedDescending: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: IInvoiceListItem) => (
          <span className={styles.dateCell}>{this._formatDate(item.InvoiceDate)}</span>
        )
      },
      {
        key: 'Vendor',
        name: 'Vendor',
        fieldName: 'Vendor',
        minWidth: 150,
        maxWidth: 200,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: IInvoiceListItem) => (
          <span className={styles.vendorName} title={(item.Vendor || '').trim() || undefined}>
            {(item.Vendor || '').trim() || '-'}
          </span>
        )
      },
      {
        key: 'Amount',
        name: 'Amount',
        fieldName: 'Amount',
        minWidth: 100,
        maxWidth: 120,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: IInvoiceListItem) => (
          <span className={styles.amountCell}>{this._formatCurrency(item.Amount)}</span>
        )
      },
      {
        key: 'InvoiceStatus',
        name: 'Status',
        fieldName: 'InvoiceStatus',
        minWidth: 110,
        maxWidth: 130,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: IInvoiceListItem) => this._renderStatus(item.InvoiceStatus)
      },
      {
        key: 'DueDate',
        name: 'Due',
        fieldName: 'DueDate',
        minWidth: 120,
        maxWidth: 150,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: IInvoiceListItem) => this._renderDue(item)
      },
      {
        key: 'Created',
        name: 'Submitted',
        fieldName: 'Created',
        minWidth: 110,
        maxWidth: 140,
        isResizable: true,
        onColumnClick: this._onColumnClick,
        onRender: (item: IInvoiceListItem) => this._formatDate(item.Created)
      }
    ];
  }

  public componentDidMount(): void {
    this._loadEntries().catch(() => undefined);
  }

  public componentWillUnmount(): void {
    this._clearPageMessageTimer();
  }

  public render(): React.ReactElement<IInvoiceProps> {
    const {
      showForm,
      invoiceNumber,
      invoiceDate,
      vendor,
      amount,
      status,
      dueDate,
      poNumber,
      transactionId,
      notes,
      submitting,
      message,
      messageType,
      entries,
      loadingEntries,
      loadError,
      pageMessage,
      filterText,
      statusFilter,
      fieldErrors
    } = this.state;

    const columns = this._columnsWithSortState();
    const rows = this._getFilteredSortedEntries();
    const stats = this._getStats(entries);
    const filteredTotal = rows.reduce((sum, item) => sum + (Number(item.Amount) || 0), 0);
    const paidPct =
      stats.totalAmount > 0 ? Math.round((stats.paidAmount / stats.totalAmount) * 100) : 0;
    const outstandingPct =
      stats.totalAmount > 0 ? Math.round((stats.outstandingAmount / stats.totalAmount) * 100) : 0;
    const vendorPreview = stats.topVendors.slice(0, 3);
    const vendorMore = Math.max(0, stats.topVendors.length - vendorPreview.length);
    const siteLabel = (this.props.siteTitle || '').trim() || 'this site';

    return (
      <section className={styles.invoice}>
        <div className={styles.header}>
          <div>
            <h2>Invoices</h2>
            <p>Track, filter and manage vendor invoices for {siteLabel}</p>
          </div>
          <div className={styles.headerActions}>
            <PrimaryButton
              text="Add invoice"
              iconProps={{ iconName: 'Add' }}
              onClick={this._openForm}
              styles={primaryButtonStyles}
            />
          </div>
        </div>

        {pageMessage && (
          <div className={`${styles.message} ${styles.success}`} role="status">{pageMessage}</div>
        )}
        {loadError && (
          <div className={`${styles.message} ${styles.error}`} role="alert">{loadError}</div>
        )}

        <div className={styles.statsRow}>
          <div className={styles.statCard}>
            <div className={styles.statCardTop}>
              <div>
                <p className={styles.statLabel}>Total amount</p>
                <p className={styles.statValue}>{this._formatCurrency(stats.totalAmount)}</p>
                <p className={styles.statSub}>
                  {stats.count} invoice{stats.count === 1 ? '' : 's'} this period
                </p>
              </div>
              <span className={`${styles.statIcon} ${styles.statIconBlue}`} aria-hidden="true">
                <Icon iconName="TextDocument" />
              </span>
            </div>
          </div>
          <div className={styles.statCard}>
            <div className={styles.statCardTop}>
              <div>
                <p className={styles.statLabel}>Paid</p>
                <p className={styles.statValue}>{this._formatCurrency(stats.paidAmount)}</p>
                <p className={styles.statSub}>
                  {stats.paidCount} paid · {paidPct}% of total
                </p>
              </div>
              <span className={`${styles.statIcon} ${styles.statIconGreen}`} aria-hidden="true">
                <Icon iconName="CompletedSolid" />
              </span>
            </div>
            <div className={styles.statProgress} aria-hidden="true">
              <div
                className={`${styles.statProgressFill} ${styles.statProgressGreen}`}
                style={{ width: `${paidPct}%` }}
              />
            </div>
          </div>
          <div className={styles.statCard}>
            <div className={styles.statCardTop}>
              <div>
                <p className={styles.statLabel}>Outstanding</p>
                <p className={styles.statValue}>{this._formatCurrency(stats.outstandingAmount)}</p>
                <p className={styles.statSub}>
                  {stats.outstandingCount} open · {outstandingPct}% of total
                </p>
              </div>
              <span className={`${styles.statIcon} ${styles.statIconAmber}`} aria-hidden="true">
                <Icon iconName="Clock" />
              </span>
            </div>
            <div className={styles.statProgress} aria-hidden="true">
              <div
                className={`${styles.statProgressFill} ${styles.statProgressAmber}`}
                style={{ width: `${outstandingPct}%` }}
              />
            </div>
          </div>
          <div className={styles.statCard}>
            <div className={styles.statCardTop}>
              <div>
                <p className={styles.statLabel}>Vendors</p>
                <div className={styles.vendorStatBody}>
                  <p className={styles.statValue}>{stats.vendorCount}</p>
                  {stats.topVendors.length > 0 && (
                    <div className={styles.vendorAvatars} aria-hidden="true">
                      {stats.topVendors.slice(0, 6).map((name) => (
                        <span
                          key={name}
                          className={styles.vendorAvatar}
                          style={{ background: this._vendorColor(name) }}
                          title={name}
                        >
                          {this._vendorInitials(name)}
                        </span>
                      ))}
                    </div>
                  )}
                </div>
                <p
                  className={styles.statSub}
                  title={stats.topVendors.length > 0 ? stats.topVendors.join(', ') : undefined}
                >
                  {stats.topVendors.length === 0
                    ? 'No vendors yet'
                    : `${vendorPreview.join(', ')}${vendorMore > 0 ? ` +${vendorMore} more` : ''}`}
                </p>
              </div>
              <span className={`${styles.statIcon} ${styles.statIconTeal}`} aria-hidden="true">
                <Icon iconName="Group" />
              </span>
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
            <h2 className={modalStyles.title}>Add Invoice</h2>
            <button
              type="button"
              className={modalStyles.closeButton}
              aria-label="Close invoice form"
              onClick={this._closeForm}
              disabled={submitting}
            >
              ×
            </button>
          </div>
          <div className={modalStyles.body}>
            <div className={styles.field}>
              <TextField
                label="Invoice number"
                required
                value={invoiceNumber}
                onChange={this._onInvoiceNumberChange}
                errorMessage={fieldErrors.invoiceNumber}
                disabled={submitting}
                placeholder="INV-1001"
                maxLength={100}
              />
            </div>
            <div className={styles.field}>
              <Label required>Invoice date</Label>
              <DatePicker
                firstDayOfWeek={DayOfWeek.Monday}
                strings={defaultDatePickerStrings}
                placeholder="Select a date"
                value={invoiceDate}
                onSelectDate={this._onInvoiceDateChange}
                formatDate={this._formatPickerDate}
                disabled={submitting}
                calloutProps={{ styles: { root: { zIndex: 1000005 } } }}
              />
              {fieldErrors.invoiceDate && (
                <span role="alert" className={styles.error}>{fieldErrors.invoiceDate}</span>
              )}
            </div>
            <div className={styles.field}>
              <TextField
                label="Vendor"
                required
                value={vendor}
                onChange={this._onVendorChange}
                errorMessage={fieldErrors.vendor}
                disabled={submitting}
                placeholder="Vendor / client name"
                maxLength={255}
              />
            </div>
            <div className={styles.field}>
              <TextField
                label="Amount"
                required
                type="number"
                min={0}
                step={0.01}
                value={amount}
                onChange={this._onAmountChange}
                errorMessage={fieldErrors.amount}
                disabled={submitting}
                placeholder="0.00"
              />
            </div>
            <div className={styles.field}>
              <Dropdown
                label="Status"
                selectedKey={status}
                options={STATUS_OPTIONS}
                onChange={this._onStatusChange}
                disabled={submitting}
              />
            </div>
            <div className={styles.field}>
              <Label>Due date</Label>
              <DatePicker
                firstDayOfWeek={DayOfWeek.Monday}
                strings={defaultDatePickerStrings}
                placeholder="Optional"
                value={dueDate}
                onSelectDate={this._onDueDateChange}
                formatDate={this._formatPickerDate}
                disabled={submitting}
                calloutProps={{ styles: { root: { zIndex: 1000005 } } }}
              />
            </div>
            <div className={styles.field}>
              <TextField
                label="PO number"
                value={poNumber}
                onChange={this._onPoNumberChange}
                disabled={submitting}
                placeholder="Optional"
                maxLength={100}
              />
            </div>
            <div className={styles.field}>
              <TextField
                label="Transaction ID"
                value={transactionId}
                onChange={this._onTransactionIdChange}
                disabled={submitting}
                placeholder="Optional"
                maxLength={100}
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
              styles={modalSecondaryButtonStyles}
            />
            <DefaultButton
              text="Cancel"
              onClick={this._closeForm}
              disabled={submitting}
              styles={modalSecondaryButtonStyles}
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
              <h3>Invoice entries</h3>
              <span className={styles.countBadge}>{entries.length}</span>
            </div>
          </div>

          <div className={styles.toolbar}>
            <div className={styles.filterField}>
              <TextField
                placeholder="Search invoice #, transaction ID, vendor..."
                value={filterText}
                onChange={this._onFilterChange}
                disabled={loadingEntries}
                iconProps={{ iconName: 'Search' }}
                componentRef={this._filterFieldRef}
              />
            </div>
            <div className={styles.statusTabs} role="tablist" aria-label="Invoice status filter">
              <button
                type="button"
                role="tab"
                aria-selected={statusFilter === 'all'}
                className={`${styles.statusTab} ${statusFilter === 'all' ? styles.statusTabActive : ''}`}
                onClick={() => this._setStatusFilter('all')}
                disabled={loadingEntries}
              >
                All {stats.count}
              </button>
              <button
                type="button"
                role="tab"
                aria-selected={statusFilter === 'paid'}
                className={`${styles.statusTab} ${statusFilter === 'paid' ? styles.statusTabActive : ''}`}
                onClick={() => this._setStatusFilter('paid')}
                disabled={loadingEntries}
              >
                Paid {stats.paidCount}
              </button>
              <button
                type="button"
                role="tab"
                aria-selected={statusFilter === 'open'}
                className={`${styles.statusTab} ${statusFilter === 'open' ? styles.statusTabActive : ''}`}
                onClick={() => this._setStatusFilter('open')}
                disabled={loadingEntries}
              >
                Open {stats.outstandingCount}
              </button>
            </div>
            <div className={styles.toolbarActions}>
              <DefaultButton
                text="Filter"
                iconProps={{ iconName: 'Filter' }}
                onClick={this._onFilterButtonClick}
                disabled={loadingEntries}
              />
              <DefaultButton
                text="Refresh"
                iconProps={{ iconName: 'Refresh' }}
                onClick={this._onRefresh}
                disabled={loadingEntries}
              />
            </div>
          </div>

          {loadingEntries && <Spinner size={SpinnerSize.small} label="Loading invoices..." />}

          {!loadingEntries && entries.length === 0 && (
            <p className={styles.empty}>
              No invoices yet. Click <strong>Add invoice</strong> to create one.
            </p>
          )}

          {!loadingEntries && entries.length > 0 && rows.length === 0 && (
            <p className={styles.empty}>No invoices match the current search or status filter.</p>
          )}

          {!loadingEntries && rows.length > 0 && (
            <>
              <div className={styles.tableWrap}>
                <DetailsList
                  items={rows}
                  columns={columns}
                  setKey="invoice-entries"
                  layoutMode={DetailsListLayoutMode.justified}
                  selectionMode={SelectionMode.none}
                  isHeaderVisible={true}
                  onRenderDetailsHeader={this._onRenderDetailsHeader}
                />
              </div>
              <div className={styles.tableFooter}>
                <span>
                  Showing {rows.length} of {entries.length} invoices
                </span>
                <span>
                  Total of listed: <strong>{this._formatCurrency(filteredTotal)}</strong>
                </span>
              </div>
            </>
          )}
        </div>
      </section>
    );
  }

  private _getStats = (entries: IInvoiceListItem[]): {
    totalAmount: number;
    count: number;
    paidAmount: number;
    paidCount: number;
    outstandingAmount: number;
    outstandingCount: number;
    vendorCount: number;
    topVendors: string[];
  } => {
    let totalAmount = 0;
    let paidAmount = 0;
    let paidCount = 0;
    let outstandingAmount = 0;
    let outstandingCount = 0;
    const vendors: { [name: string]: number } = {};

    entries.forEach(item => {
      const amountValue = Number(item.Amount) || 0;
      totalAmount += amountValue;
      const status = (item.InvoiceStatus || '').toLowerCase();
      if (status === 'paid') {
        paidAmount += amountValue;
        paidCount += 1;
      } else {
        outstandingAmount += amountValue;
        outstandingCount += 1;
      }
      const vendorName = (item.Vendor || 'Unknown').trim();
      vendors[vendorName] = (vendors[vendorName] || 0) + amountValue;
    });

    const topVendors = Object.keys(vendors).sort((a, b) => vendors[b] - vendors[a]);

    return {
      totalAmount,
      count: entries.length,
      paidAmount,
      paidCount,
      outstandingAmount,
      outstandingCount,
      vendorCount: topVendors.length,
      topVendors
    };
  };

  private _vendorInitials = (name: string): string => {
    const parts = (name || '').trim().split(/\s+/).filter(Boolean);
    if (parts.length === 0) {
      return '?';
    }
    if (parts.length === 1) {
      return parts[0].slice(0, 2).toUpperCase();
    }
    return `${parts[0].charAt(0)}${parts[1].charAt(0)}`.toUpperCase();
  };

  private _vendorColor = (name: string): string => {
    const value = (name || '').trim().toLowerCase();
    let hash = 0;
    for (let i = 0; i < value.length; i++) {
      hash = value.charCodeAt(i) + ((hash << 5) - hash);
    }
    return VENDOR_COLORS[Math.abs(hash) % VENDOR_COLORS.length];
  };

  private _renderDue = (item: IInvoiceListItem): React.ReactNode => {
    const dueRaw = item.DueDate || '';
    if (!dueRaw) {
      return <span className={styles.mutedDash}>-</span>;
    }

    const label = this._formatDate(dueRaw);
    const status = (item.InvoiceStatus || '').toLowerCase();
    const dueMs = this._dateSortValue(dueRaw);
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const daysLate = Math.floor((today.getTime() - dueMs) / 86400000);
    const isOverdue = status !== 'paid' && dueMs > 0 && daysLate > 0;

    if (!isOverdue) {
      return <span className={styles.dateCell}>{label}</span>;
    }

    return (
      <span className={styles.dueCell}>
        <span className={styles.dueOverdue}>{label}</span>
        <span className={styles.dueOverdueHint}>
          {daysLate === 1 ? '1 day overdue' : `${daysLate} days overdue`}
        </span>
      </span>
    );
  };

  private _renderStatus = (status: string): React.ReactNode => {
    const normalized = (status || 'Draft').toLowerCase();
    let background = '#f1f5f9';
    let color = '#475569';
    let dot = '#94a3b8';

    if (normalized === 'paid') {
      background = '#dcfce7';
      color = '#166534';
      dot = '#16a34a';
    } else if (normalized === 'approved') {
      background = '#dbeafe';
      color = '#1d4ed8';
      dot = '#2563eb';
    } else if (normalized === 'submitted') {
      background = '#e0e7ff';
      color = '#3730a3';
      dot = '#6366f1';
    } else if (normalized === 'overdue') {
      background = '#fee2e2';
      color = '#991b1b';
      dot = '#dc2626';
    } else if (normalized === 'draft') {
      background = '#fef3c7';
      color = '#92400e';
      dot = '#f59e0b';
    }

    return (
      <span className={styles.statusPill} style={{ background, color }}>
        <span className={styles.statusDot} style={{ background: dot }} aria-hidden="true" />
        {status || 'Draft'}
      </span>
    );
  };

  private _openForm = (): void => {
    this.setState({
      showForm: true,
      message: '',
      messageType: '',
      pageMessage: '',
      invoiceNumber: '',
      invoiceDate: new Date(),
      vendor: '',
      amount: '',
      status: 'Draft',
      dueDate: undefined,
      poNumber: '',
      transactionId: '',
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
    return <DetailsHeader {...props} styles={{ root: { paddingTop: 0 } }} />;
  };

  private _columnsWithSortState = (): IColumn[] => {
    const { sortField, sortDesc } = this.state;
    return this._columns.map(column => ({
      ...column,
      isSorted: column.key === sortField,
      isSortedDescending: column.key === sortField ? sortDesc : undefined
    }));
  };

  private _getFilteredSortedEntries = (): IInvoiceListItem[] => {
    const { entries, filterText, statusFilter, sortField, sortDesc } = this.state;
    const query = filterText.trim().toLowerCase();
    let rows = entries.slice();

    if (statusFilter === 'paid') {
      rows = rows.filter((item) => (item.InvoiceStatus || '').toLowerCase() === 'paid');
    } else if (statusFilter === 'open') {
      rows = rows.filter((item) => (item.InvoiceStatus || '').toLowerCase() !== 'paid');
    }

    if (query) {
      rows = rows.filter(item => {
        const haystack = [
          item.Title || '',
          item.Vendor || '',
          item.InvoiceStatus || '',
          item.PONumber || '',
          item.TransactionId || '',
          item.InvoiceNotes || '',
          String(item.Amount ?? ''),
          this._formatDate(item.InvoiceDate),
          this._formatDate(item.DueDate || ''),
          this._formatCurrency(item.Amount)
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

  private _sortValue = (item: IInvoiceListItem, field: SortField): string | number => {
    switch (field) {
      case 'Amount':
        return Number(item.Amount) || 0;
      case 'InvoiceDate':
        return this._dateSortValue(item.InvoiceDate);
      case 'DueDate':
        return this._dateSortValue(item.DueDate || '');
      case 'Created':
        return this._dateSortValue(item.Created);
      case 'Title':
        return item.Title || '';
      case 'TransactionId':
        return item.TransactionId || '';
      case 'Vendor':
        return item.Vendor || '';
      case 'InvoiceStatus':
        return item.InvoiceStatus || '';
      default:
        return '';
    }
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

  private _setStatusFilter = (statusFilter: StatusFilter): void => {
    this.setState({ statusFilter });
  };

  private _onFilterButtonClick = (): void => {
    this._filterFieldRef.current?.focus();
  };

  private _onRefresh = (): void => {
    this._loadEntries().catch(() => undefined);
  };

  private _onInvoiceNumberChange = (
    _event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue?: string
  ): void => {
    this.setState({
      invoiceNumber: newValue || '',
      fieldErrors: { ...this.state.fieldErrors, invoiceNumber: undefined }
    });
  };

  private _onInvoiceDateChange = (date: Date | null | undefined): void => {
    this.setState({
      invoiceDate: date || undefined,
      fieldErrors: { ...this.state.fieldErrors, invoiceDate: undefined }
    });
  };

  private _onVendorChange = (
    _event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue?: string
  ): void => {
    this.setState({
      vendor: newValue || '',
      fieldErrors: { ...this.state.fieldErrors, vendor: undefined }
    });
  };

  private _onAmountChange = (
    _event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue?: string
  ): void => {
    this.setState({
      amount: newValue || '',
      fieldErrors: { ...this.state.fieldErrors, amount: undefined }
    });
  };

  private _onStatusChange = (
    _event: React.FormEvent<HTMLDivElement>,
    option?: IDropdownOption
  ): void => {
    if (!option) {
      return;
    }
    this.setState({ status: option.key as InvoiceStatus });
  };

  private _onDueDateChange = (date: Date | null | undefined): void => {
    this.setState({ dueDate: date || undefined });
  };

  private _onPoNumberChange = (
    _event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue?: string
  ): void => {
    this.setState({ poNumber: newValue || '' });
  };

  private _onTransactionIdChange = (
    _event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue?: string
  ): void => {
    this.setState({ transactionId: newValue || '' });
  };

  private _onNotesChange = (
    _event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue?: string
  ): void => {
    this.setState({ notes: newValue || '' });
  };

  private _onClear = (): void => {
    this.setState({
      invoiceNumber: '',
      invoiceDate: new Date(),
      vendor: '',
      amount: '',
      status: 'Draft',
      dueDate: undefined,
      poNumber: '',
      transactionId: '',
      notes: '',
      fieldErrors: {},
      message: '',
      messageType: ''
    });
  };

  private _validate = (): boolean => {
    const { invoiceNumber, invoiceDate, vendor, amount } = this.state;
    const fieldErrors: IInvoiceState['fieldErrors'] = {};

    if (!invoiceNumber.trim()) {
      fieldErrors.invoiceNumber = 'Invoice number is required.';
    }
    if (!invoiceDate) {
      fieldErrors.invoiceDate = 'Invoice date is required.';
    }
    if (!vendor.trim()) {
      fieldErrors.vendor = 'Vendor is required.';
    }

    const amountValue = Number(String(amount).trim());
    if (!String(amount).trim() || Number.isNaN(amountValue)) {
      fieldErrors.amount = 'Amount is required.';
    } else if (amountValue < 0) {
      fieldErrors.amount = 'Amount cannot be negative.';
    }

    this.setState({ fieldErrors });
    return Object.keys(fieldErrors).length === 0;
  };

  private _onSubmit = async (): Promise<void> => {
    if (!this._validate() || !this.state.invoiceDate) {
      return;
    }

    this.setState({ submitting: true, message: '', messageType: '' });

    try {
      await this.props.invoiceService.createEntry({
        invoiceNumber: this.state.invoiceNumber.trim(),
        invoiceDate: this.state.invoiceDate,
        vendor: this.state.vendor.trim(),
        amount: Number(String(this.state.amount).trim()),
        status: this.state.status,
        dueDate: this.state.dueDate,
        poNumber: this.state.poNumber.trim(),
        transactionId: this.state.transactionId.trim(),
        notes: this.state.notes.trim()
      });

      this.setState({
        showForm: false,
        submitting: false,
        message: '',
        messageType: '',
        invoiceNumber: '',
        invoiceDate: new Date(),
        vendor: '',
        amount: '',
        status: 'Draft',
        dueDate: undefined,
        poNumber: '',
        transactionId: '',
        notes: '',
        fieldErrors: {}
      });
      this._showPageMessage('Invoice saved successfully.');

      await this._loadEntries();
    } catch (error) {
      const errMessage = error instanceof Error ? error.message : 'Failed to save invoice.';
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
      const entries = await this.props.invoiceService.getEntries(100);
      this.setState({ entries, loadingEntries: false, loadError: '' });
    } catch (error) {
      const errMessage = error instanceof Error ? error.message : 'Failed to load invoices.';
      this.setState({
        entries: [],
        loadingEntries: false,
        loadError: errMessage
      });
    }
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
    if (!value) {
      return '';
    }
    const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(value);
    if (match) {
      const date = new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
      return date.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
    }
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) {
      return value;
    }
    return date.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
  };

  private _formatPickerDate = (date?: Date): string => {
    if (!date) {
      return '';
    }
    return date.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
  };

  private _formatCurrency = (amount: number): string => {
    const value = Number(amount) || 0;
    return value.toLocaleString('en-US', {
      style: 'currency',
      currency: 'USD',
      minimumFractionDigits: 2
    });
  };
}
