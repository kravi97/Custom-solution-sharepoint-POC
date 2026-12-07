import * as React from 'react';
import {
  PrimaryButton,
  Spinner,
  SpinnerSize,
  IButtonStyles
} from '@fluentui/react';
import styles from './Dashboard.module.scss';
import type { IDashboardProps } from './IDashboardProps';
import type {
  IDashboardData,
  IInvoiceRow,
  INamedValue,
  ITimesheetRow
} from '../services/DashboardService';

export interface IDashboardState {
  loading: boolean;
  data: IDashboardData | undefined;
  error: string;
}

const refreshButtonStyles: IButtonStyles = {
  root: {
    background: '#161b25',
    borderColor: '#161b25',
    borderRadius: 10,
    height: 36,
    minWidth: 92
  },
  rootHovered: {
    background: '#0f131a',
    borderColor: '#0f131a'
  },
  rootPressed: {
    background: '#0b0e14',
    borderColor: '#0b0e14'
  },
  rootDisabled: {
    background: '#9ca3af',
    borderColor: '#9ca3af'
  },
  label: {
    fontWeight: 600
  }
};

const STATUS_COLORS: { [key: string]: string } = {
  Paid: '#107c6e',
  Approved: '#2563eb',
  Submitted: '#a44c10',
  Draft: '#d97706',
  Overdue: '#dc2626'
};

export default class Dashboard extends React.Component<IDashboardProps, IDashboardState> {
  public constructor(props: IDashboardProps) {
    super(props);
    this.state = {
      loading: true,
      data: undefined,
      error: ''
    };
  }

  public componentDidMount(): void {
    this._load().catch(() => undefined);
  }

  public render(): React.ReactElement<IDashboardProps> {
    const { loading, data, error } = this.state;
    const timesheet = this.props.dashboardService.summarizeTimesheets(data?.timesheetRows || []);
    const invoice = this.props.dashboardService.summarizeInvoices(data?.invoiceRows || []);

    return (
      <section className={styles.dashboard}>
        <div className={styles.header}>
          <h2 className={styles.title}>Dashboard</h2>
          <PrimaryButton
            text="Refresh"
            onClick={this._onRefresh}
            disabled={loading}
            styles={refreshButtonStyles}
          />
        </div>

        {error && (
          <div className={`${styles.message} ${styles.error}`} role="alert">
            {error}
          </div>
        )}

        {loading && <Spinner size={SpinnerSize.medium} label="Loading dashboard..." />}

        {!loading && data && (
          <>
            <section className={`${styles.section} ${styles.sectionTimesheet}`} aria-label="Timesheet">
              <div className={styles.sectionHeader}>
                <div className={styles.sectionHeading}>
                  <h3 className={styles.sectionTitle}>Timesheet</h3>
                  <p className={styles.sectionHint}>Hours logged and recent timesheet entries</p>
                </div>
                <div className={styles.kpiInline}>
                  <div className={styles.kpiItem}>
                    <p className={styles.kpiLabel}>Total hours</p>
                    <p className={styles.kpiValue}>{this._formatHours(timesheet.totalHours)}</p>
                  </div>
                  <div className={styles.kpiItem}>
                    <p className={styles.kpiLabel}>Projects</p>
                    <p className={styles.kpiValue}>{timesheet.projectCount}</p>
                  </div>
                </div>
              </div>

              <div className={styles.grid}>
                <div className={styles.card}>
                  <h4 className={styles.cardTitle}>Hours by project</h4>
                  {!data.timesheetAvailable ? (
                    <p className={styles.empty}>
                      {data.timesheetError || 'Open the Timesheet page once to create the list.'}
                    </p>
                  ) : (
                    this._renderVerticalBars(timesheet.byProject)
                  )}
                </div>

                <div className={styles.card}>
                  <h4 className={styles.cardTitle}>Recent timesheets</h4>
                  {!data.timesheetAvailable ? (
                    <p className={styles.empty}>No timesheet data yet.</p>
                  ) : (
                    this._renderRecentTimesheets(timesheet.recent)
                  )}
                </div>
              </div>
            </section>

            <section className={`${styles.section} ${styles.sectionInvoice}`} aria-label="Invoice">
              <div className={styles.sectionHeader}>
                <div className={styles.sectionHeading}>
                  <h3 className={styles.sectionTitle}>Invoice</h3>
                  <p className={styles.sectionHint}>Invoice totals, status breakdown, and recent invoices</p>
                </div>
                <div className={styles.kpiInline}>
                  <div className={styles.kpiItem}>
                    <p className={styles.kpiLabel}>Invoiced</p>
                    <p className={styles.kpiValue}>{this._formatCurrency(invoice.totalAmount)}</p>
                  </div>
                  <div className={styles.kpiItem}>
                    <p className={styles.kpiLabel}>Outstanding</p>
                    <p className={`${styles.kpiValue} ${styles.kpiWarn}`}>
                      {this._formatCurrency(invoice.outstandingAmount)}
                    </p>
                  </div>
                </div>
              </div>

              <div className={styles.grid}>
                <div className={styles.card}>
                  <h4 className={styles.cardTitle}>Invoice status</h4>
                  {!data.invoiceAvailable ? (
                    <p className={styles.empty}>
                      {data.invoiceError || 'Open the Invoice page once to create the list.'}
                    </p>
                  ) : (
                    this._renderDonut(
                      invoice.byStatus,
                      invoice.totalAmount,
                      invoice.vendorCount,
                      invoice.invoiceCount
                    )
                  )}
                </div>

                <div className={styles.card}>
                  <h4 className={styles.cardTitle}>Recent invoices</h4>
                  {!data.invoiceAvailable ? (
                    <p className={styles.empty}>No invoice data yet.</p>
                  ) : (
                    this._renderRecentInvoices(invoice.recent)
                  )}
                </div>
              </div>
            </section>
          </>
        )}
      </section>
    );
  }

  private _renderVerticalBars = (items: INamedValue[]): React.ReactNode => {
    if (!items.length) {
      return <p className={styles.empty}>No timesheet entries yet.</p>;
    }

    const max = Math.max(...items.map(i => i.value), 1);
    const niceMax = this._niceMax(max);
    const mid = niceMax / 2;

    return (
      <div className={styles.chartWrap}>
        <div className={styles.yAxis} aria-hidden="true">
          <span>{this._formatHours(niceMax)}</span>
          <span>{this._formatHours(mid)}</span>
          <span>0</span>
        </div>
        <div className={styles.barArea}>
          <div className={styles.barChart}>
            {items.map(item => {
              const heightPct = Math.max(3, (item.value / niceMax) * 100);
              return (
                <div key={item.name} className={styles.barCol}>
                  <span className={styles.barValue}>{this._formatHours(item.value)}</span>
                  <div className={styles.barTrack}>
                    <div
                      className={styles.barFill}
                      style={{ height: `${heightPct}%`, background: item.color }}
                      title={`${item.name}: ${this._formatHours(item.value)}`}
                    />
                  </div>
                </div>
              );
            })}
          </div>
          <div className={styles.barLabels}>
            {items.map(item => (
              <span key={item.name} className={styles.barLabel} title={item.name}>
                {item.name}
              </span>
            ))}
          </div>
        </div>
      </div>
    );
  };

  private _renderDonut = (
    items: INamedValue[],
    total: number,
    vendorCount: number,
    invoiceCount: number
  ): React.ReactNode => {
    if (!items.length || total <= 0) {
      return <p className={styles.empty}>No invoices yet.</p>;
    }

    const radius = 54;
    const circumference = 2 * Math.PI * radius;
    let offset = 0;

    const segments = items.map(item => {
      const length = (item.value / total) * circumference;
      const color = STATUS_COLORS[item.name] || item.color;
      const segment = {
        name: item.name,
        value: item.value,
        color,
        dasharray: `${length} ${circumference - length}`,
        dashoffset: -offset
      };
      offset += length;
      return segment;
    });

    return (
      <div className={styles.donutRow}>
        <div className={styles.donutWrap}>
          <svg className={styles.donutSvg} viewBox="0 0 148 148" aria-hidden="true">
            <circle cx="74" cy="74" r={radius} fill="none" stroke="#eef0f3" strokeWidth="18" />
            {segments.map(seg => (
              <circle
                key={seg.name}
                cx="74"
                cy="74"
                r={radius}
                fill="none"
                stroke={seg.color}
                strokeWidth="18"
                strokeDasharray={seg.dasharray}
                strokeDashoffset={seg.dashoffset}
                strokeLinecap="butt"
              />
            ))}
          </svg>
          <div className={styles.donutCenter}>
            <span className={styles.donutCenterLabel}>Total</span>
            <span className={styles.donutCenterValue}>{this._formatCurrencyCompact(total)}</span>
          </div>
        </div>

        <div className={styles.legend}>
          {segments.map(seg => (
            <div key={seg.name} className={styles.legendItem}>
              <div className={styles.legendTop}>
                <span className={styles.legendDot} style={{ background: seg.color }} />
                <span>{seg.name}</span>
              </div>
              <span className={styles.legendAmount} style={{ color: seg.color }}>
                {this._formatCurrency(seg.value)}
              </span>
            </div>
          ))}
          <p className={styles.legendMeta}>
            {vendorCount} vendor{vendorCount === 1 ? '' : 's'} · {invoiceCount} invoice
            {invoiceCount === 1 ? '' : 's'}
          </p>
        </div>
      </div>
    );
  };

  private _renderRecentTimesheets = (rows: ITimesheetRow[]): React.ReactNode => {
    if (!rows.length) {
      return <p className={styles.empty}>No timesheet entries yet.</p>;
    }

    return (
      <div className={styles.recentList}>
        {rows.map(row => (
          <div key={row.Id} className={styles.recentItem}>
            <span className={styles.recentLeft}>
              {row.Project || row.Title || 'Timesheet'} {this._formatDate(row.WorkDate)}
            </span>
            <span className={styles.recentRight}>{this._formatHours(row.Hours)}</span>
          </div>
        ))}
      </div>
    );
  };

  private _renderRecentInvoices = (rows: IInvoiceRow[]): React.ReactNode => {
    if (!rows.length) {
      return <p className={styles.empty}>No invoices yet.</p>;
    }

    return (
      <div className={styles.recentList}>
        {rows.map(row => (
          <div key={row.Id} className={styles.recentItem}>
            <span className={styles.recentLeft}>
              {row.Title || 'Invoice'} {row.Vendor || ''} · {this._formatDateShort(row.InvoiceDate)}
            </span>
            <span className={styles.recentRight}>{this._formatCurrency(row.Amount)}</span>
          </div>
        ))}
      </div>
    );
  };

  private _onRefresh = (): void => {
    this._load().catch(() => undefined);
  };

  private _load = async (): Promise<void> => {
    this.setState({ loading: true, error: '' });
    try {
      const data = await this.props.dashboardService.loadDashboard();
      this.setState({ data, loading: false, error: '' });
    } catch (error) {
      this.setState({
        loading: false,
        error: error instanceof Error ? error.message : 'Failed to load dashboard.'
      });
    }
  };

  private _niceMax = (value: number): number => {
    if (value <= 0) {
      return 1;
    }
    const magnitude = Math.pow(10, Math.floor(Math.log10(value)));
    const normalized = value / magnitude;
    let nice: number;
    if (normalized <= 1) {
      nice = 1;
    } else if (normalized <= 2) {
      nice = 2;
    } else if (normalized <= 5) {
      nice = 5;
    } else {
      nice = 10;
    }
    return nice * magnitude;
  };

  private _formatHours = (hours: number): string => {
    const value = Math.round((Number(hours) || 0) * 100) / 100;
    return `${value}h`;
  };

  private _formatCurrency = (amount: number): string => {
    return (Number(amount) || 0).toLocaleString('en-US', {
      style: 'currency',
      currency: 'USD',
      minimumFractionDigits: 2
    });
  };

  private _formatCurrencyCompact = (amount: number): string => {
    const value = Math.round(Number(amount) || 0);
    return `$${value.toLocaleString('en-US')}`;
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

  private _formatDateShort = (value: string): string => {
    if (!value) {
      return '';
    }
    const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(value);
    if (match) {
      const date = new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
      return date.toLocaleDateString('en-US', { month: 'short', day: 'numeric' });
    }
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) {
      return value;
    }
    return date.toLocaleDateString('en-US', { month: 'short', day: 'numeric' });
  };
}
