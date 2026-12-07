import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface ITimesheetRow {
  Id: number;
  Title: string;
  WorkDate: string;
  Hours: number;
  Project: string;
  Created: string;
}

export interface IInvoiceRow {
  Id: number;
  Title: string;
  InvoiceDate: string;
  Vendor: string;
  Amount: number;
  InvoiceStatus: string;
  DueDate?: string;
  Created: string;
}

export interface INamedValue {
  name: string;
  value: number;
  color: string;
}

export interface IDashboardData {
  timesheetRows: ITimesheetRow[];
  invoiceRows: IInvoiceRow[];
  timesheetAvailable: boolean;
  invoiceAvailable: boolean;
  timesheetError?: string;
  invoiceError?: string;
}

const TIMESHEET_LIST = 'Timesheets';
const INVOICE_LIST = 'Invoice Entries';

const CHART_COLORS = ['#5c46d1', '#107c6e', '#a44c10', '#db2777', '#2563eb', '#ca8a04'];

export class DashboardService {
  private readonly _webUrl: string;
  private readonly _spHttpClient: SPHttpClient;

  constructor(context: WebPartContext) {
    this._webUrl = context.pageContext.web.absoluteUrl;
    this._spHttpClient = context.spHttpClient;
  }

  public async loadDashboard(): Promise<IDashboardData> {
    const [timesheetResult, invoiceResult] = await Promise.all([
      this._safeGetTimesheets(),
      this._safeGetInvoices()
    ]);

    return {
      timesheetRows: timesheetResult.rows,
      invoiceRows: invoiceResult.rows,
      timesheetAvailable: timesheetResult.available,
      invoiceAvailable: invoiceResult.available,
      timesheetError: timesheetResult.error,
      invoiceError: invoiceResult.error
    };
  }

  public summarizeTimesheets(rows: ITimesheetRow[]): {
    totalHours: number;
    entryCount: number;
    projectCount: number;
    byProject: INamedValue[];
    recent: ITimesheetRow[];
  } {
    const projectMap: { [name: string]: number } = {};
    let totalHours = 0;

    rows.forEach(row => {
      const hours = Number(row.Hours) || 0;
      totalHours += hours;
      const project = (row.Project || row.Title || 'Untitled').trim();
      projectMap[project] = (projectMap[project] || 0) + hours;
    });

    const byProject = Object.keys(projectMap)
      .sort((a, b) => projectMap[b] - projectMap[a])
      .slice(0, 5)
      .map((name, index) => ({
        name,
        value: projectMap[name],
        color: CHART_COLORS[index % CHART_COLORS.length]
      }));

    const recent = rows.slice().sort((a, b) => this._dateSort(b.WorkDate) - this._dateSort(a.WorkDate)).slice(0, 5);

    return {
      totalHours,
      entryCount: rows.length,
      projectCount: Object.keys(projectMap).length,
      byProject,
      recent
    };
  }

  public summarizeInvoices(rows: IInvoiceRow[]): {
    totalAmount: number;
    paidAmount: number;
    outstandingAmount: number;
    invoiceCount: number;
    paidCount: number;
    outstandingCount: number;
    vendorCount: number;
    byStatus: INamedValue[];
    recent: IInvoiceRow[];
  } {
    let totalAmount = 0;
    let paidAmount = 0;
    let outstandingAmount = 0;
    let paidCount = 0;
    let outstandingCount = 0;
    const vendors: { [name: string]: boolean } = {};
    const statusMap: { [name: string]: number } = {};

    rows.forEach(row => {
      const amount = Number(row.Amount) || 0;
      totalAmount += amount;
      const status = (row.InvoiceStatus || 'Draft').trim() || 'Draft';
      statusMap[status] = (statusMap[status] || 0) + amount;
      vendors[(row.Vendor || 'Unknown').trim()] = true;

      if (status.toLowerCase() === 'paid') {
        paidAmount += amount;
        paidCount += 1;
      } else {
        outstandingAmount += amount;
        outstandingCount += 1;
      }
    });

    const statusColors: { [key: string]: string } = {
      Paid: '#107c6e',
      Approved: '#2563eb',
      Submitted: '#a44c10',
      Draft: '#d97706',
      Overdue: '#dc2626'
    };

    const byStatus = Object.keys(statusMap)
      .sort((a, b) => statusMap[b] - statusMap[a])
      .map((name, index) => ({
        name,
        value: statusMap[name],
        color: statusColors[name] || CHART_COLORS[index % CHART_COLORS.length]
      }));

    const recent = rows.slice().sort((a, b) => this._dateSort(b.InvoiceDate) - this._dateSort(a.InvoiceDate)).slice(0, 5);

    return {
      totalAmount,
      paidAmount,
      outstandingAmount,
      invoiceCount: rows.length,
      paidCount,
      outstandingCount,
      vendorCount: Object.keys(vendors).length,
      byStatus,
      recent
    };
  }

  private async _safeGetTimesheets(): Promise<{ rows: ITimesheetRow[]; available: boolean; error?: string }> {
    try {
      const rows = await this._getListItems<ITimesheetRow>(
        TIMESHEET_LIST,
        'Id,Title,WorkDate,Hours,Project,Created',
        'WorkDate desc'
      );
      return { rows, available: true };
    } catch (error) {
      return {
        rows: [],
        available: false,
        error: error instanceof Error ? error.message : 'Unable to load timesheets.'
      };
    }
  }

  private async _safeGetInvoices(): Promise<{ rows: IInvoiceRow[]; available: boolean; error?: string }> {
    try {
      const rows = await this._getListItems<IInvoiceRow>(
        INVOICE_LIST,
        'Id,Title,InvoiceDate,Vendor,Amount,InvoiceStatus,DueDate,Created',
        'InvoiceDate desc'
      );
      return { rows, available: true };
    } catch (error) {
      return {
        rows: [],
        available: false,
        error: error instanceof Error ? error.message : 'Unable to load invoices.'
      };
    }
  }

  private async _getListItems<T>(
    listTitle: string,
    select: string,
    orderBy: string
  ): Promise<T[]> {
    const endpoint =
      `${this._webUrl}/_api/web/lists/getbytitle('${listTitle}')/items` +
      `?$select=${select}&$orderby=${orderBy}&$top=200`;

    const response: SPHttpClientResponse = await this._spHttpClient.get(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: 'application/json;odata=nometadata'
        }
      }
    );

    if (!response.ok) {
      if (response.status === 404) {
        throw new Error(`List "${listTitle}" not found yet. Open the related page once to create it.`);
      }
      const text = await response.text();
      throw new Error(text || `Failed to load ${listTitle}`);
    }

    const data = await response.json() as { value: T[] };
    return data.value || [];
  }

  private _dateSort(value: string): number {
    const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(value || '');
    if (match) {
      return Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
    }
    const date = new Date(value);
    return Number.isNaN(date.getTime()) ? 0 : date.getTime();
  }
}
