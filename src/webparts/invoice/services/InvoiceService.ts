import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export type InvoiceStatus = 'Draft' | 'Submitted' | 'Approved' | 'Paid' | 'Overdue';

export interface IInvoiceEntry {
  invoiceNumber: string;
  invoiceDate: Date;
  vendor: string;
  amount: number;
  status: InvoiceStatus;
  dueDate?: Date;
  poNumber?: string;
  transactionId?: string;
  notes?: string;
}

export interface IInvoiceListItem {
  Id: number;
  Title: string;
  InvoiceDate: string;
  Vendor: string;
  Amount: number;
  InvoiceStatus: string;
  DueDate?: string;
  PONumber?: string;
  TransactionId?: string;
  InvoiceNotes?: string;
  Created: string;
}

const LIST_TITLE = 'Invoice Entries';

const REQUIRED_FIELDS: Array<{ internalName: string; schemaXml: string }> = [
  {
    internalName: 'InvoiceDate',
    schemaXml:
      `<Field Type='DateTime' DisplayName='Invoice Date' Name='InvoiceDate' StaticName='InvoiceDate' Format='DateOnly' Required='TRUE' />`
  },
  {
    internalName: 'Vendor',
    schemaXml:
      `<Field Type='Text' DisplayName='Vendor' Name='Vendor' StaticName='Vendor' Required='TRUE' MaxLength='255' />`
  },
  {
    internalName: 'Amount',
    schemaXml:
      `<Field Type='Currency' DisplayName='Amount' Name='Amount' StaticName='Amount' Required='TRUE' Decimals='2' Min='0' />`
  },
  {
    internalName: 'InvoiceStatus',
    schemaXml:
      `<Field Type='Choice' DisplayName='Status' Name='InvoiceStatus' StaticName='InvoiceStatus' Required='TRUE' Format='Dropdown'>` +
      `<Default>Draft</Default>` +
      `<CHOICES>` +
      `<CHOICE>Draft</CHOICE>` +
      `<CHOICE>Submitted</CHOICE>` +
      `<CHOICE>Approved</CHOICE>` +
      `<CHOICE>Paid</CHOICE>` +
      `<CHOICE>Overdue</CHOICE>` +
      `</CHOICES>` +
      `</Field>`
  },
  {
    internalName: 'DueDate',
    schemaXml:
      `<Field Type='DateTime' DisplayName='Due Date' Name='DueDate' StaticName='DueDate' Format='DateOnly' Required='FALSE' />`
  },
  {
    internalName: 'PONumber',
    schemaXml:
      `<Field Type='Text' DisplayName='PO Number' Name='PONumber' StaticName='PONumber' Required='FALSE' MaxLength='100' />`
  },
  {
    internalName: 'TransactionId',
    schemaXml:
      `<Field Type='Text' DisplayName='Transaction ID' Name='TransactionId' StaticName='TransactionId' Required='FALSE' MaxLength='100' />`
  },
  {
    internalName: 'InvoiceNotes',
    schemaXml:
      `<Field Type='Note' DisplayName='Notes' Name='InvoiceNotes' StaticName='InvoiceNotes' Required='FALSE' NumLines='6' RichText='FALSE' />`
  }
];

export class InvoiceService {
  private readonly _webUrl: string;
  private readonly _spHttpClient: SPHttpClient;
  private _ensurePromise: Promise<void> | undefined;

  constructor(context: WebPartContext) {
    this._webUrl = context.pageContext.web.absoluteUrl;
    this._spHttpClient = context.spHttpClient;
  }

  /**
   * Creates the Invoice Entries list and columns dynamically if they do not exist.
   * Owners/admins create the list; customers only need read/write on existing items.
   */
  public ensureList(): Promise<void> {
    if (!this._ensurePromise) {
      this._ensurePromise = this._ensureListInternal().catch(error => {
        this._ensurePromise = undefined;
        throw error;
      });
    }
    return this._ensurePromise;
  }

  public async createEntry(entry: IInvoiceEntry): Promise<void> {
    await this.ensureListReadyForItems();

    const endpoint = `${this._webUrl}/_api/web/lists/getbytitle('${LIST_TITLE}')/items`;

    const bodyPayload: { [key: string]: string | number } = {
      Title: entry.invoiceNumber.trim(),
      InvoiceDate: this._toDateOnlyString(entry.invoiceDate),
      Vendor: entry.vendor.trim(),
      Amount: entry.amount,
      InvoiceStatus: entry.status,
      PONumber: entry.poNumber?.trim() || '',
      TransactionId: entry.transactionId?.trim() || '',
      InvoiceNotes: entry.notes?.trim() || ''
    };

    if (entry.dueDate) {
      bodyPayload.DueDate = this._toDateOnlyString(entry.dueDate);
    }

    const response: SPHttpClientResponse = await this._spHttpClient.post(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: this._jsonHeaders(),
        body: JSON.stringify(bodyPayload)
      }
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(this._formatError(response.status, errorText));
    }
  }

  public async getEntries(top: number = 100): Promise<IInvoiceListItem[]> {
    await this.ensureListReadyForItems();

    const endpoint =
      `${this._webUrl}/_api/web/lists/getbytitle('${LIST_TITLE}')/items` +
      `?$select=Id,Title,InvoiceDate,Vendor,Amount,InvoiceStatus,DueDate,PONumber,TransactionId,InvoiceNotes,Created` +
      `&$orderby=InvoiceDate desc,Created desc&$top=${top}`;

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
      const errorText = await response.text();
      throw new Error(this._formatError(response.status, errorText));
    }

    const data = await response.json() as { value: IInvoiceListItem[] };
    return data.value || [];
  }

  /**
   * Prefer full ensure (owners). If the caller cannot manage lists (customers),
   * only verify the list is reachable for item read/write.
   */
  private async ensureListReadyForItems(): Promise<void> {
    try {
      await this.ensureList();
      return;
    } catch {
      // Customer users cannot create lists/columns — fall through.
    }

    const exists = await this._listExists();
    if (!exists) {
      throw new Error(
        `The "${LIST_TITLE}" list is not available. Ask a site owner to open the Invoices page once to create it.`
      );
    }
  }

  private async _ensureListInternal(): Promise<void> {
    const exists = await this._listExists();
    if (!exists) {
      await this._createList();
    }

    try {
      const existingFields = await this._getExistingFieldNames();
      for (const field of REQUIRED_FIELDS) {
        if (existingFields.indexOf(field.internalName.toLowerCase()) < 0) {
          await this._createField(field.schemaXml);
        }
      }
    } catch {
      // List exists but caller cannot manage fields (typical for customers) — OK.
    }
  }

  private async _listExists(): Promise<boolean> {
    const endpoint = `${this._webUrl}/_api/web/lists/getbytitle('${LIST_TITLE}')?$select=Id,Title`;
    const response = await this._spHttpClient.get(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: 'application/json;odata=nometadata'
        }
      }
    );

    if (response.ok) {
      return true;
    }
    if (response.status === 404) {
      return false;
    }
    // 401/403: list may exist but this user cannot manage it — treat as present for item ops.
    if (response.status === 401 || response.status === 403) {
      return true;
    }

    const errorText = await response.text();
    throw new Error(this._formatError(response.status, errorText));
  }

  private async _createList(): Promise<void> {
    const endpoint = `${this._webUrl}/_api/web/lists`;
    const response = await this._spHttpClient.post(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: this._jsonHeaders(),
        body: JSON.stringify({
          Title: LIST_TITLE,
          Description: 'Stores invoices created from the Invoice web part',
          BaseTemplate: 100,
          AllowContentTypes: true,
          ContentTypesEnabled: false
        })
      }
    );

    if (!response.ok) {
      const errorText = await response.text();
      // If another request created it first, continue.
      if (response.status !== 500 && response.status !== 409) {
        throw new Error(this._formatError(response.status, errorText));
      }
    }
  }

  private async _getExistingFieldNames(): Promise<string[]> {
    const endpoint =
      `${this._webUrl}/_api/web/lists/getbytitle('${LIST_TITLE}')/fields` +
      `?$select=InternalName&$filter=Hidden eq false`;

    const response = await this._spHttpClient.get(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: 'application/json;odata=nometadata'
        }
      }
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(this._formatError(response.status, errorText));
    }

    const data = await response.json() as { value: Array<{ InternalName: string }> };
    return (data.value || []).map(field => (field.InternalName || '').toLowerCase());
  }

  private async _createField(schemaXml: string): Promise<void> {
    const endpoint = `${this._webUrl}/_api/web/lists/getbytitle('${LIST_TITLE}')/fields/createfieldasxml`;
    const response = await this._spHttpClient.post(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: this._jsonHeaders(),
        body: JSON.stringify({
          parameters: {
            SchemaXml: schemaXml,
            Options: 8
          }
        })
      }
    );

    if (!response.ok) {
      const errorText = await response.text();
      // Ignore "field already exists" race conditions.
      if (errorText.indexOf('already exists') >= 0 || response.status === 400) {
        return;
      }
      throw new Error(this._formatError(response.status, errorText));
    }
  }

  private _jsonHeaders(): { [key: string]: string } {
    return {
      Accept: 'application/json;odata=nometadata',
      'Content-Type': 'application/json;odata=nometadata',
      'odata-version': ''
    };
  }

  private _toDateOnlyString(date: Date): string {
    const year = date.getFullYear();
    const monthNum = date.getMonth() + 1;
    const dayNum = date.getDate();
    const month = monthNum < 10 ? `0${monthNum}` : `${monthNum}`;
    const day = dayNum < 10 ? `0${dayNum}` : `${dayNum}`;
    return `${year}-${month}-${day}T12:00:00`;
  }

  private _formatError(status: number, body: string): string {
    if (status === 404) {
      return `The "${LIST_TITLE}" list was not found and could not be created. Check that you have permission to create lists on this site.`;
    }

    try {
      const parsed = JSON.parse(body) as {
        error?: { message?: string | { value?: string } };
        'odata.error'?: { message?: { value?: string } | string };
      };

      const odataMessage = parsed?.['odata.error']?.message;
      if (typeof odataMessage === 'string' && odataMessage) {
        return odataMessage;
      }
      if (odataMessage && typeof odataMessage === 'object' && odataMessage.value) {
        return odataMessage.value;
      }

      const message = parsed?.error?.message;
      if (typeof message === 'string') {
        return message;
      }
      if (message && typeof message === 'object' && message.value) {
        return message.value;
      }
    } catch {
      // fall through
    }

    return `SharePoint request failed (${status}). ${body || ''}`.trim();
  }
}
