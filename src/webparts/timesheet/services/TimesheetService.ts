import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface ITimesheetEntry {
  workDate: Date;
  hours: number;
  project: string;
  notes?: string;
}

export interface ITimesheetListItem {
  Id: number;
  Title: string;
  WorkDate: string;
  Hours: number;
  Project: string;
  Created: string;
}

const LIST_TITLE = 'Timesheets';

const REQUIRED_FIELDS: Array<{ internalName: string; schemaXml: string }> = [
  {
    internalName: 'WorkDate',
    schemaXml:
      `<Field Type='DateTime' DisplayName='Work Date' Name='WorkDate' StaticName='WorkDate' Format='DateOnly' Required='TRUE' />`
  },
  {
    internalName: 'Hours',
    schemaXml:
      `<Field Type='Number' DisplayName='Hours' Name='Hours' StaticName='Hours' Required='TRUE' Decimals='2' Min='0' Max='24' />`
  },
  {
    internalName: 'Project',
    schemaXml:
      `<Field Type='Text' DisplayName='Project' Name='Project' StaticName='Project' Required='TRUE' MaxLength='255' />`
  }
];

export class TimesheetService {
  private readonly _webUrl: string;
  private readonly _spHttpClient: SPHttpClient;
  private _ensurePromise: Promise<void> | undefined;

  constructor(context: WebPartContext) {
    this._webUrl = context.pageContext.web.absoluteUrl;
    this._spHttpClient = context.spHttpClient;
  }

  /**
   * Creates the Timesheets list and columns dynamically if they do not exist.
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

  public async createEntry(entry: ITimesheetEntry): Promise<void> {
    await this.ensureList();

    const endpoint = `${this._webUrl}/_api/web/lists/getbytitle('${LIST_TITLE}')/items`;

    // Notes is stored in Title when provided.
    const title = entry.notes?.trim()
      ? `${entry.project.trim()} - ${entry.notes.trim()}`.substring(0, 255)
      : entry.project.trim();

    const workDate = this._toDateOnlyString(entry.workDate);

    const response: SPHttpClientResponse = await this._spHttpClient.post(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: this._jsonHeaders(),
        body: JSON.stringify({
          Title: title,
          WorkDate: workDate,
          Hours: entry.hours,
          Project: entry.project.trim()
        })
      }
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(this._formatError(response.status, errorText));
    }
  }

  public async getEntries(top: number = 100): Promise<ITimesheetListItem[]> {
    await this.ensureList();

    const endpoint =
      `${this._webUrl}/_api/web/lists/getbytitle('${LIST_TITLE}')/items` +
      `?$select=Id,Title,WorkDate,Hours,Project,Created` +
      `&$orderby=WorkDate desc,Created desc&$top=${top}`;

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

    const data = await response.json() as { value: ITimesheetListItem[] };
    return data.value || [];
  }

  private async _ensureListInternal(): Promise<void> {
    const exists = await this._listExists();
    if (!exists) {
      await this._createList();
    }

    const existingFields = await this._getExistingFieldNames();
    for (const field of REQUIRED_FIELDS) {
      if (existingFields.indexOf(field.internalName.toLowerCase()) < 0) {
        await this._createField(field.schemaXml);
      }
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
          Description: 'Stores timesheet entries submitted from the Timesheet web part',
          BaseTemplate: 100,
          AllowContentTypes: true,
          ContentTypesEnabled: false
        })
      }
    );

    if (!response.ok && response.status !== 500 && response.status !== 409) {
      const errorText = await response.text();
      throw new Error(this._formatError(response.status, errorText));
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
