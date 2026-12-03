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

export class TimesheetService {
  private readonly _webUrl: string;
  private readonly _spHttpClient: SPHttpClient;

  constructor(context: WebPartContext) {
    this._webUrl = context.pageContext.web.absoluteUrl;
    this._spHttpClient = context.spHttpClient;
  }

  public async createEntry(entry: ITimesheetEntry): Promise<void> {
    const endpoint = `${this._webUrl}/_api/web/lists/getbytitle('${LIST_TITLE}')/items`;

    // Notes is stored in Title when provided (avoids missing 'Notes' column 400 errors).
    const title = entry.notes?.trim()
      ? `${entry.project.trim()} - ${entry.notes.trim()}`.substring(0, 255)
      : entry.project.trim();

    const body = JSON.stringify({
      Title: title,
      WorkDate: entry.workDate.toISOString(),
      Hours: entry.hours,
      Project: entry.project.trim()
    });

    const response: SPHttpClientResponse = await this._spHttpClient.post(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-Type': 'application/json;odata=nometadata',
          'odata-version': ''
        },
        body
      }
    );

    if (!response.ok) {
      const errorText = await response.text();
      throw new Error(this._formatError(response.status, errorText));
    }
  }

  public async getEntries(top: number = 100): Promise<ITimesheetListItem[]> {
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

  private _formatError(status: number, body: string): string {
    if (status === 404) {
      return `The "${LIST_TITLE}" list was not found on this site. Create it first (see README).`;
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
