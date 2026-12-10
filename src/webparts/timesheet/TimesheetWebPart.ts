import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'TimesheetWebPartStrings';
import Timesheet from './components/Timesheet';
import { ITimesheetProps } from './components/ITimesheetProps';
import { TimesheetService } from './services/TimesheetService';
import { registerDocumentUploadAction } from '../../common/registerDocumentUploadAction';

export interface ITimesheetWebPartProps {
  description: string;
}

export default class TimesheetWebPart extends BaseClientSideWebPart<ITimesheetWebPartProps> {

  private _root: Root | undefined;
  private _timesheetService: TimesheetService | undefined;

  protected onInit(): Promise<void> {
    // Fire-and-forget: ensures the A&A Document Upload button is registered on this site.
    registerDocumentUploadAction(this.context).catch(() => undefined);
    return super.onInit();
  }

  public render(): void {
    if (!this._timesheetService) {
      this._timesheetService = new TimesheetService(this.context);
    }

    const element: React.ReactElement<ITimesheetProps> = React.createElement(
      Timesheet,
      {
        userDisplayName: this.context.pageContext.user.displayName,
        siteTitle: this.context.pageContext.web.title,
        timesheetService: this._timesheetService
      }
    );

    if (!this._root) {
      this._root = createRoot(this.domElement);
    }

    this._root.render(element);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    const { semanticColors } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }
  }

  protected onDispose(): void {
    this._root?.unmount();
    this._root = undefined;
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
