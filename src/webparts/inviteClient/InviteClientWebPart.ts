import * as React from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { DisplayMode, Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'InviteClientWebPartStrings';
import InviteClient from './components/InviteClient';
import { IInviteClientProps } from './components/IInviteClientProps';
import { getSiteNaming, InviteClientService } from './services/InviteClientService';

export interface IInviteClientWebPartProps {
  /** Base URL of the Azure Function App, e.g. https://func-client-invite.azurewebsites.net */
  apiBaseUrl: string;
  /** Application ID URI of the API app registration, e.g. api://<client-id> */
  apiResourceUri: string;
}

export default class InviteClientWebPart extends BaseClientSideWebPart<IInviteClientWebPartProps> {

  private _root: Root | undefined;
  private _service: InviteClientService | undefined;
  private _serviceKey = '';

  private _getService(): InviteClientService {
    const apiBaseUrl = (this.properties.apiBaseUrl ?? '').trim();
    const apiResourceUri = (this.properties.apiResourceUri ?? '').trim();
    const key = `${apiBaseUrl}|${apiResourceUri}`;

    if (!this._service || key !== this._serviceKey) {
      this._service = new InviteClientService(this.context, apiBaseUrl, apiResourceUri);
      this._serviceKey = key;
    }
    return this._service;
  }

  public render(): void {
    const element: React.ReactElement<IInviteClientProps> = React.createElement(
      InviteClient,
      {
        service: this._getService(),
        naming: getSiteNaming(this.context.pageContext.site.absoluteUrl),
        pageUrl: `${window.location.origin}${window.location.pathname}`,
        isEditMode: this.displayMode === DisplayMode.Edit
      }
    );

    if (!this._root) {
      this._root = createRoot(this.domElement);
    }

    this._root.render(element);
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
              groupName: strings.ConnectionGroupName,
              groupFields: [
                PropertyPaneTextField('apiBaseUrl', {
                  label: strings.ApiBaseUrlFieldLabel
                }),
                PropertyPaneTextField('apiResourceUri', {
                  label: strings.ApiResourceUriFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
