import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField, IPropertyPaneDropdownOption, PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart, WebPartContext } from '@microsoft/sp-webpart-base';

import * as strings from 'AthenaEventRegistrationWebPartStrings';
import AthenaEventRegistration from './components/AthenaEventRegistration';
import { IAthenaEventRegistrationProps } from './components/IAthenaEventRegistrationProps';
import * as ListService from '../../services/ListService';
import { LocalStorageCache } from '../../framework/cache/LocalStorageCache';
import { Constants } from '../../framework/Constants';
import { ApplicationInsights } from '@microsoft/applicationinsights-web';
export interface IAthenaEventRegistrationWebPartProps {
  context: WebPartContext;
  RedirectURL: string;
  EventId: number;
  ListName: string;
  listId: string;
  EventSourceList: string;
  appInsightsProperty:ApplicationInsights;
}

export default class AthenaEventRegistrationWebPart extends BaseClientSideWebPart<IAthenaEventRegistrationWebPartProps> {

  private _listOptions: IPropertyPaneDropdownOption[];
  private _listOptionsLoading: boolean = true;
  private defaultListKeyValue: string = "KEY_HEADERTEXT_LIST";
  private dataService: ListService.ListService;
  private _appInsights: ApplicationInsights;
  protected async onInit(): Promise<void> {
    const urlParams = new URLSearchParams(window.location.search);
    this.properties.EventId = parseInt(urlParams.get("EventID"));
    this.properties.EventSourceList = urlParams.get("EventSourceList");
    const localCache = new LocalStorageCache();
    let appInstrumentkey = localCache.get(Constants.athenaInstrumentKey + this.context.pageContext.web.absoluteUrl.split("sites/")[1]);
    if (appInstrumentkey == null) {
        let dataService = new ListService.ListService(this.context, this.context.serviceScope);
        await dataService.getConfigFilesFromFolder(this.context.pageContext.web.absoluteUrl, this.context.pageContext.web.serverRelativeUrl + Constants.configUrl, Constants.athenaInstrumentKey)
            .then((keyFetched: string) => {appInstrumentkey = keyFetched;})
            .catch((err) => {
                console.error("ERROR Getting Config json: " + JSON.stringify(err));
            });
    }
    this.properties.appInsightsProperty = new ApplicationInsights({config: {instrumentationKey: appInstrumentkey}});
    this.properties.appInsightsProperty.loadAppInsights();
    return super.onInit();
  }

  public render(): void {
    const element: React.ReactElement<IAthenaEventRegistrationProps> = React.createElement(
      AthenaEventRegistration,
      {
        context: this.context,
        UserId: this.context.pageContext.legacyPageContext["userId"],
        UserMail: this.context.pageContext.user.loginName,
        EventId: this.properties.EventId,
        RedirectUrl: this.properties.RedirectURL,
        listName: this.properties.ListName,
        eventSourceList: this.properties.EventSourceList,
        appInsightsProperty:this.properties.appInsightsProperty
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected onPropertyPaneConfigurationStart(): void {
    this.context.statusRenderer.displayLoadingIndicator(this.domElement, "");
    this.dataService = new ListService.ListService(this.context, this.context.serviceScope);
    this.dataService.getListNames(strings.listNameLabel, this.defaultListKeyValue, "")
      .then((lists: IPropertyPaneDropdownOption[]) => {
        this._listOptions = lists;
        this.context.propertyPane.refresh();
        this._listOptionsLoading = false;
      });
  }
  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    if (propertyPath === 'listId') {
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
      this.properties.ListName = "";
      (this._listOptions).forEach(list => {
        if (list.key == newValue) {
          this.properties.ListName = list.text;
          return true;
        }
      });
    }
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
                PropertyPaneDropdown('listId', {
                  label: strings.listNameLabel,
                  options: this._listOptions,
                  disabled: this._listOptionsLoading,
                  selectedKey: (this.properties.listId && this.properties.listId.length > 0 ? this.properties.listId : this.defaultListKeyValue)
                }),
                PropertyPaneTextField('RedirectURL', {
                  label: strings.RedirectURLFieldLabel,
                  placeholder: "https://pandoranet.sharepoint.com/sites/athena/SitePages/Events.aspx",
                  resizable: true
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
