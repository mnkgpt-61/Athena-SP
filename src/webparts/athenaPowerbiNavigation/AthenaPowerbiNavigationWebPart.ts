// SPFx imports
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneDropdown, PropertyPaneToggle } from '@microsoft/sp-property-pane';

// https://docs.microsoft.com/en-us/sharepoint/dev/spfx/dynamic-data
//Imports For Dynamic Data
import { IDynamicDataPropertyDefinition, IDynamicDataCallables } from '@microsoft/sp-dynamic-data';
import { DynamicProperty } from '@microsoft/sp-component-base';

// React imports
import * as React from 'react';
import * as ReactDom from 'react-dom';

// PnP imports
import { PropertyFieldCollectionData, CustomCollectionFieldType } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';

// Athena imports
import * as strings from 'AthenaPowerbiNavigationWebPartStrings';
import { IAthenaBaseProperties, AthenaBaseWebPart } from '../../framework/athenaBaseWebPart';

import ManageOptions from './components/ManageOptions';
import PBIAppNavigation from './components/PBIAppNavigation';
import { IPBIAppNavProps } from './components/PBIAppNavigation';
import { Constants } from '../../framework/Constants';
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { AadTokenProvider, AadHttpClient } from "@microsoft/sp-http";
import { Utilities } from '../../framework/Utilities';
import { PowerBiService } from "./../../services/PowerBiService";
//
export interface IPBINavigationWebPartProps extends IAthenaBaseProperties {
  orientationOfNavigation: boolean;
  event: DynamicProperty<any>;
  eventNavigationChange: DynamicProperty<any>;
  navigationItems: any[];
  navigationItemsConfig: any;
  navigationItemsSelected: any;
  context: WebPartContext;
}
var azureAccessToken: string;
var isDDBind = false;

export default class AthenaPowerbiNavigationWebPart extends AthenaBaseWebPart<IPBINavigationWebPartProps> implements IDynamicDataCallables {
  private _selectedEvent: string[];

  private _onConfigure = (): void => {
    this.context.propertyPane.open();
  }

  // Event handler for selecting an event in the list
  private _eventSelected = (eventNavigationChange: string[]): void => {
    this._selectedEvent = eventNavigationChange;
    this.context.dynamicDataSourceManager.notifyPropertyChanged('eventNavigationChange');
  }

  protected async onInit(): Promise<void> {
    this.context.dynamicDataSourceManager.initializeSource(this);
    azureAccessToken = await PowerBiService.GetAccessToken(await this.getTokenProvider());
    return super.onInit();
  }

  // List of dynamic data properties returned by this dynamic data source
  public getPropertyDefinitions(): ReadonlyArray<IDynamicDataPropertyDefinition> {
    return [
      {
        id: 'eventNavigationChange',
        title: 'Navigation Changes'
      },
    ];
  }

  /**
  * Return the current value of the specified dynamic data set
  * @param propertyId ID of the dynamic data set to retrieve the value for
  */
  public getPropertyValue(propertyId: string): any {
    switch (propertyId) {
      case 'eventNavigationChange':
        return JSON.stringify(this._selectedEvent);
    }
    console.error("WebPart Dynamic Data Property ID is not valid [" + propertyId + "]");
    throw new Error("WebPart Dynamic Data Property ID is not valid [" + propertyId + "]");
  }

  public render(): void {
    const doConfigure: boolean = this.properties.navigationItems === undefined || this.properties.navigationItems.length === 0;
    // console.log("PROP: " + JSON.stringify(this.properties));

    const element: React.ReactElement<IPBIAppNavProps> = React.createElement(
      PBIAppNavigation,
      {
        navigationItems: this.properties.navigationItems,
        navigationItemsConfig: this.properties.navigationItemsConfig,
        onEventSelected: this._eventSelected,
        doConfigure: doConfigure,
        onConfigure: this._onConfigure,
        context: this.context,
        orientationOfNavigation:this.properties.orientationOfNavigation
      }
    );

    ReactDom.render(element, this.domElement);
    let appNavigationElement = document.querySelector("[class^='ListRollupFilter']");
    if (appNavigationElement) {
      const allButtons = appNavigationElement.getElementsByTagName("button");
      if (allButtons && allButtons[0]) {
        allButtons[0].click();
        console.log("Button clicked2: ");
      }
    }
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  // @ts-ignore
  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          groups: [
            {
              groupName: strings.AppNavigationGroupName,
              groupFields: [
                PropertyFieldCollectionData("navigationItems", {
                  key: "navigationItems",
                  label: "",
                  panelHeader: strings.PanelHeaderLabel,
                  panelDescription: strings.PanelDescriptionLabel,
                  manageBtnLabel: strings.NavigationButton,
                  value: this.properties.navigationItems,
                  disableItemCreation: false,
                  disableItemDeletion: false,
                  fields: [
                    {
                      id: "NavigationTitle",
                      title: strings.PanelElementTitle,
                      type: CustomCollectionFieldType.string,
                      required: true,
                    },
                    {
                      id: "ReportType",
                      title: strings.PanelReportType,
                      type: CustomCollectionFieldType.dropdown,
                      options: [
                        { key: Constants.reportTypeReport, text: strings.TypeReport },
                        { key: Constants.reportTypeSharedReport, text: strings.TypeSharedReport },
                        { key: Constants.reportTypeDashboard, text: strings.TypeDashboard },
                        { key: Constants.reportTypeDashboardTile, text: strings.TypeTile },
                        { key: Constants.reportTypeReportVisual, text: strings.TypeVisual }
                      ],
                      defaultValue: Constants.reportTypeReport,
                      required: true,
                    },
                    {
                      id: "Configuration",
                      title: strings.PanelConfigurationValues,
                      type: CustomCollectionFieldType.custom,
                      onCustomRender: (field, value, onUpdate, item, itemId, onError) => {
                        return (
                          React.createElement(ManageOptions, {
                            item, // "item": {"uniqueId":"15913bf6-59dc-42ed-8788-569fc2c07f6e","NavigationTitle":"LINE1","ReportType":"report","Configuration":null,"sortIdx":1}
                            field, // "field": { "id": "Configuration", "title": "Configuration", "type": 7 }
                            navigationItemsConfig: this.properties.navigationItemsConfig,
                            token: azureAccessToken,
                            serviceScope: this.context.serviceScope,
                            isDropDownBind: isDDBind,
                            callback: this.callBackfromFilterModal,
                            onChange: (event: React.FormEvent<HTMLInputElement>) => {
                              onUpdate(field.id, event.currentTarget.value);
                              if (event.currentTarget.value != "" && event.currentTarget.value != null && this.properties.navigationItems) {
                                let currentTarget = event.currentTarget;
                                if (currentTarget == null) {
                                  onError(field.id, strings.FilterRequiredMessage);
                                }
                                else {
                                  onError(field.id, strings.FilterRequiredMessageNoTarget);
                                }
                              }
                            }
                          })
                        );
                      }
                    },
                    {
                      id: "ButtonDescription",
                      title: strings.PanelElementDescription,
                      type: CustomCollectionFieldType.string,
                      required: false,
                    },
                  ],
                  disabled: false
                })
              ]
            },
            {
              groupName: strings.PropertyPaneGroupCommunication,
              groupFields: [
                PropertyPaneToggle('orientationOfNavigation', {
                  label: strings.FieldLabelOrientationOfNavigation,
                  checked: false
                }),
              ],
            },
          ]
        }
      ]
    };
  }

  //Triggered when the property pane is first opened
  protected onPropertyPaneConfigurationStart(): void {
    // console.log("WP - onPropertyPaneConfigurationStart");
  }

  // Triggered when the property pane is changed
  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    // console.log("WP - onPropertyPaneFieldChanged - Path: [" + propertyPath + "] - Old: [" + JSON.stringify(oldValue) + "] - New: [" + JSON.stringify(newValue) + "]");
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    if (propertyPath === 'navigationItems') {
      this.render();
      this.context.propertyPane.refresh();
    }
  }

  private async getTokenProvider(): Promise<AadTokenProvider> {
    return this.context.aadTokenProviderFactory.getTokenProvider();
  }

  //callback function from ManageOptions.tsx file
  private callBackfromFilterModal = (navigationItemsConfig: any) => {
    // console.log("WP - callBackfromFilterModal - [" + JSON.stringify(navigationItemsConfig) + "]");
    this.properties.navigationItemsConfig = navigationItemsConfig;
    this.render();
    this.context.propertyPane.refresh();
  }
}
