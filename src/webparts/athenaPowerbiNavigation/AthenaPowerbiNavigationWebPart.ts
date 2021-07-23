// SPFx imports
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneDropdown } from '@microsoft/sp-property-pane';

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

import ManageConfigurationOptions from './components/ManageFilterOptions';
import ListRollupFilter from './components/ListRollupFilter';
import { IListRollupFilterProps } from './components/ListRollupFilter';
import { Constants } from '../../framework/Constants';

//
export interface IAthenaPowerbiNavigationWebPartProps extends IAthenaBaseProperties {
  event: DynamicProperty<any>;
  eventFilterChange: DynamicProperty<any>;
  filterLists: any[];
  filterListsOptions: any;
  selectedFilters: any;
  displayLayout: string;
}

export default class AthenaPowerbiNavigationWebPart extends AthenaBaseWebPart<IAthenaPowerbiNavigationWebPartProps> implements IDynamicDataCallables {
  private _selectedEvent: string[];

  private _onConfigure = (): void => {
    this.context.propertyPane.open();
  }

  // Event handler for selecting an event in the list
  private _eventSelected = (eventFilterChange: string[]): void => {
    this._selectedEvent = eventFilterChange;
    this.context.dynamicDataSourceManager.notifyPropertyChanged('eventFilterChange');
    this.context.dynamicDataSourceManager.notifyPropertyChanged('location');
  }

  protected onInit(): Promise<void> {
    this.context.dynamicDataSourceManager.initializeSource(this);
    return super.onInit();
  }

  // List of dynamic data properties returned by this dynamic data source
  public getPropertyDefinitions(): ReadonlyArray<IDynamicDataPropertyDefinition> {
    return [
      {
        id: 'eventFilterChange',
        title: 'Filter Changes'
      },
    ];
  }

  /**
  * Return the current value of the specified dynamic data set
  * @param propertyId ID of the dynamic data set to retrieve the value for
  */
  public getPropertyValue(propertyId: string): any {
    switch (propertyId) {
      case 'eventFilterChange':
        return JSON.stringify(this._selectedEvent);
    }
    console.error("WebPart Dynamic Data Property ID is not valid [" + propertyId + "]");
    throw new Error("WebPart Dynamic Data Property ID is not valid [" + propertyId + "]");
  }

  public render(): void {
    const doConfigure: boolean = this.properties.filterLists === undefined || this.properties.filterLists.length === 0;
    const element: React.ReactElement<IListRollupFilterProps> = React.createElement(
      ListRollupFilter,
      {
        filterLists: this.properties.filterLists,
        filterListsOptions: this.properties.filterListsOptions,
        onEventSelected: this._eventSelected,
        doConfigure: doConfigure,
        onConfigure: this._onConfigure,
        displayLayout: this.properties.displayLayout
      }
    );

    let listRollupelement = document.querySelector("[class^='ListRollupFilter']");
    let allButtons = listRollupelement.getElementsByTagName("button");
   // allButtons[0].click();
    
    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  // https://dreamsof.dev/2020-09-21-typescript-upgrade-breaking-dataversion-get-override-spfx11/
  // @ts-ignore
  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  ///
  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          groups: [
            {
              groupName: strings.AppNavigationGroupName,
              groupFields: [
                PropertyFieldCollectionData("filterLists", {
                  key: "filterLists",
                  label: "",
                  panelHeader: strings.PanelHeaderLabel,
                  panelDescription: strings.PanelDescriptionLabel,
                  manageBtnLabel: strings.NavigationButton,
                  value: this.properties.filterLists,
                  fields: [
                    {
                      id: "FilterCatagory",
                      title: strings.PanelElementTitle,
                      type: CustomCollectionFieldType.string,
                      required: true,
                    },
                    /*
                    {
                      id: "Title",
                      title: strings.PanelElementTitle,
                      type: CustomCollectionFieldType.string,
                      required: true,
                    },
                    */
                    {
                      id: "ReportType",
                      title: strings.PanelReportType,
                      type: CustomCollectionFieldType.dropdown,
                      options: [{ key: Constants.reportTypeReport, text: strings.TypeReport}, { key: Constants.reportTypeSharedReport, text: strings.TypeSharedReport }, { key: Constants.reportTypeDashboard, text: strings.TypeDashboard }, { key: Constants.reportTypeDashboardTile, text: strings.TypeTile }, { key: Constants.reportTypeReportVisual, text: strings.TypeVisual }],
                      defaultValue: Constants.reportTypeReport,
                      required: true,
                    },
                    {
                      id: "MultiSelect",
                      title: strings.PanelFilterMultiSelect,
                      type: CustomCollectionFieldType.dropdown,
                      options: [{ key: Constants.valueYes, text: strings.TextYes }, { key: Constants.valueNo, text: strings.TextNo }],
                      defaultValue: Constants.valueNo,
                      required: true,
                    },
                    {
                      id: "Configuration",
                      title: strings.PanelConfigurationValues,
                      type: CustomCollectionFieldType.custom,
                      onCustomRender: (field, value, onUpdate, item, itemId, onError) => {
                        return (
                          React.createElement(ManageConfigurationOptions, {
                            item,
                            field,
                            filterListsOptions: this.properties.filterListsOptions,
                            callback: this.callBackfromFilterModal,
                            onChange: (event: React.FormEvent<HTMLInputElement>) => {
                              onUpdate(field.id, event.currentTarget.value);
                              if (event.currentTarget.value != "" && event.currentTarget.value != null && this.properties.filterLists) {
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
                    }
                  ],
                  disabled: false
                })
              ]
            },
            /*
            {
              groupName: strings.FilterGroupName,
              groupFields: [
                PropertyPaneDropdown('displayLayout', {
                  label: strings.DisplayLayoutLabel,
                  options: [{ key: Constants.layoutHorisontal, text: strings.DisplayLayoutHorizontalLabel }, { key: Constants.layoutVertical, text: strings.DisplayLayoutVerticalLabel }],
                  selectedKey: Constants.layoutHorisontal
                })
              ]
            }
            */
          ]
        }
      ]
    };
  }

  //Triggered when the property pane is first opened
  protected onPropertyPaneConfigurationStart(): void {
  }

  // Triggered when the property pane is changed
  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    if (propertyPath === 'filterLists') {
      this.render();
      this.context.propertyPane.refresh();
    }
  }

  //callback function from ManageFilterValues.tsx file
  private callBackfromFilterModal = (filterListsOptions: any) => {
    this.properties.filterListsOptions = filterListsOptions;
    this.render();
    this.context.propertyPane.refresh();
  }
}
