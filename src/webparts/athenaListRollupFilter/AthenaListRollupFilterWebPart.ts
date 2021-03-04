// SPFx imports
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneDropdown } from '@microsoft/sp-property-pane';

import { escape } from '@microsoft/sp-lodash-subset';
import { JsomLoader } from '../../framework/JsomLoader';

// https://docs.microsoft.com/en-us/sharepoint/dev/spfx/dynamic-data
//Imports For Dynamic Data 
import { IDynamicDataPropertyDefinition, IDynamicDataCallables } from '@microsoft/sp-dynamic-data';
import { DynamicProperty } from '@microsoft/sp-component-base';

// React imports
import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Checkbox } from 'office-ui-fabric-react/lib/Checkbox';

// PnP imports
import { PropertyFieldCollectionData, CustomCollectionFieldType } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';

// Athena imports
import styles from './AthenaListRollupFilterWebPart.module.scss';
import * as strings from 'AthenaListRollupFilterWebPartStrings';
import { IAthenaBaseProperties, AthenaBaseWebPart } from '../../framework/athenaBaseWebPart';

import ManageFilterOptions from './components/ManageFilterOptions';
import ListRollupFilter from './components/ListRollupFilter';
import { IListRollupFilterProps } from './components/ListRollupFilter';
import { IFilterSelected } from '../../models/IFilterSelected';
import { Constants } from '../../framework/Constants';

//
export interface IAthenaListRollupFilterWebPartProps extends IAthenaBaseProperties {
  event: DynamicProperty<any>;
  eventFilterChange: DynamicProperty<any>;
  filterLists: any[];
  filterListsOptions: any;
  selectedFilters: any;
  displayLayout: string;
}

export default class AthenaListRollupFilterWebPart extends AthenaBaseWebPart<IAthenaListRollupFilterWebPartProps> implements IDynamicDataCallables {
  private _selectedEvent: string[];

  private _onConfigure = (): void => {
    this.context.propertyPane.open();
  }

  // Event handler for selecting an event in the list
  private _eventSelected = (eventFilterChange: string[]): void => {
    this._selectedEvent = eventFilterChange;
    this.context.dynamicDataSourceManager.notifyPropertyChanged('eventFilterChange');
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
      }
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
              groupName: strings.FilterGroupName,
              groupFields: [
                PropertyFieldCollectionData("filterLists", {
                  key: "filterLists",
                  label: "",
                  panelHeader: strings.PanelHeaderLabel,
                  panelDescription: strings.PanelDescriptionLabel,
                  manageBtnLabel: strings.FilterButton,
                  value: this.properties.filterLists,
                  fields: [
                    {
                      id: "FilterCatagory",
                      title: strings.PanelFilterTitle,
                      type: CustomCollectionFieldType.string,
                      required: true,
                    },
                    {
                      id: "ControlType",
                      title: strings.PanelFilterControlType,
                      type: CustomCollectionFieldType.dropdown,
                      options: [{ key: Constants.controltypeDropdown, text: strings.ControlDropDown }, { key: Constants.controltypeButtons, text: strings.ControlButtons }],
                      defaultValue: Constants.controltypeButtons,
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
                      id: "ShowLabel",
                      title: strings.PanelFilterShowLabel,
                      type: CustomCollectionFieldType.dropdown,
                      options: [{ key: Constants.valueYes, text: strings.TextYes }, { key: Constants.valueNo, text: strings.TextNo }],
                      defaultValue: Constants.valueYes,
                      required: true,
                    },
                    {
                      id: "FilterOtherFields",
                      title: strings.PanelFilterValues,
                      type: CustomCollectionFieldType.custom,
                      onCustomRender: (field, value, onUpdate, item, itemId, onError) => {
                        return (
                          React.createElement(ManageFilterOptions, {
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
          ]
        }
      ]
    };
  }

  //Triggered when the property pane is first opened
  protected onPropertyPaneConfigurationStart(): void {
  }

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
