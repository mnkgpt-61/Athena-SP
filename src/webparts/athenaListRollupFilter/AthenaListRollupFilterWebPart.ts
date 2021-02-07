// SPFx imports
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration } from '@microsoft/sp-property-pane';
import { escape } from '@microsoft/sp-lodash-subset';
import { JsomLoader } from '../../framework/JsomLoader';

//Imports For Dynamic Data 
import { IDynamicDataPropertyDefinition, IDynamicDataCallables } from '@microsoft/sp-dynamic-data';
import { DynamicProperty } from '@microsoft/sp-component-base';

// React imports
import * as React from 'react';
import * as ReactDom from 'react-dom';

// PnP imports
import { PropertyFieldCollectionData, CustomCollectionFieldType } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';

// Athena imports
import styles from './AthenaListRollupFilterWebPart.module.scss';
import * as strings from 'AthenaListRollupFilterWebPartStrings';
import { IAthenaBaseProperties, AthenaBaseWebPart } from '../../framework/athenaBaseWebPart';

import ManageFilterOptions from './components/ManageFilterOptions';
import ListRollupFilter from './components/ListRollupFilter';
import { IListRollupFilterProps } from './components/IListRollupFilterProps';

//
export interface IAthenaListRollupFilterWebPartProps extends IAthenaBaseProperties {
  event: DynamicProperty<any>;
  eventUserFilterChange: DynamicProperty<any>;
  // searchText: DynamicProperty<any>;
  filterLists: any[];
  filterListsOptions: any;
  selectedFilters: any;
}

export default class AthenaListRollupFilterWebPart extends AthenaBaseWebPart<IAthenaListRollupFilterWebPartProps> implements IDynamicDataCallables {
  private _selectedEvent: any;

  public render(): void {
    const element: React.ReactElement<IListRollupFilterProps> = React.createElement(
      ListRollupFilter,
      {
        filterLists: this.properties.filterLists,
        filterListsOptions: this.properties.filterListsOptions,
        onEventSelected: this._eventSelected
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  // Event handler for selecting an event in the list
  private _eventSelected = (eventUserFilterChange: any): void => {
    console.log("_eventSelected");
    console.log("_eventSelected: [" + eventUserFilterChange + "]");
    console.log("_eventSelected: [" + typeof eventUserFilterChange + "]");
    console.log("_eventSelected: [" + eventUserFilterChange.type + "]");
    console.log("_eventSelected: [" + Object.getOwnPropertyNames(eventUserFilterChange) + "]");
    console.log("_eventSelected: [" + JSON.stringify(Object.getOwnPropertyNames(eventUserFilterChange)) + "]");

    this._selectedEvent = eventUserFilterChange;
    // Notify subscribers that the selected event has changed
    this.context.dynamicDataSourceManager.notifyPropertyChanged('eventUserFilterChange');
  }
  protected onInit(): Promise<void> {
    // Register this web part as dynamic data source
    this.context.dynamicDataSourceManager.initializeSource(this);
    return super.onInit();
  }

  // List of dynamic data properties returned by this dynamic data source
  public getPropertyDefinitions(): ReadonlyArray<IDynamicDataPropertyDefinition> {
    return [
      {
        id: 'eventUserFilterChange',
        title: 'UserFilterChange'
      }
    ];
  }

  /**
  * Return the current value of the specified dynamic data set
  * @param propertyId ID of the dynamic data set to retrieve the value for
  */
  public getPropertyValue(propertyId: string): any {
    switch (propertyId) {
      case 'eventUserFilterChange':
        return this._selectedEvent;
    }
    throw new Error('Unknown property id');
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
                      id: "MultiSelect",
                      title: strings.PanelFilterMultiSelect,
                      type: CustomCollectionFieldType.dropdown,
                      options: [{ key: 'Yes', text: strings.TextYes }, { key: 'No', text: strings.TextNo }],
                      defaultValue: "No",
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
            }
          ]
        }
      ]
    };
  }

  //callback function from ManageFilterValues.tsx file
  private callBackfromFilterModal = (filterListsOptions: any) => {
    this.properties.filterListsOptions = filterListsOptions;
    this.render();
    this.context.propertyPane.refresh();
  }
}
