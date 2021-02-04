import { Guid, Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneDropdown, IPropertyPaneDropdownOption, PropertyPaneSlider, PropertyPaneToggle } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { escape } from '@microsoft/sp-lodash-subset';
import styles from './AthenaListRollupWebPart.module.scss';
import * as strings from 'AthenaListRollupWebPartStrings';
import { AthenaBaseHandlebarWebPart, IAthenaBaseHandlebarProperties } from '../../framework/athenaBaseHandlebarWebPart';
import HandlebarUtilities from '../../framework/HandlebarUtilities';
import * as ListService from '../../services/ListService';
import { Utilities } from '../../framework/Utilities';
import { IColumnModel } from '../../models/IColumnModel';
import { PropertyFieldMultiSelect } from '@pnp/spfx-property-controls/lib/PropertyFieldMultiSelect';
import { PropertyFieldCollectionData, CustomCollectionFieldType } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';
import * as React from 'react';
import * as ReactDOM from 'react-dom';

export interface IAthenaListRollupWebPartProps extends IAthenaBaseHandlebarProperties {
  listName: string;
  listId: string;
  columnNames: string[];
  orderByToggle: string;
  orderByColumn: string;
  orderByAscToggle: string;
  filterByToggle: string;
  filterByCollectionData: any[];
  itemCount: string;
}

export default class AthenaListRollupWebPart extends AthenaBaseHandlebarWebPart<IAthenaListRollupWebPartProps> {
  private _listOptions: IPropertyPaneDropdownOption[];
  private _listOptionsDisabled: boolean = true;
  private _columnOptions: IPropertyPaneDropdownOption[] = [];
  private _columnOptionsDisabled: boolean = true;
  private dataService: ListService.ListService;
  private _templateOptions: IPropertyPaneDropdownOption[];
  private _templateOptionsDisabled: boolean = true;
  private defaultListKeyValue: string = "KEY_HEADERTEXT_LIST";
  private defaultTemplateKeyValue: string = "KEY_HEADERTEXT_TEMPLATE";
  private _orderByDirectionOptions: IPropertyPaneDropdownOption[] = [{ key: "asc", text: strings.OrderAscLabel }, { key: "desc", text: strings.OrderDescLabel }];

  public async render(): Promise<void> {
    this.context.statusRenderer.displayLoadingIndicator(this.domElement, "Loading");
    this.transformString({ "name": "John Doe", "title": "Something" }, "<div>Name: {{name}} - Title: {{title}}</div>").then((value: string) => {
      this.context.statusRenderer.clearLoadingIndicator(this.domElement);
      this.domElement.innerHTML = '<div class="${ styles.athenaListRollup }">' + value + '</div>';
    });
  }

  // https://dreamsof.dev/2020-09-21-typescript-upgrade-breaking-dataversion-get-override-spfx11/
  // @ts-ignore
  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  //Triggered when the property pane is first opened
  protected onPropertyPaneConfigurationStart(): void {
    let siteurl: string = Utilities.getCurrentSiteCollectionUrl();
    let siterelativeurl: string = Utilities.getCurrentSiteRelativeCollectionUrl();
    this._listOptionsDisabled = true;
    this._columnOptionsDisabled = true;
    this._templateOptionsDisabled = true;
    if (this.properties.itemCount === undefined) {
      this.properties.itemCount = "5";
    }
    this.context.statusRenderer.displayLoadingIndicator(this.domElement, strings.LoadingMessage);
    this.dataService = new ListService.ListService(this.context, this.context.serviceScope);
    this.dataService.getListNames(strings.ddlSelectListDefaultLabel, this.defaultListKeyValue, "")
      .then((lists: IPropertyPaneDropdownOption[]) => {
        console.log("Loaded lists - FIRST");
        this._listOptions = lists;
        this._listOptionsDisabled = false;
        this.context.propertyPane.refresh();
        this._columnOptions = [];

        if (this.properties.listName) {
          if (this.properties.listName !== this.defaultListKeyValue) {
            this.dataService.getListColumnNames(this.properties.listId, "Hidden eq false and ReadOnlyField eq false")
              .then((columns) => {
                console.log("Loaded columns - FIRST");
                columns.columnInternalNames.push(
                  { key: "Created", value: "Created" },
                  { key: "Created By", value: "Author" },
                  { key: "Modified", value: "Modified" },
                  { key: "Modified By", value: "Editor" },
                  { key: "ID", value: "ID" }
                );

                columns.columnInternalNames.map((column: any) => {
                  this._columnOptions.push({ key: column.value, text: column.key });
                });
                this._columnOptionsDisabled = false;
                this.context.statusRenderer.clearLoadingIndicator(this.domElement);
                this.context.propertyPane.refresh();
                this.render();
              })
              .catch((err) => {
                console.error("ERROR loading list columns: " + JSON.stringify(err));
                this.properties.columnNames = ["Title"];
                this._columnOptionsDisabled = true;
                this.context.statusRenderer.clearLoadingIndicator(this.domElement);
                this.context.propertyPane.refresh();
                this.render();
              });
          }
          else {
            console.log("COLUMNS -> defaultListKeyValue");
            this.properties.columnNames = ["Title"];
            this._columnOptionsDisabled = true;
            this.context.statusRenderer.clearLoadingIndicator(this.domElement);
            this.context.propertyPane.refresh();
            this.render();
          }
        }
      })
      .catch((err) => {
        console.error("ERROR loading listnames: " + JSON.stringify(err));
        this.properties.columnNames = ["Title"];
        this._columnOptionsDisabled = true;
        this._listOptionsDisabled = true;
        this.context.statusRenderer.clearLoadingIndicator(this.domElement);
        this.context.propertyPane.refresh();
        this.render();
      });

    this.dataService.getFilesFromFolder(strings.ddlSelectTemplateDefaultLabel, this.defaultTemplateKeyValue, siteurl, siterelativeurl + "/SiteAssets/templates")
      .then((templates: IPropertyPaneDropdownOption[]) => {
        console.log("Loading templates");
        this._templateOptions = templates;
        this._templateOptionsDisabled = false;
        this.context.propertyPane.refresh();
        this.render();
      })
      .catch((err) => {
        console.error("ERROR loading templates: " + JSON.stringify(err));
        this._templateOptionsDisabled = true;
        this.context.propertyPane.refresh();
        this.render();
      });
  }

  //Triggered when a field is changed in the property pane
  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    console.log("PROPERTY CHANGE: " + propertyPath + " -> FROM: [" + oldValue + "] TO: [" + newValue + "]");
    if (propertyPath === 'listId') {
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
      this.properties.listName = "";
      (this._listOptions).forEach(list => {
        if (list.key == newValue) {
          this.properties.listName = list.text;
          return true;
        }
      });

      if (newValue !== this.defaultListKeyValue) {
        this._columnOptions = [];

        console.log("LIST: [" + this.properties.listName + "] [" + this.properties.listId + "]");
        let dataService = new ListService.ListService(this.context, this.context.serviceScope);
        dataService.getListColumnNames(this.properties.listId, "Hidden eq false and ReadOnlyField eq false")
          .then((columns) => {
            console.log("Loaded columns - CHANGE");
            columns.columnInternalNames.push(
              { key: "Created", value: "Created" },
              { key: "Created By", value: "Author" },
              { key: "Modified", value: "Modified" },
              { key: "Modified By", value: "Editor" },
              { key: "ID", value: "ID" }
            );

            columns.columnInternalNames.map((column: any) => {
              this._columnOptions.push({ key: column.value, text: column.key });
            });

            this.properties.columnNames = ["Title"];
            this._columnOptionsDisabled = false;
            this.context.propertyPane.refresh();
          })
          .catch((err) => {
            console.error("ERROR loading list columns: " + JSON.stringify(err));
            this.properties.columnNames = ["Title"];
            this._columnOptionsDisabled = true;
            this.context.propertyPane.refresh();
          });
      }
      else {
        console.log("COLUMNS -> defaultListKeyValue");
        this._columnOptions = [];
        this._columnOptionsDisabled = true;
        this.properties.columnNames = ["Title"];
        this.context.propertyPane.refresh();
        this.render();
      }
    }
    else if (propertyPath === 'orderByToggle') {
      this.context.propertyPane.refresh();
      this.render();
    }
    else {
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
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
              groupName: strings.listGroupName,
              groupFields: [
                PropertyPaneDropdown('listId', {
                  label: strings.listNameFieldLabel,
                  options: this._listOptions,
                  disabled: this._listOptionsDisabled,
                  selectedKey: (this.properties.listId && this.properties.listId.length > 0 ? this.properties.listId : this.defaultListKeyValue)
                }),
                PropertyPaneSlider('itemCount', {
                  min: 0,
                  max: 100,
                  step: 5,
                  label: strings.itemCountLabel
                }),
                PropertyFieldMultiSelect('columnNames', {
                  key: 'columnNames',
                  label: "Select Columns",
                  options: this._columnOptions,
                  selectedKeys: this.properties.columnNames,
                  disabled: this._columnOptionsDisabled
                }),
                PropertyPaneToggle('orderByToggle', {
                  label: strings.OrderByFieldLabel,
                  disabled: this._columnOptionsDisabled
                }),
                PropertyPaneDropdown('orderByColumn', {
                  label: strings.ddlSelectOrderByDefaultLabel,
                  options: this._columnOptions,
                  disabled: this._columnOptionsDisabled || !((this.properties.orderByToggle !== undefined && this.properties.orderByToggle.toString() === "true")),
                  selectedKey: this.properties.orderByToggle
                }),
                PropertyPaneDropdown('orderByAscToggle', {
                  label: strings.ddlSelectOrderDirectionDefaultLabel,
                  options: this._orderByDirectionOptions,
                  disabled: this._columnOptionsDisabled || !((this.properties.orderByToggle !== undefined && this.properties.orderByToggle.toString() === "true")),
                  selectedKey: this.properties.orderByToggle !== undefined ? this.properties.orderByAscToggle : "asc"
                }),
                PropertyPaneToggle('filterByToggle', {
                  label: strings.FilterByFieldLabel,
                  disabled: this._columnOptionsDisabled
                }),
                PropertyFieldCollectionData("filterByCollectionData", {
                  key: "filterByQuery",
                  label: "",
                  panelHeader: strings.FilterParameterButtonLabel,
                  manageBtnLabel: strings.FilterParameterButtonLabel,
                  value: this.properties.filterByCollectionData,
                  disabled: this._columnOptionsDisabled || !((this.properties.filterByToggle !== undefined && this.properties.filterByToggle.toString() === "true")),
                  fields: [
                    {
                      id: "managedProperty",
                      title: strings.FieldManagedProperty,
                      type: CustomCollectionFieldType.custom,
                      onCustomRender: (field, value, onUpdate, item, itemId, onError) => {
                        return (
                          React.createElement("div", { className: styles.fieldCollectionDiv },
                            React.createElement("input", {
                              id: "custom", type: "text", className: styles.fieldCollectionInput, list: "optionList", name: "custom", key: itemId, value: value, onChange: (event: React.FormEvent<HTMLInputElement>) => {
                                if (event.currentTarget.value === "error") {
                                  onError(field.id, "Value shouldn't be equal to error");
                                } else {
                                  onError(field.id, "");
                                }
                                onUpdate(field.id, event.currentTarget.value);
                              }
                            }),
                            React.createElement("datalist", { id: "optionList" },
                              this._columnOptions.map((element) => {
                                return React.createElement("option", { key: element.key, value: element.text });
                              })
                            )
                          )
                        );
                      },
                      required: true
                    },
                    {
                      id: "condition",
                      title: strings.FieldCondition,
                      type: CustomCollectionFieldType.dropdown,
                      options: [
                        {
                          key: "=",
                          text: strings.FieldConditionEqual
                        },
                        {
                          key: "<>",
                          text: strings.FieldConditionNotEqual
                        },
                        {
                          key: "*",
                          text: strings.FieldConditionBeginsWith
                        },
                        {
                          key: ":",
                          text: strings.FieldConditionContains
                        }
                      ],
                      required: true
                    },
                    {
                      id: "valueManagedProperty",
                      title: strings.FieldSearchValue,
                      type: CustomCollectionFieldType.string,
                      required: true
                    },
                    {
                      id: "operator",
                      title: strings.FieldOpeartor,
                      type: CustomCollectionFieldType.dropdown,
                      options: [
                        {
                          key: "",
                          text: ""
                        },
                        {
                          key: "AND",
                          text: "AND"
                        },
                        {
                          key: "OR",
                          text: "OR"
                        },
                        {
                          key: "NOT",
                          text: "NOT"
                        }
                      ],
                    },
                  ]
                })
              ]
            },
            {
              groupName: strings.templateGroupName,
              groupFields: [
                PropertyPaneDropdown('templateName', {
                  label: strings.templateNameFieldLabel,
                  options: this._templateOptions,
                  disabled: this._templateOptionsDisabled,
                  selectedKey: (this.properties.templateName && this.properties.templateName.length > 0 ? this.properties.templateName : this.defaultTemplateKeyValue)
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
