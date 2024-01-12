import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  IPropertyPaneDropdownOption,
  PropertyPaneDropdown,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { sp } from '@pnp/sp';
import * as strings from 'AthenaDataTableWebPartStrings';
import AthenaDataTable from './components/AthenaDataTable';
import { IAthenaDataTableProps } from './components/IAthenaDataTableProps';
import { PropertyFieldMultiSelect } from '@pnp/spfx-property-controls/lib/PropertyFieldMultiSelect';
import { SPService } from '../../services/SPService';
import * as ListService from '../../services/ListService';
import styles from './components/AthenaDataTable.module.scss';
import { CustomCollectionFieldType, PropertyFieldCollectionData } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';
export interface IAthenaDataTableWebPartProps {
  enableGrouping: boolean;
  groupBy: string;
  title: string;
  list: string;
  fields: any;
  fieldDetails: any;
  fieldChoices: any;
  fieldGrouping: any;
  searchBy: any[];
  sortBy: any[];
  enableSorting: boolean;
  enableSearching: boolean;
  enablePagination: boolean;
  fieldOrder: Array<any>;
  webUrl: any;
  modalFields: any;
  modalFieldDetails: any;
  collectionColorData: any[];
  enableOrganizerView:boolean;
  enableDownloadAsCSV:boolean;
  individualColumnFilter:boolean;
  filterByCollectionData: any[];
  filterByToggle: boolean;
  fieldPeoplePicker: any;
  peoplePickerField:string;
  enableColumnFilter:boolean;
}

export default class AthenaDataTableWebPart extends BaseClientSideWebPart<IAthenaDataTableWebPartProps> {
  private _services: SPService = null;
  private _selectedFields: Array<IPropertyPaneDropdownOption>;
  private _selectedChoiceFields: Array<IPropertyPaneDropdownOption>;
  private _selectedGroupingFields: Array<IPropertyPaneDropdownOption>;
  private _listOptions: IPropertyPaneDropdownOption[];
  private _columnOptionsDisabled: boolean;
  private _columnOptions: IPropertyPaneDropdownOption[] = [];
  public onInit(): Promise<void> {
    return super.onInit().then(_ => {
      sp.setup({
        spfxContext: this.context as any
      });
      this._services = new SPService(this.context);
    });
  }

  private mapFieldsToObjects = () => {
    let { fields = [], fieldDetails = [] } = this.properties;
    return fields.map(f => fieldDetails.find(fDetails => fDetails.key === f));
  }
  private mapChoiceFieldsToObjects = (fieldSelectedDetails) => {
    let { fieldChoices = [] } = this.properties;
    fieldSelectedDetails.forEach(element => {
      if (element.fieldType === "SP.FieldChoice" ||element.fieldType==="SP.FieldMultiChoice") {
        fieldChoices.push(element);
      }
    });
    return fieldChoices;
  }
  private mapGroupingFieldsToObjects = (fieldSelectedDetails) => {
    let { fieldGrouping = [] } = this.properties;
    fieldSelectedDetails.forEach(element => {
      if (element.fieldType != "SP.FieldUser") {
        fieldGrouping.push(element);
      }
    });
    return fieldGrouping;
  }
  private mapModalFieldsToObjects = () => {
    let { modalFields = [], fieldDetails = [] } = this.properties;
    return modalFields.map(f => fieldDetails.find(fDetails => fDetails.key === f));
  }
  public async getSelectedListFields() {
    if (this.properties.list) {
      let allFields = await this._services.getFields(this.properties.list, this.properties.webUrl);
      this._columnOptions = [];
      this.properties.fieldDetails = allFields.map(field => ({ key: field.InternalName, text: field.Title, fieldType: field['odata.type'] }));
      let dataService = new ListService.ListService(this.context, this.context.serviceScope);
        dataService.getListColumnNames(this.properties.list, "Hidden eq false")
          .then((columns) => {
            columns.columnInternalNames.push(
              { key: "ServerUrl", value: "ServerUrl", istype: "Text", lookupField: null }
            );
            columns.columnInternalNames.push(
              { key: "Content Type", value: "ContentType", istype: "Text", lookupField: null }
            );

            columns.columnInternalNames = columns.columnInternalNames.sort((a, b) => (a.key > b.key) ? 1 : -1);
            columns.columnInternalNames.map((column: any) => {
              if (column.istype && (column.istype === "UserMulti" || column.istype === "User")) {
               this._columnOptions.push({ key: column.value + "/EMail", text: column.key + " (EMail)" });
                //this._columnOptions.push({ key: column.value + "/EMail", text: column.key + " (Title)" });
              }
             else if (column.istype && (column.istype === "LookupMulti" || column.istype === "Lookup")) {
                if (column.LookupList !== undefined && column.LookupList !== null && column.LookupList != "") {
                 // this._columnOptions.push({ key: column.value + "/" + column.LookupField, text: column.key + " (" + column.LookupField + ")" });
                 this._columnOptions.push({ key: column.value + "/Title",  text: column.key });
                }
              }
              else if (column.istype !== "Computed") {
                this._columnOptions.push({ key: column.value, text: column.key });
              }
            });
            this._columnOptionsDisabled = false;
          })
          .catch((err) => {
            console.error("ERROR loading list columns: " + JSON.stringify(err));
            this._columnOptionsDisabled = true;
            this.context.propertyPane.refresh();
          });
      this.context.propertyPane.refresh();
    }
  }
  public async bindListNames(value: string): Promise<void> {
    this.properties.fields = [];
    this.properties.modalFields = [];
    this._listOptions = [];
    await this._services.getSitelistNames(strings.SelectlistText, "KEY_HEADERTEXT_LIST", value)
      .then((externalLists: IPropertyPaneDropdownOption[]) => {
        this._listOptions = externalLists;
        this.context.propertyPane.refresh();
      });
  }


  public render(): void {
    this.getSelectedListFields();
    const element: React.ReactElement<IAthenaDataTableProps> = React.createElement(
      AthenaDataTable,
      {
        context: this.context,
        title: this.properties.title,
        list: this.properties.list,
        fieldDetails: this.properties.fieldDetails,
        fields: this.mapFieldsToObjects(),
        enableSorting: this.properties.enableSorting,
        enableSearching: this.properties.enableSearching,
        enablePagination: this.properties.enablePagination,
        searchBy: this.properties.searchBy,
        sortBy: this.properties.sortBy,
        displayMode: this.displayMode,
        fieldOrder: this.properties.fieldOrder,
        onChangeProperty: this.onChangeProperty,
        webUrl: this.properties.webUrl,
        modalFields: this.mapModalFieldsToObjects(),
        conditionalFormattingData: this.properties.collectionColorData,
        enableOrganizerView:this.properties.enableOrganizerView,
        enableDownloadAsCSV: this.properties.enableDownloadAsCSV != undefined ? this.properties.enableDownloadAsCSV : false,
        individualColumnFilter:this.properties.individualColumnFilter,
        filterByCollectionData:this.properties.filterByCollectionData,
        filterByToggle:this.properties.filterByToggle,
        peoplePickerField:this.properties.peoplePickerField,
        groupBy:this.properties.groupBy,
        enableGrouping:this.properties.enableGrouping,
        enableColumnFilter:this.properties.enableColumnFilter
      }
    );

    ReactDom.render(element, this.domElement);
  }

  public onChangeProperty = (changeType: string, oldValue: any, newValue: any[]): void => {
    switch (changeType) {
      case "list":
        this.getSelectedListFields();
        this.properties.fields = [];
        this.properties.modalFields = [];
        break;
       case "filterByToggle" :
          this.properties.filterByCollectionData = undefined;
          this.context.propertyPane.refresh();
          this.render();
          break;
      default:
        break;
    }
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
  protected async onPropertyPaneConfigurationStart(): Promise<void> {
    await this._services.getSitelistNames(strings.SelectlistText, "KEY_HEADERTEXT_LIST", this.properties.webUrl)
      .then((externalLists: IPropertyPaneDropdownOption[]) => {
        this._listOptions = externalLists;
        this.context.propertyPane.refresh();
      });
  }
  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    let isSearch = !this.properties.enableSearching;
    let isSort = !this.properties.enableSorting;
    let isGrouping = !this.properties.enableGrouping;
    let isExportToCSV = !this.properties.enableOrganizerView;
    this._selectedFields = this.mapFieldsToObjects();
    this._selectedChoiceFields = this.mapChoiceFieldsToObjects(this._selectedFields);
    this._selectedGroupingFields = this.mapGroupingFieldsToObjects(this._selectedFields);
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          displayGroupsAsAccordion: true,
          groups: [
            {
              groupName: strings.ListConfigurationGroupName,
              isCollapsed: false,
              groupFields: [
                PropertyPaneTextField('title', {
                  label: strings.DataTableTitleFieldLabel
                }),
                PropertyPaneTextField('webUrl', {
                  label: strings.SiteURLLabel,
                  validateOnFocusOut: true,
                  onGetErrorMessage: this.bindListNames.bind(this)
                }),
                PropertyPaneDropdown('list', {
                  label: strings.ListLabelName,
                  options: this._listOptions,
                  selectedKey: this.properties.list
                }),

                PropertyFieldMultiSelect('fields', {
                  key: 'fields',
                  label: strings.MultiSelectFieldLabel,
                  options: this.properties.fieldDetails,
                  selectedKeys: this.properties.fields
                }),
                PropertyFieldMultiSelect('modalFields', {
                  key: 'modalFields',
                  label: strings.ModelDisplayLabelName,
                  options: this.properties.fieldDetails,
                  selectedKeys: this.properties.modalFields
                }),
                PropertyPaneToggle('enableOrganizerView', {
                  label: strings.organizerViewToggleLabel,
                  checked: false
                }),
                PropertyPaneToggle('enableDownloadAsCSV',{
                  label: strings.enableDownloadAsCSVLabel,
                  checked:false,
                  disabled:isExportToCSV
                })
              ]
            },
            {
              groupName: strings.FilterConfigurationGroupName,
              isCollapsed: false,
              groupFields: [

                PropertyPaneToggle('individualColumnFilter', {
                  label: strings.ColumnSearchingToggleLabel,
                  checked: false
                }),
                PropertyPaneToggle('enableSearching', {
                  label: strings.GeneralSearchingToggleLabel,
                  checked: false
                }),
                PropertyFieldMultiSelect('searchBy', {
                  key: 'searchBy',
                  label: strings.GeneralSearchByLabel,
                  disabled: isSearch,
                  options: this._selectedFields,
                  selectedKeys: this.properties.searchBy
                }),
              ]
            },
            {
              groupName: strings.SortAndPaginationGroupName,
              isCollapsed: false,
              groupFields: [
                PropertyPaneToggle('enableSorting', {
                  label: strings.SortingToggleLabel,
                  checked: false
                }),
                PropertyFieldMultiSelect('sortBy', {
                  key: 'sortBy',
                  label: strings.SortByLabel,
                  disabled: isSort,
                  options: this._selectedFields,
                  selectedKeys: this.properties.sortBy
                }),
                PropertyPaneToggle('enablePagination', {
                  label: strings.PaginationLabel,
                  checked: false
                }),
                PropertyFieldCollectionData("collectionColorData", {
                  key: "collectionColorData",
                  label: strings.ConditionalFormatting,
                  panelHeader: strings.Collectiondatapanelheader,
                  manageBtnLabel: strings.ManageConditionalformattingdata,
                  value: this.properties.collectionColorData,
                  fields: [
                    {
                      id: "TitleField",
                      title: strings.FieldTitle,
                      type: CustomCollectionFieldType.dropdown,
                      options: this._selectedChoiceFields,
                      required: true
                    },
                    {
                      id: "OptionsField",
                      title: strings.OptionsField,
                      type: CustomCollectionFieldType.string,
                      required: true
                    },
                    {
                      id: "Backgroundcolor",
                      title: strings.Backgroundcolor,
                      type: CustomCollectionFieldType.string,
                      required: true
                    },
                    {
                      id: "fontcolor",
                      title: strings.Fontcolor,
                      type: CustomCollectionFieldType.string,
                      required: true
                    }
                  ],
                  disabled: false
                })
              ]
            },
            {
              groupName: strings.FilterAndGroupingGroupName,
              isCollapsed: false,
              groupFields: [
                PropertyPaneToggle('enableGrouping', {
                  label: strings.GroupingToggleLabel,
                  checked: false
                }),
                PropertyPaneDropdown('groupBy', {
                  label: strings.GroupByLabel,
                  disabled: isGrouping,
                  options: this._selectedGroupingFields,
                  selectedKey: this.properties.groupBy
                }),
                PropertyPaneToggle('filterByToggle', {
                  label: strings.FilterByFieldLabel,
                  disabled: this._columnOptionsDisabled
                }),
                PropertyFieldCollectionData("filterByCollectionData", {
                  key: "filterByQuery",
                  label: strings.FilterByQuery,
                  panelHeader: strings.FilterParameterButtonLabel,
                  manageBtnLabel: strings.FilterParameterButtonLabel,
                  value: this.properties.filterByCollectionData,
                  disabled: this._columnOptionsDisabled || !((this.properties.filterByToggle !== undefined && this.properties.filterByToggle === true)),
                  fields: [
                    {
                      id: "columnNameProperty",
                      title: strings.FieldColumnNameLabel,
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
                            this._columnOptions.sort((a, b) => (a.key > b.key) ? 1 : -1).map((element) => {
                                return React.createElement("option", { key: element.key, value: element.key });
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
                          key: " eq ",
                          text: strings.FieldConditionEQ
                        },
                        {
                          key: " ne ",
                          text: strings.FieldConditionNE
                        },
                        {
                          key: " gt ",
                          text: strings.FieldConditionGT
                        },
                        {
                          key: " ge ",
                          text: strings.FieldConditionGE
                        },
                        {
                          key: " lt ",
                          text: strings.FieldConditionLT
                        },
                        {
                          key: " le ",
                          text: strings.FieldConditionLE
                        }
                      ],
                      required: true
                    },
                    {
                      id: "valueFilterCondition",
                      title: strings.FieldFilterValue,
                      type: CustomCollectionFieldType.string,
                      required: true
                    },
                    {
                      id: "fieldType",
                      title: strings.FieldType,
                      type: CustomCollectionFieldType.dropdown,
                      required: true,
                      options: [
                        {
                          key: "",
                          text: ""
                        },
                        {
                          key: "Text",
                          text: "Text"
                        },
                        {
                          key: "Date",
                          text: "Date"
                        },
                        {
                          key: "PeoplePerson",
                          text: "PeoplePerson"
                        }
                      ],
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
                          key: " and ",
                          text: "AND"
                        },
                        {
                          key: " or ",
                          text: "OR"
                        },
                        {
                          key: " not ",
                          text: "NOT"
                        }
                      ],
                    },
                  ]
                }),
                PropertyPaneToggle('enableColumnFilter', {
                  label: strings.ColumnFilterToggleLabel,
                  checked: false
                }),


              ]
            },
          ]
        },
      ]
    };
  }
}

