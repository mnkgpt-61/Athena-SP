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
import { CustomCollectionFieldType, PropertyFieldCollectionData } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';
export interface IAthenaDataTableWebPartProps {
  title: string;
  list: string;
  fields: any;
  fieldDetails: any;
  fieldChoices: any;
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
}

export default class AthenaDataTableWebPart extends BaseClientSideWebPart<IAthenaDataTableWebPartProps> {

  private _services: SPService = null;
  private _selectedFields: Array<IPropertyPaneDropdownOption>;
  private _selectedChoiceFields: Array<IPropertyPaneDropdownOption>;
  private _listOptions: IPropertyPaneDropdownOption[];
  public onInit(): Promise<void> {
    return super.onInit().then(_ => {
      sp.setup({
        spfxContext: this.context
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
  private mapModalFieldsToObjects = () => {
    let { modalFields = [], fieldDetails = [] } = this.properties;
    return modalFields.map(f => fieldDetails.find(fDetails => fDetails.key === f));
  }
  public async getSelectedListFields() {
    if (this.properties.list) {
      let allFields = await this._services.getFields(this.properties.list, this.properties.webUrl);
      this.properties.fieldDetails = allFields.map(field => ({ key: field.InternalName, text: field.Title, fieldType: field['odata.type'] }));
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
        individualColumnFilter:this.properties.individualColumnFilter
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
    let isExportToCSV = !this.properties.enableOrganizerView;
    this._selectedFields = this.mapFieldsToObjects();
    this._selectedChoiceFields = this.mapChoiceFieldsToObjects(this._selectedFields);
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
                  label: strings.ColumnFilteringToggleLabel,
                  checked: false
                }),                
                PropertyPaneToggle('enableSearching', {
                  label: strings.GeneralFilteringToggleLabel,
                  checked: false
                }),
                PropertyFieldMultiSelect('searchBy', {
                  key: 'searchBy',
                  label: strings.GeneralFilterByLabel,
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
          ]
        },
      ]
    };
  }
}

