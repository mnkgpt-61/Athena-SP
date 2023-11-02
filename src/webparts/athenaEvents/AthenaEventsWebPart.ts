import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration, IPropertyPaneDropdownOption, PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import * as strings from 'AthenaEventsWebPartStrings';
import AthenaEvents from './components/AthenaEvents';
import { IAthenaEventsProps } from './components/IAthenaEventsProps';
import * as ListService from '../../services/ListService';
import { CalendarEventRange, DateRange } from '../../services/CalendarEventRange';
import { PropertyFieldNumber } from "@pnp/spfx-property-controls/lib/PropertyFieldNumber";
import { ThemeProvider, ThemeChangedEventArgs, IReadonlyTheme } from '@microsoft/sp-component-base';
import { ICalendarService } from '../../models/ICalendarService';
import { SharePointCalendarService } from '../../services/SharepointCalendarService/SharepointCalendar';
import { IDropdown, IDropdownOption } from 'office-ui-fabric-react';
export interface IAthenaEventsWebPartProps {
  ListName: string;
  listId: string;
  maxTotal: number;
  WebPartTitle: string;
  dateRange: DateRange;
  category: string;
  template: string;
}

export default class AthenaEventsWebPart extends BaseClientSideWebPart<IAthenaEventsWebPartProps> {
  private _listOptions: IPropertyPaneDropdownOption[];
  private _listOptionsLoading: boolean = true;
  private _categoryOptionsDisable: boolean = true;
  private _categoryOptions: IPropertyPaneDropdownOption[];
  private defaultListKeyValue: string = "KEY_HEADERTEXT_LIST";
  private defaultCategoryKeyValue: string = "All";
  private dataService: ListService.ListService;
  private _themeProvider: ThemeProvider;
  private _themeVariant: IReadonlyTheme | undefined;

  protected onInit(): Promise<void> {
    return new Promise<void>((resolve, _reject) => {
      this._themeProvider = this.context.serviceScope.consume(ThemeProvider.serviceKey);
      this._themeVariant = this._themeProvider.tryGetTheme();
      this._themeProvider.themeChangedEvent.add(this, this._handleThemeChangedEvent);

      if (this.properties.dateRange === undefined) {
        this.properties.dateRange = DateRange.Year;
      }

      if (this.properties.maxTotal === undefined) {
        this.properties.maxTotal = 3;
      }
      resolve(undefined);
    });
  }

  private _handleThemeChangedEvent(args: ThemeChangedEventArgs): void {
    this._themeVariant = args.theme;
    this.render();
  }
  public render(): void {
    var listfielddata: IDropdownOption[] = [];
    this.getListFields(this.properties.ListName, "?$filter=(EntityPropertyName eq 'Category')")
      .then((response) => {
        if (response.value[0].Choices && response.value[0].Choices.length > 0) {

          if (this.defaultCategoryKeyValue && this.defaultCategoryKeyValue.length > 0) {
            listfielddata.push({ key: this.defaultCategoryKeyValue, text: this.defaultCategoryKeyValue });
          }
          var data = response.value[0].Choices;
          data.forEach(elem => {
            listfielddata.push({ key: elem, text: elem });
          });
          return listfielddata;
        }

      });
    const { clientWidth } = this.domElement;
    const element: React.ReactElement<IAthenaEventsProps> = React.createElement(
      AthenaEvents,
      {
        isConfigured: this._isConfigured(),
        context: this.context,
        listName: this.properties.ListName,
        displayMode: this.displayMode,
        WPTitle: this.properties.WebPartTitle,
        themeVariant: this._themeVariant,
        provider: this._getProviderDetails(),
        updateProperty: (value: string) => {
          this.properties.WebPartTitle = value;
        },
        clientWidth: clientWidth,
        category: this.properties.category,
        template: this.properties.template,
        listfielddata: listfielddata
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
  //List name is configured or not
  private _isConfigured(): boolean {
    if (this.properties.ListName === undefined) {
      return false;
    }
    else
      return true;
  }
  private _getProviderDetails(): ICalendarService {
    let provider: ICalendarService = new SharePointCalendarService();
    provider.Context = this.context;
    provider.EventRange = new CalendarEventRange(this.properties.dateRange);
    provider.MaxTotal = this.properties.maxTotal;
    provider.listTitle = this.properties.ListName;
    provider.categorySelected = this.properties.category;
    return provider;

  }
  public getListFields(listName: string, filter: string): Promise<any> {
    return new Promise<any>((resolve, reject) => {
      this.context.spHttpClient.get(this.context.pageContext.web.absoluteUrl + "/_api/web/lists/GetByTitle('" + listName + "')/fields" + filter, SPHttpClient.configurations.v1).then(listData => {
        return listData.json().then((listDataJson) => {
          resolve(listDataJson);
        });
      }).catch(err => {
        reject(err);
        // AppInsightsService.trackException(this.serviceScope, err);
      });
    });
  }

  public BindCategoryDropdown(listName: string, defaultCategoryKeyValue: string) {
    return this.getListFields(listName, "?$filter=(EntityPropertyName eq 'Category')")
      .then((response) => {
        if (response.value[0].Choices && response.value[0].Choices.length > 0) {
          var options: Array<IPropertyPaneDropdownOption> = new Array<IPropertyPaneDropdownOption>();
          if (defaultCategoryKeyValue && defaultCategoryKeyValue.length > 0) {
            options.push({ key: defaultCategoryKeyValue, text: defaultCategoryKeyValue });
          }
          var data = response.value[0].Choices;
          data.forEach(element => {
            options.push({ key: element, text: element });
          });
          return options;
        }
      })
      .catch((err) => {
        console.error("ERROR loading list : " + JSON.stringify(err));
        this.context.statusRenderer.clearLoadingIndicator(this.domElement);
        this.context.propertyPane.refresh();
      });
  }
  protected onPropertyPaneConfigurationStart(): void {
    this.context.statusRenderer.displayLoadingIndicator(this.domElement, "");
    this.dataService = new ListService.ListService(this.context, this.context.serviceScope);
    this.dataService.getListNames(strings.listNameLabel, this.defaultListKeyValue, "")
      .then((lists: IPropertyPaneDropdownOption[]) => {
        this._listOptions = lists;
        this.context.propertyPane.refresh();
        this._listOptionsLoading = false;
        if (this.properties.ListName) {
          this._categoryOptions = [];
          this.BindCategoryDropdown(this.properties.ListName, this.defaultCategoryKeyValue)
            .then((categories: IPropertyPaneDropdownOption[]) => {
              this._categoryOptions = categories;
              this._categoryOptionsDisable = false;
              this.context.propertyPane.refresh();
            });
        }
      });
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    if (propertyPath === 'listId') {
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
      this.properties.ListName = "";
      this._categoryOptions = [];
      (this._listOptions).forEach(list => {
        if (list.key == newValue) {
          this.properties.ListName = list.text;
          return true;
        }
      });
      this.BindCategoryDropdown(this.properties.ListName, this.defaultCategoryKeyValue)
        .then((categories: IPropertyPaneDropdownOption[]) => {
          this._categoryOptions = categories;
          this._categoryOptionsDisable = false;
          this.context.propertyPane.refresh();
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
                PropertyPaneDropdown('category', {
                  label: strings.CategoryLabel,
                  options: this._categoryOptions,
                  disabled: this._categoryOptionsDisable,
                  selectedKey: (this.properties.category && this.properties.category.length > 0 ? this.properties.category : this.defaultCategoryKeyValue)
                }),
                PropertyPaneDropdown("dateRange", {
                  label: strings.DateRangeFieldLabel,
                  options: [
                    { key: DateRange.OneWeek, text: strings.DateRangeOptionWeek },
                    { key: DateRange.TwoWeeks, text: strings.DateRangeOptionTwoWeeks },
                    { key: DateRange.Month, text: strings.DateRangeOptionMonth },
                    { key: DateRange.Quarter, text: strings.DateRangeOptionQuarter },
                    { key: DateRange.Year, text: strings.DateRangeOptionUpcoming },
                  ]
                }),
                PropertyFieldNumber("maxTotal", {
                  key: "maxTotalFieldId",
                  label: strings.MaxTotalFieldLabel,
                  description: strings.MaxTotalFieldDescription,
                  value: this.properties.maxTotal,
                  minValue: 0,
                  disabled: false
                }),
                PropertyPaneDropdown("template", {
                  label: strings.UITemplateLabel,
                  options: [
                    { key: "card", text: "Card template" },
                    { key: "calendar", text: "Calendar template" }
                  ],
                  selectedKey: this.properties.template
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
