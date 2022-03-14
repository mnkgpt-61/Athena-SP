import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration, IPropertyPaneDropdownOption, PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'AthenaEventsWebPartStrings';
import AthenaEvents from './components/AthenaEvents';
import { IAthenaEventsProps } from './components/IAthenaEventsProps';
import * as ListService from '../../services/ListService';
import { CalendarEventRange, DateRange } from '../../services/CalendarEventRange';
import { PropertyFieldNumber } from "@pnp/spfx-property-controls/lib/PropertyFieldNumber";
import { ThemeProvider, ThemeChangedEventArgs, IReadonlyTheme } from '@microsoft/sp-component-base';
import { ICalendarService } from '../../models/ICalendarService';
import { SharePointCalendarService } from '../../services/SharepointCalendarService/SharepointCalendar';
export interface IAthenaEventsWebPartProps {
  ListName: string;
  listId: string;
  maxTotal: number;
  WebPartTitle: string;
  dateRange: DateRange;

}

export default class AthenaEventsWebPart extends BaseClientSideWebPart<IAthenaEventsWebPartProps> {
  private _listOptions: IPropertyPaneDropdownOption[];
  private _listOptionsLoading: boolean = true;
  private defaultListKeyValue: string = "KEY_HEADERTEXT_LIST";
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
        clientWidth: clientWidth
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
    return provider;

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
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
