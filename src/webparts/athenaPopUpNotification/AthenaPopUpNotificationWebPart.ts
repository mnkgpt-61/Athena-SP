import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, DisplayMode } from "@microsoft/sp-core-library";
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import * as strings from 'AthenaPopUpNotificationWebPartStrings';
import AthenaPopUpNotification from './components/AthenaPopUpNotification';
import { IAthenaPopUpNotificationProps } from './components/IAthenaPopUpNotificationProps';
import { IPropertyPaneConfiguration, PropertyPaneDropdown, IPropertyPaneDropdownOption, PropertyPaneSlider, PropertyPaneToggle } from '@microsoft/sp-property-pane';
import ShowConfigure from "../../components/ShowConfigure";
import { IShowConfigureProps } from "../../components/IShowConfigureProps";
import * as ListService from '../../services/ListService';
import styles from './components/AthenaPopUpNotification.module.scss';
export interface IAthenaPopUpNotificationWebPartProps {
  listName: string;
  listId: string;
  cacheCount: string;
  catcheDuration: string;
  selectedID: number;
}

export default class AthenaPopUpNotificationWebPart extends BaseClientSideWebPart<IAthenaPopUpNotificationWebPartProps> {
  private _listOptions: IPropertyPaneDropdownOption[];
  private defaultListKeyValue: string = "KEY_HEADERTEXT_LIST";
  private dataService: ListService.ListService;
  private _columnOptions: IPropertyPaneDropdownOption[] = [];
  private _columnOptionsDisabled: boolean = true;
  private _onConfigure = (): void => {
    this.context.propertyPane.open();
  }
  public render(): void {
    if (this.displayMode == DisplayMode.Edit) {
      if (this.properties.listName) {
        const element: React.ReactElement<IAthenaPopUpNotificationProps> = React.createElement(
          AthenaPopUpNotification,
          {
            context: this.context,
            listName: this.properties.listName,
            catcheDuration: this.properties.cacheCount,
            displayMode: true,
            selectedID: this.properties.selectedID
          }
        );
        ReactDom.render(element, this.domElement);
      }
      else {
        // If listname is not configured - show the standard configuration placeholder
        const element: React.ReactElement<IShowConfigureProps> = React.createElement(
          ShowConfigure,
          { onConfigure: this._onConfigure }
        );
        ReactDom.render(element, this.domElement);
      }
    }
    else {
      const element: React.ReactElement<IAthenaPopUpNotificationProps> = React.createElement(
        AthenaPopUpNotification,
        {
          context: this.context,
          listName: this.properties.listName,
          catcheDuration: this.properties.cacheCount,
          displayMode: false,
          selectedID: this.properties.selectedID
        }
      );
      ReactDom.render(element, this.domElement);
    }
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    if (propertyPath === 'listId') {
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
      this.properties.listName = "";
      (this._listOptions).forEach(list => {
        if (list.key == newValue) {
          this.properties.listName = list.text;
          return true;
        }
      });

      let today: string = (new Date()).toISOString();
      today = `${today.substring(0, today.indexOf('T'))}T00:00:00Z`;
      this._columnOptions=[];
      this.dataService.getListData(this.properties.listName, "?$filter=(AthenaStartDate le datetime'" + today + "') and (AthenaEndDate ge datetime'" + today + "') and AthenaNotificationEnabled eq 1&$orderby=ID desc'")
        .then((response) => {
          if (response.value && response.value.length > 0) {
            response.value.forEach(element => {
              this._columnOptions.push({ key: element.ID, text: element.Title });
            });
          }
          this._columnOptionsDisabled = false;
          this.context.statusRenderer.clearLoadingIndicator(this.domElement);
          this.context.propertyPane.refresh();
        })
        .catch((err) => {
          console.error("ERROR loading list : " + JSON.stringify(err));
          this._columnOptionsDisabled = true;
          this.context.statusRenderer.clearLoadingIndicator(this.domElement);
          this.context.propertyPane.refresh();
        });

    }
  }
  protected onPropertyPaneConfigurationStart(): void {
    this._columnOptionsDisabled = true;
    this.context.statusRenderer.displayLoadingIndicator(this.domElement, "");
    this.dataService = new ListService.ListService(this.context, this.context.serviceScope);
    this.dataService.getListNames(strings.listNameLabel, this.defaultListKeyValue, "")
      .then((lists: IPropertyPaneDropdownOption[]) => {
        this._listOptions = lists;
        this._columnOptionsDisabled = false;
        this._columnOptions = [];
        this.context.propertyPane.refresh();
        if (this.properties.listName) {
          let today: string = (new Date()).toISOString();
          today = `${today.substring(0, today.indexOf('T'))}T00:00:00Z`;
          this.dataService.getListData(this.properties.listName, "?$filter=(AthenaStartDate le datetime'" + today + "') and (AthenaEndDate ge datetime'" + today + "') and AthenaNotificationEnabled eq 1&$orderby=ID desc'")
            .then((response) => {
              if (response.value && response.value.length > 0) {
                response.value.forEach(element => {
                  this._columnOptions.push({ key: element.ID, text: element.Title });
                });
              }
              this._columnOptionsDisabled = false;
              this.context.statusRenderer.clearLoadingIndicator(this.domElement);
              this.context.propertyPane.refresh();
            })
            .catch((err) => {
              console.error("ERROR loading list : " + JSON.stringify(err));
              this._columnOptionsDisabled = true;
              this.context.statusRenderer.clearLoadingIndicator(this.domElement);
              this.context.propertyPane.refresh();
            });
        }
      });
    if (this.properties.cacheCount === undefined) {
      this.properties.cacheCount = "0";
    }
  }


  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneDropdown('listId', {
                  label: strings.listNameLabel,
                  options: this._listOptions,
                  disabled: false,
                  selectedKey: (this.properties.listId && this.properties.listId.length > 0 ? this.properties.listId : this.defaultListKeyValue)
                }),
                PropertyPaneDropdown('selectedID', {
                  label: strings.ddlSelectTitleByDefaultLabel,
                  options: this._columnOptions,
                  disabled: this._columnOptionsDisabled,
                  selectedKey: this.properties.selectedID
                }),
                PropertyPaneSlider('cacheCount', {
                  min: 0,
                  max: 30,
                  step: 1,
                  label: strings.cacheCountLabel
                }),
              ]
            }
          ]
        }
      ]
    };
  }
}
