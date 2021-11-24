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
  catcheDuration:string;
}

export default class AthenaPopUpNotificationWebPart extends BaseClientSideWebPart<IAthenaPopUpNotificationWebPartProps> {
  private _listOptions: IPropertyPaneDropdownOption[];
  private defaultListKeyValue: string = "KEY_HEADERTEXT_LIST";
  private dataService: ListService.ListService;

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
            catcheDuration:this.properties.cacheCount,
            displayMode:true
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
          catcheDuration:this.properties.cacheCount,
          displayMode:false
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
    }
  }
  protected onPropertyPaneConfigurationStart(): void {
    this.context.statusRenderer.displayLoadingIndicator(this.domElement, "");
    this.dataService = new ListService.ListService(this.context, this.context.serviceScope);
    this.dataService.getListNames(strings.listNameLabel, this.defaultListKeyValue, "")
      .then((lists: IPropertyPaneDropdownOption[]) => {
        this._listOptions = lists;
        this.context.propertyPane.refresh();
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
