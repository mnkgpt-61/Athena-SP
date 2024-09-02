import * as React from 'react';
import * as ReactDom from 'react-dom';
import { DisplayMode, Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'AthenaHidePageTitleWebPartStrings';
import AthenaHidePageTitle from './components/AthenaHidePageTitle';
import { IAthenaHidePageTitleProps } from './components/IAthenaHidePageTitleProps';
import { BrowserUtilities } from '../../framework/BrowserUtilities';
export interface IAthenaHidePageTitleWebPartProps {
  description: string;
  hidePageTitle: string;
  pageNavigation: boolean;
  hidepageNavigationInMobile: boolean;
  currentPageId: number;
}

export default class AthenaHidePageTitleWebPart extends BaseClientSideWebPart<IAthenaHidePageTitleWebPartProps> {
  private _hideinMobileOptionsDisabled: boolean = true;
  public async render(): Promise<void> {

    if(document.querySelector("[data-automation-id=TitleTextId]") !=null)
      {
        document.querySelector('div[id*="vpc_WebPart.PageTitle.internal"]' as any).style.display = "none";
     (document.querySelector("[data-automation-id=TitleTextId]") as any).style.display = (this.properties.hidePageTitle && this.displayMode == DisplayMode.Read) ? "none" : "block";

      }
    await this.processTitleBar();
    const element: React.ReactElement<IAthenaHidePageTitleWebPartProps> = React.createElement(
      AthenaHidePageTitle,
      {
        description: this.properties.description,
        hidePageTitle: this.properties.hidePageTitle,
        pageNavigation: this.properties.pageNavigation,
        hidepageNavigationInMobile: this.properties.hidepageNavigationInMobile,
        currentPageId: this.context.pageContext.listItem ? this.context.pageContext.listItem.id : 0,
        context: this.context,
      }
    );

    if (BrowserUtilities.IsMobile() === true) {
      if (!this.properties.hidepageNavigationInMobile) {
        if (this.displayMode == DisplayMode.Edit && this.properties.pageNavigation) { ReactDom.render(element, this.domElement); }
        else if (this.displayMode == DisplayMode.Read && this.properties.pageNavigation) { ReactDom.render(element, this.domElement); }
        else if (this.displayMode == DisplayMode.Edit) { ReactDom.render(element, this.domElement); }
      }
    }
    else {
      if (this.displayMode == DisplayMode.Edit && this.properties.pageNavigation) { ReactDom.render(element, this.domElement); }
      else if (this.displayMode == DisplayMode.Read && this.properties.pageNavigation) { ReactDom.render(element, this.domElement); }
      else if (this.displayMode == DisplayMode.Edit) { ReactDom.render(element, this.domElement); }
    }
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  // @ts-ignore
  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected async processTitleBar(): Promise<void> {
    if(document.querySelector("[data-automation-id=TitleTextId]") !=null)
      (document.querySelector("[data-automation-id=TitleTextId]") as any).style.height = (this.properties.hidePageTitle && this.displayMode == DisplayMode.Read) ? "0px" : "auto";
    if(document.querySelector("[data-automation-id=CollapsibleLayer-Icon-right]") !=null)
    (document.querySelector("[data-automation-id=CollapsibleLayer-Icon-right]") as any).style.display = (this.properties.hidePageTitle && this.displayMode == DisplayMode.Read) ? "none" : "block";
  
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    if (propertyPath === 'pageNavigation') {
      this._hideinMobileOptionsDisabled = false;
      this.context.propertyPane.refresh();
      this.render();
    }
    if (propertyPath === 'hidepageNavigationInMobile') {
      this.context.propertyPane.refresh();
      this.render();
    }
    else {
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    }
  }
  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    this.processTitleBar();
    if (this.properties.pageNavigation) {
      this._hideinMobileOptionsDisabled = false;
    }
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
                PropertyPaneToggle('hidePageTitle', {
                  label: strings.HidePageTitleLabel
                }),

                PropertyPaneToggle('pageNavigation', {
                  label: strings.pageNavigationLabel
                }),
                PropertyPaneToggle('hidepageNavigationInMobile', {
                  label: strings.HidePageNavigationLabel,
                   disabled: this._hideinMobileOptionsDisabled || !((this.properties.pageNavigation !== undefined && this.properties.pageNavigation === true)),
                })
              ]

            }
          ]
        }
      ]
    };
  }
}
