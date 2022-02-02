import * as React from 'react';
import * as ReactDom from 'react-dom';
import { DisplayMode, Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { appInsights } from '../../services/AppInsights';
import * as strings from 'AthenaHidePageTitleWebPartStrings';
import AthenaHidePageTitle from './components/AthenaHidePageTitle';
import { IAthenaHidePageTitleProps } from './components/IAthenaHidePageTitleProps';
import { WebPartContext } from "@microsoft/sp-webpart-base";
export interface IAthenaHidePageTitleWebPartProps {
  description: string;
  hidePageTitle:string;
}

export default class AthenaHidePageTitleWebPart extends BaseClientSideWebPart<IAthenaHidePageTitleWebPartProps> {

  public render(): void {
    appInsights.trackEvent({ name: 'My Custom Events with Pipeline', properties: {email :this.context.pageContext.user.email,component:"WebPart", message: "WIn render method with Instrument key" } });
    this.processTitleBar();
    const element: React.ReactElement<IAthenaHidePageTitleWebPartProps> = React.createElement(
      AthenaHidePageTitle,
      {
        description: this.properties.description,
        hidePageTitle: this.properties.hidePageTitle
      }
    );
    if(this.displayMode == DisplayMode.Edit)
      ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  // @ts-ignore
  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected processTitleBar(): void {
     (document.querySelector("[data-automation-id=pageHeader]") as any).style.height = (this.properties.hidePageTitle && this.displayMode == DisplayMode.Read) ? "0px" : "auto";
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    this.processTitleBar();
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
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
