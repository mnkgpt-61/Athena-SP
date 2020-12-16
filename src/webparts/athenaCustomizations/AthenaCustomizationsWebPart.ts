import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'AthenaCustomizationsWebPartStrings';
import AthenaCustomizations from './components/AthenaCustomizations';
import { IAthenaCustomizationsProps } from './components/IAthenaCustomizationsProps';

export interface IAthenaCustomizationsWebPartProps {
  title: string;
  subTitle: string;
  description: string;
}

export default class AthenaCustomizationsWebPart extends BaseClientSideWebPart<IAthenaCustomizationsWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IAthenaCustomizationsProps> = React.createElement(
      AthenaCustomizations,
      {
        title: this.properties.title,
        subTitle: this.properties.subTitle,
        description: this.properties.description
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

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.GroupNameContent,
              groupFields: [
                PropertyPaneTextField('title', {
                  label: strings.FieldNameTitle
                }),
                PropertyPaneTextField('subTitle', {
                  label: strings.FieldNameSubTitle
                }),
                PropertyPaneTextField('description', {
                  label: strings.FieldNameDescription
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
