import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import * as strings from 'AthenaCustomizationsWebPartStrings';
import AthenaCustomizations from './components/AthenaCustomizations';
import { IAthenaCustomizationsProps } from './components/IAthenaCustomizationsProps';
import { IAthenaBaseProperties, AthenaBaseWebPart } from '../../framework/athenaBaseWebPart';
import { AthenaBaseHandlebarWebPart, IAthenaBaseHandlebarProperties } from '../../framework/athenaBaseHandlebarWebPart';
import HandlebarUtilities from '../../framework/HandlebarUtilities';

export interface IAthenaCustomizationsWebPartProps extends IAthenaBaseHandlebarProperties {
  title: string;
  subTitle: string;
  description: string;
}

export default class AthenaCustomizationsWebPart extends AthenaBaseHandlebarWebPart<IAthenaCustomizationsWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IAthenaCustomizationsProps> = React.createElement(
      AthenaCustomizations,
      {
        title: this.properties.title,
        subTitle: this.properties.subTitle,
        description: this.properties.description
      }
    );

    // ReactDom.render(element, this.domElement);

    this.domElement.innerHTML = '<img src="' + HandlebarUtilities.loaderImageHelper + '"></img>';
    this.transformString({ "name": "John Doe", "title": "Something" }, "<div>Name: {{name}} - Title: {{title}}</div>").then((value: string) => {
      this.domElement.innerHTML = value;
    });
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  // https://dreamsof.dev/2020-09-21-typescript-upgrade-breaking-dataversion-get-override-spfx11/
  // @ts-ignore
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
                }),
                PropertyPaneTextField('templateFolder', {
                  label: strings.templateFolder
                }),
                PropertyPaneTextField('templateName', {
                  label: strings.templateName
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
