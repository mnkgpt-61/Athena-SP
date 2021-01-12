import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { escape } from '@microsoft/sp-lodash-subset';

import styles from './AthenaPowerbiWebPart.module.scss';
import * as strings from 'AthenaPowerbiWebPartStrings';
import { IAthenaBaseProperties, AthenaBaseWebPart } from '../../framework/athenaBaseWebPart';
// https://github.com/microsoft/PowerBI-JavaScript
import * as pbi from 'powerbi-client';

export interface IAthenaPowerbiWebPartProps extends IAthenaBaseProperties {
  description: string;
  workspaceId: string;
  reportId: string;
}

export default class AthenaPowerbiWebPart extends AthenaBaseWebPart<IAthenaPowerbiWebPartProps> {

  public render(): void {
    this.domElement.innerHTML = `
      <div class="${styles.athenaPowerbi}">
        <div class="${styles.container}">
          <div class="${styles.row}">
            <div class="${styles.column}">
              <span class="${styles.title}">Welcome to SharePoint!</span>
              <p class="${styles.subTitle}">Customize SharePoint experiences using Web Parts.</p>
              <p class="${styles.description}">${escape(this.properties.description)}</p>
              <p class="${styles.description}">${escape(this.properties.workspaceId)}</p>
              <p class="${styles.description}">${escape(this.properties.reportId)}</p>
            </div>
          </div>
        </div>
      </div>`;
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
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                }),
                PropertyPaneTextField('workspaceId', {
                  label: strings.WorkspaceIdFieldLabel
                }),
                PropertyPaneTextField('reportId', {
                  label: strings.ReportIdFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
