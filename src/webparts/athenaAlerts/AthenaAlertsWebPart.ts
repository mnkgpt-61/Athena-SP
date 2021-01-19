import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { escape } from '@microsoft/sp-lodash-subset';

import styles from './AthenaAlertsWebPart.module.scss';
import * as strings from 'AthenaAlertsWebPartStrings';
import { IAthenaBaseProperties, AthenaBaseWebPart } from '../../framework/athenaBaseWebPart';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export interface IAthenaAlertsWebPartProps extends IAthenaBaseProperties {
  description: string;
  listName: string;
  listItemsCount: number;
}

export default class AthenaAlertsWebPart extends BaseClientSideWebPart<IAthenaAlertsWebPartProps> {
  // public render(): void {
  public async render(): Promise<void> {
    this.renderListAsync();
  }

  // https://dreamsof.dev/2020-09-21-typescript-upgrade-breaking-dataversion-get-override-spfx11/
  // @ts-ignore
  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  private renderListAsync(): void {
    this.getListData()
      .then((response) => {
        this.renderList(response.value);
      });
  }

  private async getListData(): Promise<any> {
    return this.context.spHttpClient.get(this.context.pageContext.web.absoluteUrl + '/_api/web/lists/GetByTitle(\'' + this.properties.listName + '\')/Items/?$select=AlertsCategory,Title,AlertsEnabled&$top=' + this.properties.listItemsCount + '&$orderBy=Id desc&$filter=AlertsEnabled eq 1', SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        return response.json();
      });
  }

  private async renderList(items: any): Promise<void> {
    if (items && items.length > 0) {
      console.log("Alerts found: " + items.length);
      let html = "";
      var count = 0;
      while (count < items.length) {
        let className = items[count].AlertsCategory == "Critical" ? styles.alertCritical : styles.alertInfo;
        html = html + `
          <div class="${styles.row}">
            <div class="${styles.column} ${className}">
              <span class="${styles.spanLabel}">${items[count].AlertsCategory}</span>
              <span class="${styles.spanText}">${items[count].Title}</span>
            </div>
          </div>
          `;
        count++;
      }

      this.domElement.innerHTML = `
      <div class="${styles.athenaAlerts}">
        <div class="${styles.container}">
          ${html}
        </div>
      </div>`;
    }
    else {
      console.log("-> No alerts found");
      this.domElement.innerHTML = "";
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
                PropertyPaneTextField('description', {
                  label: strings.descriptionLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
