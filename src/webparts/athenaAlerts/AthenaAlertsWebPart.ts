import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneSlider,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { escape } from '@microsoft/sp-lodash-subset';

import styles from './AthenaAlertsWebPart.module.scss';
import * as strings from 'AthenaAlertsWebPartStrings';
import { IAthenaBaseProperties, AthenaBaseWebPart } from '../../framework/athenaBaseWebPart';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { baseElementEvents } from 'office-ui-fabric-react';

export interface IAthenaAlertsWebPartProps extends IAthenaBaseProperties {
  redirectUrl: string;
  listName: string;
  listItemsCount: number;
}

export default class AthenaAlertsWebPart extends AthenaBaseWebPart<IAthenaAlertsWebPartProps> {
  // public render(): void {
  public async render(): Promise<void> {

    console.log("USERAGENT: " + navigator.userAgent);
    console.log("Is Mobile: " + this.isMobileView());
    console.log("t1: " + /(iPhone|iPod|iPad).*AppleWebKit(?!.*Safari)/.test(navigator.userAgent));
    console.log("t2: " + /(Android ).*; wv/.test(navigator.userAgent));
    console.log("t3: " + /(Android ).* Version\/((?:(\d+)\.)?(?:(\d+)\.)?(?:(\d+)\.\d+))/.test(navigator.userAgent));
    console.log("t4: " + /(Windows ).*; WebView\/((?:(\d+)\.)?(?:(\d+)\.)?(?:(\d+)\.\d+))/.test(navigator.userAgent));
    console.log("t5: " + /(Windows ).*; MSAppHost\/((?:(\d+)\.)?(?:(\d+)\.)?(?:(\d+)\.\d+))/.test(navigator.userAgent));
    console.log("t6: " + /[?&]env=MobileWebView/.test(location.search));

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
    return this.context.spHttpClient.get(this.context.pageContext.web.absoluteUrl + '/_api/web/lists/GetByTitle(\'' + escape(this.properties.listName) + '\')/Items/?$select=AlertsCategory,Title,AlertsEnabled&$top=' + this.properties.listItemsCount + '&$orderBy=Id desc&$filter=AlertsEnabled eq 1', SPHttpClient.configurations.v1)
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
        let classNameLink = items[count].AlertsCategory == "Critical" ? styles.alertCriticalLink : styles.alertInfoLink;
        let linkUrl = this.properties.redirectUrl && this.properties.redirectUrl.length > 0 ? this.properties.redirectUrl : "#";

        html = html + `
          <div class="${styles.row}">
            <div class="${styles.column} ${className}">
              <span class="${styles.spanLabel}">${escape(items[count].AlertsCategory)}: </span>
              <span class="${styles.spanText}"><a href="${escape(linkUrl)}" class="${classNameLink}">${escape(items[count].Title)}</a></span>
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
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('redirectUrl', {
                  label: strings.redirectUrlLabel
                }),
                PropertyPaneTextField('listName', {
                  label: strings.listNameLabel
                }),
                PropertyPaneSlider('listItemsCount', {
                  min: 1,
                  max: 10,
                  step: 1,
                  label: strings.listItemsCountLabel,
                  disabled: !(this.properties.listName && this.properties.listName.length > 0)
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
