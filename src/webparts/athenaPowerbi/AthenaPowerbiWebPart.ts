import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneToggle, PropertyPaneSlider } from '@microsoft/sp-property-pane';
import { escape } from '@microsoft/sp-lodash-subset';
import styles from './AthenaPowerbiWebPart.module.scss';
import * as strings from 'AthenaPowerbiWebPartStrings';
import { IAthenaBaseProperties, AthenaBaseWebPart } from '../../framework/athenaBaseWebPart';
// https://github.com/microsoft/PowerBI-JavaScript

import * as models from "powerbi-models";
import * as pbi from "powerbi-client";

import { PowerBiReport } from './../../models/PowerBiModels';
import { PowerBiService } from './../../services/PowerBiService';

export interface IAthenaPowerbiWebPartProps extends IAthenaBaseProperties {
  description: string;
  workspaceId: string;
  reportId: string;
  reportHeight: boolean;
  showPageTabs: boolean;
  showFiltering: boolean;
}

var config: any;

export default class AthenaPowerbiWebPart extends AthenaBaseWebPart<IAthenaPowerbiWebPartProps> {

  private static powerbiApiResourceId = "https://analysis.windows.net/powerbi/api";

  public render(): void {

    if( /Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(navigator.userAgent) ) {
      console.log("Mobile device");
    }
    else{
       console.log("Not mobile device");
    }

    if (!this.renderedOnce) {
      this.domElement.style.margin = "0px";
      this.domElement.style.padding = "0px";
    }
    
    const containerId: string = "PowerBIContainer_" + this.instanceId;
    this.domElement.innerHTML = `
      <div class="${styles.athenapowerbi}">
        <div id="${containerId}">test</div>
      </div>`;
    const iFrameContainer = document.getElementById(containerId);

    this.context.statusRenderer.displayLoadingIndicator(this.domElement, 'Retrieving PowerBI Report');
    const powerbi = new pbi.service.Service(pbi.factories.hpmFactory, pbi.factories.wpmpFactory, pbi.factories.routerFactory);
    this.context.aadTokenProviderFactory
      .getTokenProvider()
      .then((tokenProvider: any): Promise<string> => {
        return tokenProvider.getToken(AthenaPowerbiWebPart.powerbiApiResourceId);
      }).then((accessToken: string): void => {
        PowerBiService.GetReport(this.context.serviceScope, this.properties.workspaceId, this.properties.reportId).then((report: PowerBiReport) => {
          this.context.statusRenderer.clearLoadingIndicator(this.domElement);
          this.domElement.style.height = this.properties.reportHeight + "px";

          if( /Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(navigator.userAgent) ) {
            config = {
              type: 'report',
              tokenType: models.TokenType.Aad,
              accessToken: accessToken,
              embedUrl: report.embedUrl,
              id: report.id,
              permissions: models.Permissions.All,
              settings: {
                panes: {
                  filters: {
                    visible: this.properties.showFiltering
                  }
                },
                layoutType: models.LayoutType.MobilePortrait
              }
            };
          }
          else {
            config = {
              type: 'report',
              id: report.id,
              embedUrl: report.embedUrl,
              accessToken: accessToken,
              tokenType: models.TokenType.Aad,
              permissions: models.Permissions.All,
              viewMode: models.ViewMode.View,
              settings: {
                filterPaneEnabled: this.properties.showFiltering,
                navContentPaneEnabled: this.properties.showPageTabs,
              }
            };
          }
          console.log("Config" + JSON.stringify(config));
          powerbi.reset(iFrameContainer);
          powerbi.embed(iFrameContainer, config);
        });
      });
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
                PropertyPaneTextField('workspaceId', {
                  label: strings.WorkspaceIdFieldLabel
                }),
                PropertyPaneTextField('reportId', {
                  label: strings.ReportIdFieldLabel
                }),
                PropertyPaneToggle('showPageTabs', {
                  label: 'Show Page Tabs',
                  onText: 'Yes',
                  offText: 'No'
                }),
                PropertyPaneToggle('showFiltering', {
                  label: 'Show Filtering',
                  onText: 'Yes',
                  offText: 'No'
                }),
                PropertyPaneSlider("reportHeight", {
                  label: "Report Height",
                  min: 100,
                  max: 1000
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
