import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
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
}

var config: any;
var aadTokenProvider: any;

export default class AthenaPowerbiWebPart extends AthenaBaseWebPart<IAthenaPowerbiWebPartProps> {
  private powerbiobj: any;
  private static powerbiApiResourceId = "https://analysis.windows.net/powerbi/api";

  public render(): void {
    console.log("process starting");

    if( /Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(navigator.userAgent) ) {
      console.log("This is mobile");
    }
    else{
       console.log("Not mobile");
    }

    if (!this.renderedOnce) {
      this.domElement.style.margin = "0px";
      this.domElement.style.padding = "0px";
    }
    console.log("loading report");
    this.context.statusRenderer.displayLoadingIndicator(this.domElement, 'Retrieving PowerBI Report');
    const powerbi = new pbi.service.Service(pbi.factories.hpmFactory, pbi.factories.wpmpFactory, pbi.factories.routerFactory);
    this.context.aadTokenProviderFactory
      .getTokenProvider()
      .then((tokenProvider: any): Promise<string> => {
        return tokenProvider.getToken(AthenaPowerbiWebPart.powerbiApiResourceId);
      }).then((accessToken: string): void => {
        PowerBiService.GetReport(this.context.serviceScope, this.properties.workspaceId, this.properties.reportId).then((report: PowerBiReport) => {
          console.log("calling PowerBI API");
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
              pageName: "ReportSectioneb8c865100f8508cc533",
              settings: {
                panes: {
                  filters: {
                    visible: false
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
                filterPaneEnabled: false,
                navContentPaneEnabled: this.properties.showPageTabs,
              }
            };
          }
          console.log("Config" + JSON.stringify(config));
          powerbi.reset(this.domElement);
          powerbi.embed(this.domElement, config);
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
