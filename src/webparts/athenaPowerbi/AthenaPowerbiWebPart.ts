import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { escape } from '@microsoft/sp-lodash-subset';

import styles from './AthenaPowerbiWebPart.module.scss';
import * as strings from 'AthenaPowerbiWebPartStrings';
import { IAthenaBaseProperties, AthenaBaseWebPart } from '../../framework/athenaBaseWebPart';
// https://github.com/microsoft/PowerBI-JavaScript
import * as pbi from "powerbi-client";
import { PowerBiService } from '../../services/PowerBiService';
import { PowerBiReport } from './../../models/PowerBiModels';
import * as models from "powerbi-models";


export interface IAthenaPowerbiWebPartProps extends IAthenaBaseProperties {
  description: string;
  workspaceId: string;
  reportId: string;
  reportHeight: boolean;
  showPageTabs: boolean;
}

var config : any;


export default class AthenaPowerbiWebPart extends AthenaBaseWebPart<IAthenaPowerbiWebPartProps> {
  private powerbi: pbi.service.Service;

  constructor() {
    super();
    this.powerbi = new pbi.service.Service(pbi.factories.hpmFactory, pbi.factories.wpmpFactory, pbi.factories.routerFactory);
}

  public render(): void {
    console.log("process starting");  
    /*
    const powerbi = new pbi.service.Service(
      pbi.factories.hpmFactory,
      pbi.factories.wpmpFactory,
      pbi.factories.routerFactory
    );
    
  const container = document.getElementById("report-container");
*/
    if (!this.renderedOnce) {
      this.domElement.style.margin = "0px";
      this.domElement.style.padding = "0px";
    }
    console.log("loading report");  
    this.context.statusRenderer.displayLoadingIndicator(this.domElement, 'Calling Power BI Service API to get report info');

   // PowerBiService.GetReport(this.context.serviceScope, this.properties.workspaceId, this.properties.reportId).then((report: PowerBiReport) => {
    
    PowerBiService.GetReport(this.context.serviceScope, this.properties.workspaceId, this.properties.reportId).then((report: PowerBiReport) => {
    
      console.log("calling PowerBI API");  
      this.context.statusRenderer.clearLoadingIndicator(this.domElement);
      this.domElement.style.height = this.properties.reportHeight + "px";
      
      if (this.isMobileView()){
          config = {
            type: 'report',
            tokenType: models.TokenType.Aad,
            accessToken: report.accessToken,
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
      else{
        config = {
          type: 'report',
          id: report.id,
          embedUrl: report.embedUrl,
          accessToken: report.accessToken,
          tokenType: models.TokenType.Aad,
          permissions: models.Permissions.All,
          viewMode: models.ViewMode.View,
          settings: {
            filterPaneEnabled: false,
            navContentPaneEnabled: this.properties.showPageTabs,
          }
        };
      }
      console.log("access token:" +JSON.stringify(report.accessToken) )
      console.log("Config" + JSON.stringify(config));
     // window.powerbi = powerbi;
     // powerbi.embed(this.domElement, config);
      //window.powerbi.reset(this.domElement);
      this.powerbi.embed(this.domElement, config);
    });

  /*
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
    */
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
