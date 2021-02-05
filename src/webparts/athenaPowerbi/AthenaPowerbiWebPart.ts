import {
  Version
} from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneToggle,
  PropertyPaneSlider,
  PropertyPaneDropdown,
  IPropertyPaneDropdownOption,
} from '@microsoft/sp-property-pane';
import {
  escape
} from '@microsoft/sp-lodash-subset';
import styles from './AthenaPowerbiWebPart.module.scss';
import * as strings from 'AthenaPowerbiWebPartStrings';
import {
  IAthenaBaseProperties,
  AthenaBaseWebPart
} from '../../framework/athenaBaseWebPart';
// https://github.com/microsoft/PowerBI-JavaScript

import * as models from "powerbi-models";
import * as pbi from "powerbi-client";

import {
  PowerBiReport
} from './../../models/PowerBiModels';
import {
  PowerBiService
} from './../../services/PowerBiService';
import {
  render
} from 'react-dom';

export interface IAthenaPowerbiWebPartProps extends IAthenaBaseProperties {
  description: string;
  workspaceId: string;
  reportId: string;
  reportHeight: boolean;
  reportWidth: boolean;
  showPageTabs: boolean;
  showFiltering: boolean;
  aspectRatio: string;
  phoneHeight: boolean;
}

var config: any;
var windowWidth: number;
var wideScreenHeight: number;
var squareScreenHeight: number;
var displayScalaDisabled: boolean;

export default class AthenaPowerbiWebPart extends AthenaBaseWebPart < IAthenaPowerbiWebPartProps > {

  private static powerbiApiResourceId = "https://analysis.windows.net/powerbi/api";

  public render(): void {
    windowWidth = window.innerWidth;
    wideScreenHeight = Number((windowWidth / 16 * 9).toFixed(0));
    squareScreenHeight = Number((windowWidth / 4 * 3).toFixed(0));

    //Initially set the heigh property to be disabled
    displayScalaDisabled = true;

    // Selecting either Mobile Device or Desktop 
    if (/Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(navigator.userAgent)) {
      console.log("Mobile device");
    } else {
      console.log("Not mobile device");
    }

    if (!this.renderedOnce) {
      this.domElement.style.margin = "0px";
      this.domElement.style.padding = "0px";
    }

    const containerId: string = "PowerBIContainer_" + this.instanceId;
    this.domElement.innerHTML = `<div id="${containerId}" class="${styles.athenapowerbi}"></div>`;
    const iFrameContainer = document.getElementById(containerId);

    if (this.properties.workspaceId == '' || this.properties.reportId == '') {
      console.warn("Please configure the PowerBI ReportID and WorspaceID");
      return;
    }

    this.context.statusRenderer.displayLoadingIndicator(this.domElement, 'Retrieving PowerBI Report');
    
    console.log('Attempting to get Access token received from SP Token Factory...');

    this.context.aadTokenProviderFactory
      .getTokenProvider()
      .then((tokenProvider: any): Promise < string > => {
        return tokenProvider.getToken(AthenaPowerbiWebPart.powerbiApiResourceId);
      }).then((accessToken: string): void => {

          console.log('Token received: ' + accessToken);

        //Use the shared service created to fetch the report metadata/manifest from PowerBI
        PowerBiService.GetReport(this.context.serviceScope, this.properties.workspaceId, this.properties.reportId).then((report: PowerBiReport) => {
          this.reportReceived(report, accessToken, iFrameContainer);
        });
      });
  }

  protected reportReceived(report: PowerBiReport, accessToken: string, iFrameContainer: HTMLElement) {

    this.domElement.style.height = wideScreenHeight + "px";

    if (/Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(navigator.userAgent)) {
      this.domElement.style.height = this.properties.phoneHeight + "px";
    } else {
      switch (this.properties.aspectRatio) {
        case "1":
          displayScalaDisabled = true;
          this.context.propertyPane.refresh();
          this.domElement.style.height = wideScreenHeight + "px";
          break;
        case "2":
          displayScalaDisabled = true;
          this.context.propertyPane.refresh();
          this.domElement.style.height = squareScreenHeight + "px";
          break;
        case "3":
          displayScalaDisabled = false;
          this.context.propertyPane.refresh();
          this.domElement.style.height = this.properties.reportHeight + "px";
          break;
      }
    }

    if (/Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(navigator.userAgent)) {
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
    } else {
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
    this.context.statusRenderer.clearLoadingIndicator(this.domElement);
    const powerbi = new pbi.service.Service(pbi.factories.hpmFactory, pbi.factories.wpmpFactory, pbi.factories.routerFactory);
    powerbi.reset(iFrameContainer);
    powerbi.embed(iFrameContainer, config);
  }

  // https://dreamsof.dev/2020-09-21-typescript-upgrade-breaking-dataversion-get-override-spfx11/
  // @ts-ignore
  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: {
          description: strings.PropertyPaneDescription
        },
        groups: [{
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
            PropertyPaneDropdown(
              "aspectRatio", {
                label: "Select a display ratio",
                options: [{
                    key: '1',
                    text: '16:9'
                  },
                  {
                    key: '2',
                    text: '4:3'
                  },
                  {
                    key: '3',
                    text: 'Custom'
                  }
                ],
                selectedKey: '1',
              }),
            PropertyPaneSlider("reportHeight", {
              label: "Report Height (If 'Custom' us selected)",
              min: 1,
              max: 1080,
              disabled: displayScalaDisabled
            })
          ]
        }]
      }]
    };
  }
}
