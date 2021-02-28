//
// Overall documentation for embedding PowerBI using JavaScript SDK 
//
// https://docs.microsoft.com/en-us/javascript/api/overview/powerbi/
//
import { Version, DisplayMode } from "@microsoft/sp-core-library";
import {
    IPropertyPaneConfiguration,
    PropertyPaneTextField,
    PropertyPaneToggle,
    PropertyPaneDropdown,
} from "@microsoft/sp-property-pane";
import { escape } from "@microsoft/sp-lodash-subset";
import styles from "./AthenaPowerbiWebPart.module.scss";
import * as strings from "AthenaPowerbiWebPartStrings";
import {
    IAthenaBaseProperties,
    AthenaBaseWebPart,
} from "../../framework/athenaBaseWebPart";
// https://github.com/microsoft/PowerBI-JavaScript

import * as models from "powerbi-models";
import * as pbi from "powerbi-client";

import { PowerBiReport } from "./../../models/PowerBiModels";
import { PowerBiService } from "./../../services/PowerBiService";
import { render } from "react-dom";

export interface IAthenaPowerbiWebPartProps extends IAthenaBaseProperties {
    description: string;
    groupId: string;
    reportId: string;
    sharedReportId: string;
    fixedHeightOnDesktop: number;
    fixedHeightOnMobile: number;
    showPageTabs: boolean;
    showFiltering: boolean;
    transparentBackgroundOnDesktop: boolean;
    transparentBackgroundOnMobile: boolean;
    hideOnMobile: boolean;
    aspectRatio: string;
    noAccessMessage: string;
    accessSwitch: boolean;
    link: string;
    linkSwitch: boolean;
}

var isMobile: boolean;
var azureAccessToken: string;
var enableFixedHeightField: boolean;

export default class AthenaPowerbiWebPart extends AthenaBaseWebPart<IAthenaPowerbiWebPartProps> {

    private static powerbiApiResourceId =
        "https://analysis.windows.net/powerbi/api";

    public render(): void {

        this.initializePropertyPaneSettings();

        this.initializeIsMobile();
        
        this.clearWebPartMargin();

        this.clearWebPartPadding();

        if(this.shouldHideWebPart()) {
            this.hideWebPart();
            return;
        }
        if (!this.validateWebPartProperties()) {
            this.createPlaceholderVisual();
            return;
        }

        //this.displayLoadingMessage();

        this.getTokenProvider()

            .then(this.getAccessToken)

            .then((accessToken: string) => {
                return this.getReportFromPowerBI(accessToken);
            })

            .then((report: PowerBiReport) => {
                return this.embedReport(report);
            })

            .catch((error: any) => {
                this.createErrorVisual();
                console.log("ERROR:", error);
            });
    }

    private initializePropertyPaneSettings(): void {
        enableFixedHeightField = this.properties.aspectRatio === "3";
    }

    private initializeIsMobile(): void {
        isMobile = /Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(
            navigator.userAgent
        );
        if (isMobile) {
            console.log("Mobile device detected");
        } else {
            console.log("Desktop device detected");
        }
    }

    private shouldHideWebPart(): boolean {
        
        //Never hide webpart if we are in edit mode
        if(this.displayMode == DisplayMode.Edit) {
            return false;
        }

        //Hide the webpart if properties are not configured and we are not in edit mode
        if(this.displayMode == DisplayMode.Read && !this.validateWebPartProperties()) {
            return true;
        }

        //Hide webpart if it is configured to be hidden on mobile
        if(isMobile && this.properties.hideOnMobile) {
            return true;
        }
    }

    private hideWebPart(): void {
        console.log("Hiding PowerBI embedding webpart");
        this.domElement.style.display = "none";
    }

    private clearWebPartMargin(): void {
        if (!this.renderedOnce) {
            this.domElement.style.margin = "0";
        }
    }

    private clearWebPartPadding(): void {
        if (!this.renderedOnce) {
            this.domElement.style.padding = "0";
        }
    }

    private setWebPartHeight(height: number): void {
        this.domElement.style.height = height + "px";
    }

    private validateWebPartProperties(): boolean {
        if (
            (this.properties.groupId != "" &&
            this.properties.reportId == "") || (this.properties.reportId != "" && this.properties.groupId == "")||
            (this.properties.sharedReportId == "" && this.properties.groupId == "" && this.properties.reportId == "")
        ) {
            console.warn(
                "Please configure the PowerBI ReportID and WorspaceID"
            );
            return false;
        }
        return true;
    }

    private createPlaceholderVisual(): void {
        this.domElement.innerHTML = `<div class="${styles.athenapowerbiplaceholder}"><div class="${styles.athenapowerbiplaceholdertext}">Configure a a Power BI report embedding here.</div></div>`;
    }

    private getTokenProvider(): any {
        return this.context.aadTokenProviderFactory.getTokenProvider();
    }

    private getAccessToken(tokenProvider: any): Promise<string> {
        console.log(
            "Attempting to get Access token received from SP Token Factory..."
        );
        return tokenProvider.getToken(
            AthenaPowerbiWebPart.powerbiApiResourceId
        );
    }

    private getReportFromPowerBI(accessToken: string): Promise<PowerBiReport> {
        if (typeof accessToken != "undefined" && accessToken != "") {
            console.info("Token received!");
        } else {
            throw "AccessToken not received";
        }
        azureAccessToken = accessToken;

        //Use the shared service created to fetch the report metadata/manifest from PowerBI
        if (this.properties.sharedReportId != "") {
            console.log("Calling shared report service using reportId: "+ this.properties.sharedReportId);
            return PowerBiService.GetSharedReport(
                this.context.serviceScope,
                this.properties.sharedReportId
            ).catch((err) => {
                throw err; 
              });
        } else {
            console.log("Calling report service with group/report Id: " + this.properties.groupId + "/" + this.properties.reportId);
            return PowerBiService.GetReport(
                this.context.serviceScope,
                this.properties.groupId,
                this.properties.reportId
            ).catch((err) => {
                throw err; 
              });
        }
    }

    private createErrorVisual(): void {
        if(this.properties.accessSwitch == true){
            this.domElement.innerHTML = `<div class="${styles.athenapowerbiplaceholder}"><div class="${styles.athenapowerbiplaceholdertext}">${this.properties.noAccessMessage}</div></div>`;
        }
        else{
            this.domElement.innerHTML = "";
        }
    }

    private calculateWebPartHeight(): number {
        
        let domElementWidth: number = this.domElement.offsetWidth;
        let wideScreenHeight: number = Number(
            ((domElementWidth / 16) * 9).toFixed(0)
        );
        let oldStandardScreenHeight: number = Number(
            ((domElementWidth / 4) * 3).toFixed(0)
        );

        // Set default behavior in case aspectRatio is not initialized correct.
        if(!this.properties.aspectRatio) {
            this.properties.aspectRatio = "1";
        }
        let calculatedHeight: number = wideScreenHeight;    
        
        // We set the embedding height based on the aspect ratio setting or fixed height
        switch (this.properties.aspectRatio) {
            case "1":
                calculatedHeight = wideScreenHeight;
                break;
            case "2":
                calculatedHeight = oldStandardScreenHeight;
                break;
            case "3":
                calculatedHeight = this.properties.fixedHeightOnDesktop;
                break;
        }

        // If it is a mobile device, then overrule the calculated height, and set it to the fixed mobile height
        // If the mobile height is not set, then keep it as desktop height, but add 10px, because something happens
        // when the report is small in calculated aspect ratio, so that it becomes too low and scroll bar appears. Therefore enlarge a bit.
        if(isMobile) {
            if(this.properties.fixedHeightOnMobile) {
                calculatedHeight = this.properties.fixedHeightOnMobile;
            } else {
                calculatedHeight = calculatedHeight + 10;
            }
        }

        return calculatedHeight;
    }

    private embedReport(report: PowerBiReport): void {
        if (!report) {
            throw "Argument error: PowerBi Report not received";
        }

        const containerId: string = "PowerBIContainer_" + this.instanceId;
        if(this.properties.linkSwitch){
            this.domElement.innerHTML = `<div> <a href="${this.properties.link}" target="_blank" class="${styles.block}"></a> </div><div  id="${containerId}" class="${styles.athenapowerbi}"></div> `; 
        }
        else{
            this.domElement.innerHTML = `<div  id="${containerId}" class="${styles.athenapowerbi}"></div> `;
        }
        const iFrameContainer = document.getElementById(containerId);
        let calculatedHeight = this.calculateWebPartHeight();
        this.setWebPartHeight(calculatedHeight);
        let configuration: any = this.createPowerBiConfiguration(report);

        //console.log("Config" + JSON.stringify(configuration));

        const powerbi = new pbi.service.Service(
            pbi.factories.hpmFactory,
            pbi.factories.wpmpFactory,
            pbi.factories.routerFactory
        );
        powerbi.reset(iFrameContainer);
        powerbi.embed(iFrameContainer, configuration);
    }

    private createPowerBiConfiguration(report: PowerBiReport) {
        //Documentation of this configuration: https://github.com/Microsoft/PowerBI-JavaScript/wiki/Embed-Configuration-Details#settings
        //Embed for mobile: https://github.com/microsoft/PowerBI-JavaScript/wiki/Embed-For-Mobile


        let configuration: any = {
            type: "report",
            id: report.id,
            embedUrl: report.embedUrl,
            accessToken: azureAccessToken,
            tokenType: models.TokenType.Aad,
            permissions: models.Permissions.All,
            viewMode: models.ViewMode.View,
            settings: {
                filterPaneEnabled: this.properties.showFiltering,
                navContentPaneEnabled: this.properties.showPageTabs,
                panes: {
                    filters: {
                        visible: this.properties.showFiltering,
                    },
                },
                background: this.properties.transparentBackgroundOnDesktop ? models.BackgroundType.Transparent : models.BackgroundType.Default,
            },
        };
        // if(this.properties.transparentBackgroundOnDesktop) {
        //     configuration.settings.background = models.BackgroundType.Transparent
        // }

        
        // If we are on a mobile device, then handle all properties for mobile
        if (isMobile) {
            
            configuration.settings.layoutType = models.LayoutType.MobilePortrait;
            
            if(this.properties.transparentBackgroundOnMobile) {
                configuration.settings.background = models.BackgroundType.Transparent
            } else {
                configuration.settings.background = models.BackgroundType.Default
            }

        }

        return configuration;
    }

    // https://dreamsof.dev/2020-09-21-typescript-upgrade-breaking-dataversion-get-override-spfx11/
    // @ts-ignore
    protected get dataVersion(): Version {
        return Version.parse("1.0");
    }

    protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
        return {
            pages: [
                {
                    header: {
                        description: strings.PropertyPaneDescription,
                    },
                    groups: [
                        {
                            groupName: strings.ReportGroupName,
                            groupFields: [
                                PropertyPaneTextField("groupId", {
                                    label: strings.GroupIdFieldLabel,
                                }),
                                PropertyPaneTextField("reportId", {
                                    label: strings.ReportIdFieldLabel,
                                }),
                            ],
                        },
                        {
                            groupName: strings.MyReportGroupName,
                            groupFields: [
                                PropertyPaneTextField("sharedReportId", {
                                    label: strings.ReportIdFieldLabel,
                                }),
                            ],
                        },
                        {
                            groupName: strings.ReportPropGroupName,
                            groupFields: [
                                PropertyPaneToggle("showPageTabs", {
                                    label: "Show Page Tabs",
                                    onText: "Yes",
                                    offText: "No",
                                }),
                                PropertyPaneToggle("showFiltering", {
                                    label: "Show Filtering",
                                    onText: "Yes",
                                    offText: "No",
                                }),
                                PropertyPaneToggle("transparentBackgroundOnDesktop", {
                                    label: "Transparent Background on Desktop",
                                    onText: "Yes",
                                    offText: "No",
                                }),
                                PropertyPaneToggle("transparentBackgroundOnMobile", {
                                    label: "Transparent Background on Mobile",
                                    onText: "Yes",
                                    offText: "No",
                                }),
                                PropertyPaneToggle("hideOnMobile", {
                                    label: "Hide on mobile devices",
                                    onText: "Yes",
                                    offText: "No",
                                }),
                            ],
                        },
                        {
                            groupName: strings.ReportSizeGroupName,
                            groupFields: [
                                PropertyPaneDropdown("aspectRatio", {
                                    label: "Select a display ratio",
                                    options: [
                                        { key: "1", text: "16:9" },
                                        { key: "2", text: "4:3" },
                                        { key: "3", text: "Fixed height" },
                                    ],
                                    selectedKey: "1",
                                }),
                                PropertyPaneTextField("fixedHeightOnDesktop", {
                                    label: strings.ReportFixedHeightLabel,
                                    disabled: !enableFixedHeightField,
                                }),
                                PropertyPaneTextField("fixedHeightOnMobile", {
                                    label: strings.ReportHeightOnMobileLabel,
                                    disabled: false,
                                }),
                            ],
                        },
                        {
                            groupName: strings.ErrorGroupName,
                            groupFields: [
                                PropertyPaneToggle('accessSwitch', {
                                    label: strings.AccessSwitchLabel,
                                }),
                                PropertyPaneTextField("noAccessMessage", {
                                    label: strings.NoAccessLabel,
                                    disabled: !this.properties.accessSwitch,
                                }),
                                PropertyPaneToggle('linkSwitch', {
                                    label: strings.LinkSwitchLabel,
                                }),  
                                PropertyPaneTextField("link", {
                                    label: strings.LinkLabel,
                                    disabled: !this.properties.linkSwitch,
                                }),        
                            ],
                        },
                    ],
                },
            ],
        };
    }
}
