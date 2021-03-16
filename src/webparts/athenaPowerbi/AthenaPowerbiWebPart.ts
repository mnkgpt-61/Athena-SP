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
    
    // PowerBI Report reference
    groupId: string;
    reportId: string;
    sharedReportId: string;
    // Report size configuration
    aspectRatio: string;
    reportFitToScreen: boolean;
    fixedHeightOnDesktop: number;
    fixedWidthOnDesktop: number;
    fixedHeightOnMobile: number;
    // Communication setup
    notAuthorizedMessageSwitch: boolean;
    notAuthorizedMessage: string;
    // Link configuration
    reportClickLinkEnabled: boolean;
    ReportClickLinkUrl: string;
    // Advanced Configuration
    hideOnMobile: boolean;
    showPageNavigationDesktop: boolean;
    showFilterPaneDesktop: boolean;
    showFilterPaneMobile: boolean;
    showtransparentBackgroundOnDesktop: boolean;
    showtransparentBackgroundOnMobile: boolean;
}

var isMobile: boolean;
var isIpad: boolean;
var azureAccessToken: string;
var enableFixedHeightField: boolean;
var isLandscape: boolean;
var orientation: string;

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
        orientation = (screen.orientation).type;
        if(orientation === "landscape-primary" || orientation === "landscape-secondary" ){
            isLandscape = true;
        }
        else{
            isLandscape = false;
        }
        // Listen for orientation changes
        window.addEventListener("orientationchange", ()=>{
            orientation = (screen.orientation).type ;
            console.log("Current window orientation:" + orientation);

            if(orientation === "landscape-primary" || orientation === "landscape-secondary" ){
                isLandscape = true;
            }
            else{
                isLandscape = false;
            }
            
            if(isIpad){
                this.render();
            }
            
        // Announce the new orientation number
        console.log("landscape: "  + isLandscape + " isIpad: " + isIpad );
        }, false);

        enableFixedHeightField = this.properties.aspectRatio === "3";
   } 

    private initializeIsMobile(): void {
        isMobile = /Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(
            navigator.userAgent
        );
        isIpad = /iPad/i.test(
            navigator.userAgent
        );
        if (isMobile) {
            console.log("Mobile device detected");
            if(isIpad) {
                console.log("ipad device detected");
            }
        }
        else{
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

        if((this.properties.reportFitToScreen == true && !isMobile) || (this.properties.reportFitToScreen == true && isMobile && isIpad && isLandscape)){
            let barHeight = this.getSuiteBarAndHeaderHeight();
            let newHeight: number = window.innerHeight - barHeight;
            let newWidth: number;
            switch (this.properties.aspectRatio) {
                case "1":
                    newWidth = Number((newHeight*16/9).toFixed(0));
                    break;
                case "2":
                    newWidth = Number((newHeight*4/3).toFixed(0)); 
                    break;
                case "3":
                    newWidth = Number((newHeight*16/9).toFixed(0));
                    break;
            }
            this.domElement.style.height = newHeight + "px";
            this.domElement.style.width =  newWidth + "px";
        }
        else{
            this.domElement.style.height = height + "px";
        }
    }

    private getSuiteBarAndHeaderHeight(): number{
        let suiteBarHeight = document.getElementById("SuiteNavPlaceholder").offsetHeight;
        let headerHeight = document.getElementById("spSiteHeader").offsetHeight;
        return suiteBarHeight + headerHeight;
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
        if(this.properties.notAuthorizedMessageSwitch == true){
            this.domElement.innerHTML = `<div class="${styles.athenapowerbiplaceholder}"><div class="${styles.athenapowerbiplaceholdertext}">${this.properties.notAuthorizedMessage}</div></div>`;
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
        if(isMobile && (!isIpad && !isLandscape)) {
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
        if(this.properties.reportClickLinkEnabled){
            this.domElement.innerHTML = `<div> <a href="${this.properties.ReportClickLinkUrl}" target="_blank" class="${styles.block}"></a> </div><div  id="${containerId}" class="${styles.athenapowerbi}"></div> `; 
        }
        else{
            this.domElement.innerHTML = `<div  id="${containerId}" class="${styles.athenapowerbi}"></div> `;
        }
        const iFrameContainer = document.getElementById(containerId);
        document.getElementById(containerId).parentElement.style.margin = "auto";
        let calculatedHeight = this.calculateWebPartHeight();
        this.setWebPartHeight(calculatedHeight);
        let configuration: any = this.createPowerBiConfiguration(report);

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
        //New documentation:https://docs.microsoft.com/en-us/javascript/api/overview/powerbi/configure-report-settings

        let configuration: any = {
            type: "report",
            id: report.id,
            embedUrl: report.embedUrl,              //Embed url received from the PowerBI Report configuration received
            accessToken: azureAccessToken,          //Access token received from TokenProvider
            tokenType: models.TokenType.Aad,        //Aad selected because embeding for Organization is chosed over Application embedding
            permissions: models.Permissions.Read,   //Users can only read the report
            viewMode: models.ViewMode.View,         //Show in readonly mode
            layoutType: models.LayoutType.Master,   //Set layout type not to mobile
            settings: {
                panes: {
                    pageNavigation: {
                        visible: this.properties.showPageNavigationDesktop
                    },
                    filters: {
                        visible: this.properties.showFilterPaneDesktop,
                        expanded: false,
                    }
                },
                background: this.properties.showtransparentBackgroundOnDesktop ? models.BackgroundType.Transparent : models.BackgroundType.Default,
            },
        };
        
        // If we are on a mobile device, then handle all properties for mobile, exception for ipad (if ipad is in landscape, we use dekstop view)
        if ((isMobile && !isIpad) ||(isMobile && isIpad && !isLandscape)) {
            configuration.settings.layoutType = models.LayoutType.MobilePortrait;
            configuration.settings.panes.filters.visible = this.properties.showFilterPaneMobile;
            configuration.settings.background = this.properties.showtransparentBackgroundOnMobile ? models.BackgroundType.Transparent : models.BackgroundType.Default;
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
                            groupName: strings.PropertyPaneGroupReport,
                            groupFields: [
                                PropertyPaneTextField("groupId", {
                                    label: strings.FieldLabelGroupId,
                                }),
                                PropertyPaneTextField("reportId", {
                                    label: strings.FieldLabelReportId,
                                }),
                            ],
                        },
                        {
                            groupName: strings.PropertyPaneGroupMyReport,
                            groupFields: [
                                PropertyPaneTextField("sharedReportId", {
                                    label: strings.FieldLabelReportId,
                                }),
                            ],
                        },
                        
                        {
                            groupName: strings.PropertyPaneGroupReportSize,
                            groupFields: [
                                PropertyPaneDropdown("aspectRatio", {
                                    label: strings.FieldLabelAspectRatioDropdown,
                                    options: [
                                        { key: "1", text: "16:9" },
                                        { key: "2", text: "4:3" },
                                        { key: "3", text: "Fixed height" },
                                    ],
                                    selectedKey: "1",
                                }),
                                PropertyPaneToggle("reportFitToScreen", {
                                    label: strings.FieldLabelReportFitToScreen,
                                    onText: "Yes",
                                    offText: "No",
                                }),
                                PropertyPaneTextField("fixedHeightOnDesktop", {
                                    label: strings.FieldLabelReportFixedHeight,
                                    disabled: !enableFixedHeightField,
                                }),
                                PropertyPaneTextField("fixedHeightOnMobile", {
                                    label: strings.FieldLabelReportHeightOnMobile,
                                    disabled: false,
                                }),
                            ],
                        },
                        {
                            groupName: strings.PropertyPaneGroupCommunication,
                            groupFields: [
                                PropertyPaneToggle('notAuthorizedMessageSwitch', {
                                    label: strings.FieldLabelNotAuthorizedMessageSwitch,
                                }),
                                PropertyPaneTextField("notAuthorizedMessage", {
                                    label: strings.FieldLabelNotAuthorizedMessage,
                                    disabled: !this.properties.notAuthorizedMessageSwitch,
                                }),
                            ],
                        },
                        {
                            groupName: strings.PropertyPaneGroupLink,
                            groupFields: [
                                PropertyPaneToggle('reportClickLinkEnabled', {
                                    label: strings.FieldLabelEnableReportClickLink,
                                }),  
                                PropertyPaneTextField("ReportClickLinkUrl", {
                                    label: strings.FieldLabelReportClickLinkUrl,
                                    disabled: !this.properties.reportClickLinkEnabled,
                                }),        
                            ],
                        },
                        {
                            groupName: strings.PropertyPaneGroupAdvancedConfiguration,
                            groupFields: [
                                PropertyPaneToggle("hideOnMobile", {
                                    label: strings.FieldLabelEnableHideOnMobile,
                                    onText: "Yes",
                                    offText: "No",
                                }),
                                PropertyPaneToggle("showPageNavigationDesktop", {
                                    label: strings.FieldLabelEnablePageNavigationDesktop,
                                    onText: "Yes",
                                    offText: "No",
                                }),
                                PropertyPaneToggle("showFilterPaneDesktop", {
                                    label: strings.FieldLabelEnableFilterPaneDesktop,
                                    onText: "Yes",
                                    offText: "No",
                                }),
                                PropertyPaneToggle("showFilterPaneMobile", {
                                    label: strings.FieldLabelEnableFilterPaneMobile,
                                    onText: "Yes",
                                    offText: "No",
                                }),
                                PropertyPaneToggle("showtransparentBackgroundOnDesktop", {
                                    label: strings.FieldLabelEnableTransparentBackgrounDesktop,
                                    onText: "Yes",
                                    offText: "No",
                                }),
                                PropertyPaneToggle("showtransparentBackgroundOnMobile", {
                                    label: strings.FieldLabelEnableTransparentBackgrounMobile,
                                    onText: "Yes",
                                    offText: "No",
                                }),
                            ],
                        },
                    ],
                },
            ],
        };
    }
}
