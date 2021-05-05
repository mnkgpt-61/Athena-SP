//
// Overall documentation for embedding PowerBI using JavaScript SDK 
//
// https://docs.microsoft.com/en-us/javascript/api/overview/powerbi/
//
import { Version, DisplayMode } from "@microsoft/sp-core-library";
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneToggle, PropertyPaneDropdown, } from "@microsoft/sp-property-pane";
import styles from "./AthenaPowerbiWebPart.module.scss";
import * as strings from "AthenaPowerbiWebPartStrings";
import { IAthenaBaseProperties, AthenaBaseWebPart, } from "../../framework/athenaBaseWebPart";
// https://github.com/microsoft/PowerBI-JavaScript
import { Utilities } from '../../framework/Utilities';

import * as models from "powerbi-models";
import * as pbi from "powerbi-client";

import { PowerBiReport } from "./../../models/PowerBiModels";
import { PowerBiService } from "./../../services/PowerBiService";
import { Embed } from "embed";
import { HighContrastSelector } from "office-ui-fabric-react";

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
    private static powerbiApiResourceId = "https://analysis.windows.net/powerbi/api";
    private containerId: string = "PowerBIContainer_";
    private loadingId: string = "PowerBIContainerLoading_";
    private mql2: MediaQueryList = window.matchMedia("(orientation: landscape)");

    public render(currentPage?: string): void {
        if (this.properties.reportClickLinkEnabled) {
            this.domElement.innerHTML = `<div id="${this.loadingId + this.instanceId}" style="display: block; margin-left: auto; margin-right: auto; width: 50%;"><img src="` + Utilities.getCurrentSiteRelativeCollectionUrl() + `/_layouts/images/progress.gif"></div><div><a href="${this.properties.ReportClickLinkUrl}" target="_blank" class="${styles.block}"></a></div><div id="${this.containerId + this.instanceId}" style="height:100%" class="${styles.athenapowerbi}"></div>`;
        }
        else {
            this.domElement.innerHTML = `<div id="${this.loadingId + this.instanceId}" style="display: block; margin-left: auto; margin-right: auto; width: 50%;"><img src="` + Utilities.getCurrentSiteRelativeCollectionUrl() + `/_layouts/images/progress.gif"></div><div id="${this.containerId + this.instanceId}" style="height:100%" class="${styles.athenapowerbi}"></div>`;
        }

        this.initializePropertyPaneSettings();
        this.initializeIsMobile();
        this.clearWebPartMargin();
        this.clearWebPartPadding();

        if (this.shouldHideWebPart()) {
            this.hideWebPart();
            return;
        }

        if (!this.validateWebPartProperties()) {
            this.createPlaceholderVisual();
            return;
        }

        const loadingContainer = document.getElementById(this.loadingId + this.instanceId);
        loadingContainer.style.display = "";

        this.getTokenProvider()
            .then(this.getAccessToken)
            .then((accessToken: string) => {
                return this.getReportFromPowerBI(accessToken);
            })
            .then((report: PowerBiReport) => {
                console.log("PBI: PBI Report received [" + report.id + "] [" + report.accessToken + "] [" + currentPage + "] -> Embedding report");
                if (currentPage !== undefined && currentPage !== null && currentPage !== "") {
                    console.log("PBI: Setting Page: " + currentPage);
                    report.pageName = currentPage;
                }
                let embeddedreport: pbi.Embed = this.embedReport(report);

                if(!isMobile && !isIpad){
                    this.domElement.insertBefore(this.setFullScreenBtn(embeddedreport), this.domElement.children[0]);
                }
                
                console.log("Report value from getToken: ", embeddedreport);
                embeddedreport.on("loaded", (event: any)  => {
                    console.log("SELECTED: [loaded] " + Object.getOwnPropertyNames(event.detail));
                    // SELECTED: [loaded] initiator
                    let lc = document.getElementById(this.loadingId + this.instanceId);
                    lc.style.display = "none";
                    embeddedreport.off("loaded");
                });

                embeddedreport.on("rendered", (revent: any)  => {
                    console.log("SELECTED: [rendered] " + Object.getOwnPropertyNames(revent.detail));
                    // SELECTED: [rendered] initiator
                    embeddedreport.off("rendered");
                    embeddedreport.on("pageChanged", (event: any) => {
                        let page = event.detail.newPage;
                        console.log("SELECTED: [pageChanged] " + Object.getOwnPropertyNames(event.detail));
                        // SELECTED: [pageChanged] initiator,newPage
                        embeddedreport.off("loaded");
                        embeddedreport.off("rendered");
                        embeddedreport.off("pageChanged");
                        //this.render(page.name);
                    });
                });

                // https://docs.microsoft.com/en-us/javascript/api/overview/powerbi/handle-events
                embeddedreport.on("dataSelected", (event: any) => {
                    console.log("SELECTED: [dataSelected] " + Object.getOwnPropertyNames(event.detail));
                    // embeddedreport.off("dataSelected");
                });

                embeddedreport.on("buttonClicked", (event: any) => {
                    console.log("SELECTED: [buttonClicked] " + Object.getOwnPropertyNames(event.detail));
                    // SELECTED: [buttonClicked] title,id,type,bookmark
                    // embeddedreport.off("buttonClicked");
                });

                // embeddedreport.on("saved ", (event: any) => {
                //     console.log("SELECTED: [saved] " + Object.getOwnPropertyNames(event.detail));
                //     // embeddedreport.off("saved");
                // });

                // embeddedreport.on("dataHyperlinkClicked", (event: any) => {
                //     console.log("SELECTED: [dataHyperlinkClicked] " + Object.getOwnPropertyNames(event.detail));
                //     // embeddedreport.off("dataHyperlinkClicked");
                // });

                // embeddedreport.on("saveAsTriggered", (event: any) => {
                //     console.log("SELECTED: [saveAsTriggered] " + Object.getOwnPropertyNames(event.detail));
                //     // embeddedreport.off("saveAsTriggered");
                // });

                embeddedreport.on("selectionChanged", (event: any) => {
                    console.log("SELECTED: [selectionChanged] " + Object.getOwnPropertyNames(event.detail));
                    // SELECTED: [selectionChanged] report,page,visual,dataPoints,regions,filters
                    // embeddedreport.off("selectionChanged");
                });

                embeddedreport.on("swipeStart", (event: any) => {
                    console.log("SELECTED: [swipeStart] " + Object.getOwnPropertyNames(event.detail));
                    // SELECTED: [swipeStart] initiator,swipeEvent
                    // embeddedreport.off("swipeStart");
                });

                embeddedreport.on("swipeEnd", (event: any) => {
                    console.log("SELECTED: [swipeEnd]" + Object.getOwnPropertyNames(event.detail));
                    // SELECTED: [swipeEnd]initiator,swipeEvent
                    // embeddedreport.off("swipeEnd");
                });

                embeddedreport.on("error", (event: any) => {
                    if (event.detail.message === "mobileLayoutError") {
                        console.warn("WARNING: " + event.detail.message + " [" + event.detail.detailedMessage + "]");
                    }
                    else {
                        console.error("SELECTED: [error] " + event.detail.message + " [" + event.detail.detailedMessage + "]");
                        // console.error("SELECTED: [error] " + Object.getOwnPropertyNames(event.detail));
                        // SELECTED: [error] message,detailedMessage
                        let lc = document.getElementById(this.loadingId + this.instanceId);
                        lc.style.display = "none";
                        embeddedreport.off("error");
                        this.createErrorVisual();
                    }

                });
                return embeddedreport;
            })
            .catch((error: any) => {
                console.error("REPORT RENDER ERROR: " + error);
                let lc = document.getElementById(this.loadingId + this.instanceId);
                lc.style.display = "none";
                this.createErrorVisual();
            });
    }

    private setFullScreenBtn(embeddedreport: pbi.Embed): HTMLElement{
        let fullScreenBtn = document.createElement("button");
        fullScreenBtn.innerText = "Full Screen Mode";
        fullScreenBtn.setAttribute("id","fullScreenPowerBiBtn");
        fullScreenBtn.onclick = () => {
            embeddedreport.fullscreen();
        };

        let styleOnHover = document.createElement("style");
        styleOnHover.appendChild(document.createTextNode("#fullScreenPowerBiBtn {background: white; border: none; transition: 0.25s; margin-left: 1em;} #fullScreenPowerBiBtn:hover {box-shadow: 0 0.5em 0.5em -0.4em var(--hover); transform: translateY(-0.10em); cursor: pointer;}"));
        document.querySelector("head").appendChild(styleOnHover);

        return fullScreenBtn;
    }

    private initializePropertyPaneSettings(): void {
        var initmql: MediaQueryList = window.matchMedia("(orientation: landscape)");
        isLandscape = (initmql !== null && initmql !== undefined && initmql.matches === true);
        window.addEventListener("orientationchange", () => {
            console.log("PBI: Orientation Changed Check");
            let mql = window.matchMedia("(orientation: landscape)");
            if (mql.matches) {
                console.log("PBI: Orientation Changed");
                isLandscape = true;
                if (isIpad) {
                    this.render();
                }
            }
            else{
                isLandscape = false;
                if (isIpad) {
                    this.render();
                }
            }
            console.log("PBI: isLandscape: [" + isLandscape + "] - isIpad: [" + isIpad + "]");
        }, false);

        enableFixedHeightField = this.properties.aspectRatio === "3";
    }

    private initializeIsMobile(): void {
        // console.log("PBI: initializeIsMobile()");
        isMobile = /Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini/i.test(
            navigator.userAgent
        );
        isIpad = /iPad/i.test(
            navigator.userAgent
        );
        if (isMobile) {
            console.log("Mobile device detected");
            if (isIpad) {
                console.log("ipad device detected");
            }
        }
        else {
            console.log("Desktop device detected");
        }
    }

    private shouldHideWebPart(): boolean {
        // console.log("PBI: shouldHideWebPart()");

        //Never hide webpart if we are in edit mode
        if (this.displayMode == DisplayMode.Edit) {
            return false;
        }

        //Hide the webpart if properties are not configured and we are not in edit mode
        if (this.displayMode == DisplayMode.Read && !this.validateWebPartProperties()) {
            return true;
        }

        //Hide webpart if it is configured to be hidden on mobile
        if (isMobile && this.properties.hideOnMobile) {
            return true;
        }
    }

    private hideWebPart(): void {
        // console.log("PBI: Hiding PowerBI embedding webpart");
        this.domElement.style.display = "none";
    }

    private clearWebPartMargin(): void {
        // console.log("PBI: clearWebPartMargin()");
        if (!this.renderedOnce) {
            this.domElement.style.margin = "0";
        }
    }

    private clearWebPartPadding(): void {
        // console.log("PBI: clearWebPartPadding()");
        if (!this.renderedOnce) {
            this.domElement.style.padding = "0";
        }
    }

    private setWebPartHeight(height: number): void {
        // console.log("PBI: setWebPartHeight()");

        if ((this.properties.reportFitToScreen === true && !isMobile)) {
            let barHeight = this.getSuiteBarAndHeaderHeight();
            let newHeight: number = window.innerHeight - barHeight;
            let newWidth: number;
            switch (this.properties.aspectRatio) {
                case "1":
                    newWidth = Number((newHeight * 16 / 9).toFixed(0));
                    break;
                case "2":
                    newWidth = Number((newHeight * 4 / 3).toFixed(0));
                    break;
                case "3":
                    newWidth = Number((newHeight * 16 / 9).toFixed(0));
                    break;
            }
            this.domElement.style.height = newHeight + "px";
            this.domElement.style.width = newWidth + "px";
        }
        else {
            this.domElement.style.height = height + "px";
        }
    }

    private getSuiteBarAndHeaderHeight(): number {
        // console.log("PBI: getSuiteBarAndHeaderHeight()");
        let suiteBarHeight = document.getElementById("SuiteNavPlaceholder").offsetHeight;
        let headerHeight = document.getElementById("spSiteHeader").offsetHeight;
        return suiteBarHeight + headerHeight;
    }

    private validateWebPartProperties(): boolean {
        // console.log("PBI: validateWebPartProperties()");
        if (
            (this.properties.groupId != "" &&
                this.properties.reportId == "") || (this.properties.reportId != "" && this.properties.groupId == "") ||
            (this.properties.sharedReportId == "" && this.properties.groupId == "" && this.properties.reportId == "")
        ) {
            console.warn("PBI: Please configure the PowerBI ReportID and WorkspaceID");
            return false;
        }
        return true;
    }

    private createPlaceholderVisual(): void {
        // console.log("PBI: createPlaceholderVisual()");
        this.domElement.innerHTML = `<div class="${styles.athenapowerbiplaceholder}"><div class="${styles.athenapowerbiplaceholdertext}">Configure a Power BI report embedding here.</div></div>`;
    }

    private getTokenProvider(): any {
        // console.log("PBI: getTokenProvider()");
        return this.context.aadTokenProviderFactory.getTokenProvider();
    }

    private getAccessToken(tokenProvider: any): Promise<string> {
        // console.log("PBI: Attempting to get Access token received from SP Token Factory...");
        return tokenProvider.getToken(AthenaPowerbiWebPart.powerbiApiResourceId);
    }

    private getReportFromPowerBI(accessToken: string): Promise<PowerBiReport> {
        // console.log("PBI: getReportFromPowerBI()");
        if (accessToken !== undefined && accessToken !== null && accessToken != "") {
            console.log("PBI: AccessToken received");
        } else {
            // console.log("PBI: No AccessToken received");
            throw "AccessToken not received";
        }
        azureAccessToken = accessToken;

        //Use the shared service created to fetch the report metadata/manifest from PowerBI
        if (this.properties.sharedReportId != "") {
            return PowerBiService.GetSharedReport(this.context.serviceScope, this.properties.sharedReportId).catch((err) => { throw err; });
        } else {
            return PowerBiService.GetReport(this.context.serviceScope, this.properties.groupId, this.properties.reportId).catch((err) => { throw err; });
        }
    }

    private createErrorVisual(): void {
        // console.log("PBI: createErrorVisual()");
        if (this.properties.notAuthorizedMessageSwitch === true) {
            this.domElement.innerHTML = `<div class="${styles.athenapowerbiplaceholder}"><div class="${styles.athenapowerbiplaceholdertext}">${this.properties.notAuthorizedMessage}</div></div>`;
        }
        else {
            this.domElement.innerHTML = "";
        }
    }

    private calculateWebPartHeight(): number {
        // console.log("PBI: calculateWebPartHeight()");
        let domElementWidth: number = this.domElement.offsetWidth;
        let wideScreenHeight: number = Number(
            ((domElementWidth / 16) * 9).toFixed(0)
        );
        let oldStandardScreenHeight: number = Number(
            ((domElementWidth / 4) * 3).toFixed(0)
        );

        // Set default behavior in case aspectRatio is not initialized correct.
        if (!this.properties.aspectRatio) {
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
        if ((isMobile && !isIpad) || (isMobile && isIpad && !isLandscape)) {
            if (this.properties.fixedHeightOnMobile) {
                calculatedHeight = this.properties.fixedHeightOnMobile;
            } else {
                calculatedHeight = calculatedHeight + 10;
            }
        }

        return calculatedHeight;
    }

    // Embed the report
    private embedReport(report: PowerBiReport): pbi.Embed {
        // console.log("PBI: embedReport()");
        if (report === undefined || report === null) {
            // console.log("PBI: Report not received");
            throw "Argument error: PowerBi Report not received";
        }

        const iFrameContainer = document.getElementById(this.containerId + this.instanceId);
        iFrameContainer.parentElement.style.margin = "auto";
        let calculatedHeight = this.calculateWebPartHeight();
        this.setWebPartHeight(calculatedHeight);
        let configuration: any = this.createPowerBiConfiguration(report);

        const powerbi = new pbi.service.Service(
            pbi.factories.hpmFactory,
            pbi.factories.wpmpFactory,
            pbi.factories.routerFactory
        );
        powerbi.reset(iFrameContainer);
        return powerbi.embed(iFrameContainer, configuration);
    }

    private createPowerBiConfiguration(report: PowerBiReport) {
        // console.log("PBI: createPowerBiConfiguration()");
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
            pageName: (report.pageName === undefined || report.pageName === null || report.pageName === "") ? undefined : report.pageName,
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

        // If we are on a mobile device, then handle all properties for mobile, exception for ipad (if ipad is in landscape, we use desktop view)
        if ((isMobile && !isIpad) || (isMobile && isIpad && !isLandscape)) {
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
                                    checked: this.properties.reportFitToScreen === true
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
                                    checked: this.properties.notAuthorizedMessageSwitch === true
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
                                    checked: this.properties.reportClickLinkEnabled === true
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
                                    checked: this.properties.hideOnMobile === true
                                }),
                                PropertyPaneToggle("showPageNavigationDesktop", {
                                    label: strings.FieldLabelEnablePageNavigationDesktop,
                                    onText: "Yes",
                                    offText: "No",
                                    checked: this.properties.showPageNavigationDesktop === true
                                }),
                                PropertyPaneToggle("showFilterPaneDesktop", {
                                    label: strings.FieldLabelEnableFilterPaneDesktop,
                                    onText: "Yes",
                                    offText: "No",
                                    checked: this.properties.showFilterPaneDesktop === true
                                }),
                                PropertyPaneToggle("showFilterPaneMobile", {
                                    label: strings.FieldLabelEnableFilterPaneMobile,
                                    onText: "Yes",
                                    offText: "No",
                                    checked: this.properties.showFilterPaneMobile === true
                                }),
                                PropertyPaneToggle("showtransparentBackgroundOnDesktop", {
                                    label: strings.FieldLabelEnableTransparentBackgrounDesktop,
                                    onText: "Yes",
                                    offText: "No",
                                    checked: this.properties.showtransparentBackgroundOnDesktop === true
                                }),
                                PropertyPaneToggle("showtransparentBackgroundOnMobile", {
                                    label: strings.FieldLabelEnableTransparentBackgrounMobile,
                                    onText: "Yes",
                                    offText: "No",
                                    checked: this.properties.showtransparentBackgroundOnMobile === true
                                }),
                            ],
                        },
                    ],
                },
            ],
        };
    }
}
