//
// Overall documentation for embedding PowerBI using JavaScript SDK
//
// https://docs.microsoft.com/en-us/javascript/api/overview/powerbi/
//
import { Version, DisplayMode } from "@microsoft/sp-core-library";
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneToggle, PropertyPaneDropdown, IPropertyPaneGroup, PropertyPaneDynamicFieldSet, PropertyPaneDynamicField } from "@microsoft/sp-property-pane";
import { PropertyFieldSearch } from '@pnp/spfx-property-controls/lib/PropertyFieldSearch';
import styles from "./AthenaPowerbiWebPart.module.scss";
import * as strings from "AthenaPowerbiWebPartStrings";
import { IAthenaBaseProperties, AthenaBaseWebPart, } from "../../framework/athenaBaseWebPart";
// https://github.com/microsoft/PowerBI-JavaScript
import { Utilities } from '../../framework/Utilities';
import { BrowserUtilities } from '../../framework/BrowserUtilities';
import * as models from "powerbi-models";
import * as pbi from "powerbi-client";
import { INavigationDataReturn } from '../../models/INavigationDataReturn';
import { AadTokenProvider } from "@microsoft/sp-http";
import { PowerBiDashboard, PowerBiDashboardTile, PowerBiReport, PowerBiReportVisual, PowerBiPage } from "./../../models/PowerBiModels";
import { PowerBiService } from "./../../services/PowerBiService";
import { ApplicationInsights, SeverityLevel } from "@microsoft/applicationinsights-web";
// Dynamic WebPart Connections
import { DynamicProperty } from '@microsoft/sp-component-base';
import { IWebPartPropertiesMetadata } from '@microsoft/sp-webpart-base';
import { LocalStorageCache } from "../../framework/cache/LocalStorageCache";
import * as ListService from '../../services/ListService';
import { Constants } from "../../framework/Constants";
import { MSGraphClientV3 } from '@microsoft/sp-http';
export interface IAthenaPowerbiWebPartProps extends IAthenaBaseProperties {
    // PowerBI Report reference
    pbiVisual: string;
    groupId: string;
    reportId: string;
    sharedReportId: string;
    dashboardId: string;
    tileId: string;
    reportVisualName: string;
    reportPage: string;
    searchValue: string;
    reportPagesByReportId: string;

    // Report size configuration
    reportVisualSearch: string;
    visualHeight: number;
    visualWidth: number;
    tileHeight: number;
    tileWidth: number;
    dashboardHeight: number;
    dashboardWidth: number;
    aspectRatio: string;
    reportFitToScreen: boolean;
    fixedHeightOnDesktop: number;
    fixedWidthOnDesktop: number;
    fixedBackgroundColor: string;
    fixedHeightOnMobile: number;
    fixedHeightOnMobileUnit: boolean;
    // Communication setup
    notAuthorizedMessageSwitch: boolean;
    notAuthorizedMessage: string;
    notAuthorizedMessageLink: string;
    notAuthorizedMessageLinkText: string;
    serviceNowMessageLink: string;
    serviceNowMessageLinkText: string;

    // Link configuration
    reportClickLinkEnabled: boolean;
    ReportClickLinkUrl: string;
    // Advanced Configuration
    enableFullScreen: boolean;
    enableResetFilter: boolean;
    showDetails: boolean;
    hideOnMobile: boolean;
    showPageNavigationDesktop: boolean;
    showFilterPaneDesktop: boolean;
    showFilterPaneMobile: boolean;
    showtransparentBackgroundOnDesktop: boolean;
    showtransparentBackgroundOnMobile: boolean;
    showBookmarksPane: boolean;
    useFabricURL:boolean;

    userFilter: DynamicProperty<string>;
}

var azureAccessToken: string;
var enableFixedHeightField: boolean;
var enableFixedWidthField: boolean;
var enableFixedBackgroundColor: boolean;
var isLandscape: boolean;
var orientation: string;
let reportName: string;
const MINUTES_BEFORE_EXPIRATION = 10;
const INTERVAL_TIME = 1000 * 120;
const enum pbiVisuals { Report = "1", Dashboard = "2", Tile = "3", SharedReport = "4", ReportVisual = "5" }
const initmql: MediaQueryList = window.matchMedia("(orientation: landscape)");
let userID: string;


export default class AthenaPowerbiWebPart extends AthenaBaseWebPart<IAthenaPowerbiWebPartProps> {
    private static powerbiApiResourceId = "https://analysis.windows.net/powerbi/api";
    private containerId: string = "PowerBIContainer_";
    private loadingId: string = "PowerBIContainerLoading_";
    private intervalTimerId: any = null;
    private lastToken: string = null;
    private currentReport: pbi.Embed = null;
    private _appInsightsErrorLog: ApplicationInsights;
    private _appInsightsReportLog: ApplicationInsights;
    private webpartName = "AthenaPowerBI";
    private _graphClient: MSGraphClientV3;
    protected GetGraphClient(): Promise<MSGraphClientV3> {
        return this._graphClient ? Promise.resolve(this._graphClient) :
            this.context.msGraphClientFactory.getClient("3")
                .then(graphClient => {
                    this._graphClient = graphClient;
                    return graphClient;
                });
    }
    // private dataService: ListService.ListService;
    // @ts-ignore
    protected get propertiesMetadata(): IWebPartPropertiesMetadata {
        return {
            "userFilter": { dynamicPropertyType: "object" }
        };
    }

    public async onInit(): Promise<void> {
        const localCache = new LocalStorageCache();
        let aiErrorLogConnectionstring = localCache.get(Constants.workspaceAIErrorLogConnectionstring + this.context.pageContext.web.absoluteUrl.split("sites/")[1]);
        if (aiErrorLogConnectionstring == null) {
            let dataService = new ListService.ListService(this.context, this.context.serviceScope);
            await dataService.getConfigFilesFromFolder(this.context.pageContext.web.absoluteUrl, this.context.pageContext.web.serverRelativeUrl + Constants.configUrl, Constants.workspaceAIErrorLogConnectionstring)
                .then((keyFetched: string) => { aiErrorLogConnectionstring = keyFetched; })
                .catch((err) => {
                    console.error("ERROR Getting Config json: " + JSON.stringify(err));
                });
        }

        this._appInsightsErrorLog = new ApplicationInsights({ config: { connectionString: aiErrorLogConnectionstring } });
        this._appInsightsErrorLog.loadAppInsights();
        let aiReportLogConnectionstring = localCache.get(Constants.workspaceAIReportLogConnectionstring + this.context.pageContext.web.absoluteUrl.split("sites/")[1]);
        if (aiReportLogConnectionstring == null) {
            let dataService = new ListService.ListService(this.context, this.context.serviceScope);
            await dataService.getConfigFilesFromFolder(this.context.pageContext.web.absoluteUrl, this.context.pageContext.web.serverRelativeUrl + Constants.configUrl, Constants.workspaceAIReportLogConnectionstring)
                .then((keyFetched: string) => { aiReportLogConnectionstring = keyFetched; })
                .catch((err) => {
                    console.error("ERROR Getting Config json: " + JSON.stringify(err));
                });
        }

        this._appInsightsReportLog = new ApplicationInsights({ config: { connectionString: aiReportLogConnectionstring } });
        this._appInsightsReportLog.loadAppInsights();
        if (this.properties.showDetails == undefined) {
            this.properties.showDetails = true;
        }
        return super.onInit();
    }
    public async updateToken() {
        if (this.validateWebPartProperties() && this.currentReport !== undefined && this.currentReport !== null) {
            let accessToken: string = await PowerBiService.GetAccessToken(await this.getTokenProvider());
            if (this.lastToken === undefined || this.lastToken === null || accessToken !== this.lastToken) {
                this.lastToken = accessToken;
                await this.currentReport.setAccessToken(accessToken);
                console.log("PBI Token Updated()");
            }
        }
    }

    public async render(currentPage?: string) {
        userID = await this.getUserDetails();
        console.log("guest user",this.context.pageContext.user.isExternalGuestUser);
        this._appInsightsReportLog.trackEvent({ name: 'Report Render', properties: { userID: userID, email: this.context.pageContext.user.email, component: this.webpartName, message: "Called From Render Method", "GroupID": this.properties.groupId, "ReportID": this.properties.reportId, "DashBoardID": this.properties.dashboardId } });
        let userFilterString: string = this.properties.userFilter.tryGetValue();
        if ((userFilterString ? userFilterString.length : null) != undefined) {
            let userFilterArray: INavigationDataReturn = JSON.parse(userFilterString);
            switch (userFilterArray.ReportType) {
                case "report":
                    this.properties.pbiVisual = pbiVisuals.Report;
                    this.properties.reportPage = userFilterArray.ReportPage;
                    this.properties.reportId = userFilterArray.ReportId;
                    this.properties.groupId = userFilterArray.GroupId;
                    break;
                case "dashboard":
                    this.properties.pbiVisual = pbiVisuals.Dashboard;
                    this.properties.dashboardId = userFilterArray.DashboardId;
                    this.properties.groupId = userFilterArray.GroupId;
                    this.properties.dashboardWidth = userFilterArray.Width;
                    this.properties.dashboardHeight = userFilterArray.Height;
                    break;
                case "sharedReport":
                    this.properties.pbiVisual = pbiVisuals.SharedReport;
                    this.properties.reportPage = userFilterArray.ReportPage;
                    this.properties.reportId = userFilterArray.ReportId;
                    break;
                case "reportVisual":
                    this.properties.pbiVisual = pbiVisuals.ReportVisual;
                    this.properties.groupId = userFilterArray.GroupId;
                    this.properties.reportId = userFilterArray.ReportId;
                    this.properties.reportPage = userFilterArray.ReportPage;
                    this.properties.reportVisualName = userFilterArray.ReportVisualName;
                    this.properties.visualWidth = userFilterArray.Width;
                    this.properties.visualHeight = userFilterArray.Height;
                    break;
                case "dashboardTile":
                    this.properties.pbiVisual = pbiVisuals.Tile;
                    this.properties.dashboardId = userFilterArray.DashboardId;
                    this.properties.tileId = userFilterArray.TileId;
                    this.properties.tileWidth = userFilterArray.Width;
                    this.properties.tileHeight = userFilterArray.Height;
                    break;
                default:
                    break;
            }
        }

        if (this.properties.reportClickLinkEnabled) {
            this.domElement.innerHTML = `<div id="${this.loadingId + this.instanceId}" style="display: block; margin-left: auto; width: 50%;"><img src="` + this.context.pageContext.web.absoluteUrl + `/SiteAssets/Loading_25x25.gif"></div><div><a href="${this.properties.ReportClickLinkUrl}" target="_blank" class="${styles.block}"></a></div><div id="${this.containerId + this.instanceId}" style="width:100%" class="${styles.athenapowerbi}"></div>`;
        }
        else {
            this.domElement.innerHTML = `<div id="${this.loadingId + this.instanceId}" style="display: block; margin-left: auto; width: 50%;"><img src="` + this.context.pageContext.web.absoluteUrl + `/SiteAssets/Loading_25x25.gif"></div><div id="${this.containerId + this.instanceId}" style="width:100%" class="${styles.athenapowerbi}"></div>`;
        }

        this.initializePropertyPaneSettings();
        this.clearWebPartMargin();
        this.clearWebPartPadding();

        if (this.intervalTimerId === undefined || this.intervalTimerId === null) {
            this.intervalTimerId = setInterval(() => this.updateToken(), INTERVAL_TIME);
        }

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

        try {
            azureAccessToken = await PowerBiService.GetAccessToken(await this.getTokenProvider());
            if (Utilities.IsNotNullOrEmpty(azureAccessToken)) {
                let report: PowerBiReport;
                let dashboard: PowerBiDashboard;
                let tile: PowerBiDashboardTile;
                let reportVisual: PowerBiReportVisual = {
                    reportId: "",
                    embedUrl: "",
                    accessToken: "",
                    visualName: "",
                    pageName: ""
                };
                let embeddedreport: pbi.Report;

                if (this.properties.pbiVisual === undefined || this.properties.pbiVisual == pbiVisuals.Report || this.properties.pbiVisual == pbiVisuals.SharedReport) {
                    report = await this.getReportFromPowerBI(azureAccessToken);
                    if (report !== undefined && report !== null) {
                        reportName = report.name;
                        if (this.properties.reportPage != null) {
                            report.pageName = this.properties.reportPage;
                        }
                        if (Utilities.IsNotNullOrEmpty(currentPage)) {
                            report.pageName = currentPage;
                        }
                        embeddedreport = await this.embedReport(report);

                    }
                }
                //Dashboard
                else if (this.properties.pbiVisual == pbiVisuals.Dashboard) {
                    dashboard = await this.getDashboardFromPowerBI(azureAccessToken);
                    debugger;
                    if (dashboard !== undefined && dashboard !== null) {
                        embeddedreport = await this.embedDashboard(dashboard);
                    }
                }
                //Tile
                else if (this.properties.pbiVisual == pbiVisuals.Tile) {
                    tile = await this.getTileFromPowerBI(azureAccessToken);
                    if (tile !== undefined && tile !== null) {
                        embeddedreport = await this.embedTile(tile);

                        embeddedreport.on("tileLoaded", (event: any) => {
                            // [loaded] initiator
                            let lc = document.getElementById(this.loadingId + this.instanceId);
                            lc.style.display = "none";
                            embeddedreport.off("tileLoaded");
                        });
                    }
                }
                //Visual
                else if (this.properties.pbiVisual == pbiVisuals.ReportVisual) {
                    report = await this.getReportFromPowerBI(azureAccessToken);
                    if (report !== undefined && report !== null) {
                        console.log(this.properties.reportPage);
                        reportVisual.accessToken = report.accessToken;
                        reportVisual.embedUrl = report.embedUrl;
                        reportVisual.pageName = this.properties.reportPage;
                        reportVisual.reportId = report.id;
                        reportVisual.visualName = this.properties.reportVisualName;
                        report.pageName = this.properties.reportPage;
                        embeddedreport = await this.embedVisual(reportVisual, report);
                    }
                }
                this.currentReport = embeddedreport;
                if (!BrowserUtilities.IsMobile() === true) {
                    if (document.querySelector(".ButtonContainer") !== null) {
                        //Remove previous Full Screen element generated before token issued
                        if (document.querySelector("button[id='fullScreenPowerBiBtn']") !== null) {
                            document.querySelector("button[id='fullScreenPowerBiBtn']").remove();
                        }

                        //Remove previous reset Screen element generated before token issued
                        if (document.querySelector("button[id='resetFilterPowerBiBtn']") !== null) {
                            document.querySelector("button[id='resetFilterPowerBiBtn']").remove();
                        }
                        if (document.querySelector("button[id='detailsPowerBiBtn']") !== null) {
                            document.querySelector("button[id='detailsPowerBiBtn']").remove();
                        }
                    }
                    this.domElement.style.display = "flex";
                    this.domElement.style.flexDirection = "row-reverse";
                    this.domElement.insertBefore(this.setBtnContainer(embeddedreport), this.domElement.children[0]);
                }
                else {
                    if (document.querySelector("button[id='fullScreenPowerBiBtn']") !== null) {
                        document.querySelector("button[id='fullScreenPowerBiBtn']").remove();
                    }
                    if (document.querySelector("button[id='detailsPowerBiBtn']") !== null) {
                        document.querySelector("button[id='detailsPowerBiBtn']").remove();
                    }
                }

                embeddedreport.on("loaded", (event: any) => {
                    // [loaded] initiator
                    let lc = document.getElementById(this.loadingId + this.instanceId);
                    lc.style.display = "none";
                    embeddedreport.off("loaded");
                });

                embeddedreport.on("rendered", async (revent: any) => {
                    this.visualsByReportPageList.length = 0;
                    await embeddedreport.getPages().then((pages) => {
                        return pages[0].getVisuals().then((visuals) => (visuals.forEach(d => {
                            if (d.title !== undefined) {
                                this.visualsByReportPageList.push({
                                    key: d.name,
                                    text: d.title,
                                });
                            }
                        })));
                    });
                    this.context.propertyPane.refresh();

                    // [pageChanged] initiator,newPage
                    embeddedreport.off("pageChanged");
                    embeddedreport.on("pageChanged", (event: any) => {
                        this.visualsByReportPageList.length = 0;
                        let page = event.detail.newPage;
                        page.getVisuals()
                            .then(visuals => {
                                (visuals.forEach(d => {
                                    if (d.title != undefined) {
                                        this.visualsByReportPageList.push({
                                            key: d.name,
                                            text: d.title,
                                        });
                                    }
                                }));
                            });
                        this.properties.reportPage = page.name;
                        this.properties.reportPagesByReportId = page.displayName;
                        if (this.context.pageContext.user.email == undefined || this.context.pageContext.user.email == null || this.context.pageContext.user.email == '') {
                            this._appInsightsReportLog.trackEvent({ name: 'Page Change', properties: { userID: userID, email: this.context.pageContext.user.displayName, component: this.webpartName, "PageName": page.displayName, "Page GUID": page.name, "GroupID": this.properties.groupId, "ReportID": this.properties.reportId, "DashBoardID": this.properties.dashboardId, "ReportName": reportName } });
                        }
                        else
                            this._appInsightsReportLog.trackEvent({ name: 'Page Change', properties: { userID: userID, email: this.context.pageContext.user.email, component: this.webpartName, "PageName": page.displayName, "Page GUID": page.name, "GroupID": this.properties.groupId, "ReportID": this.properties.reportId, "DashBoardID": this.properties.dashboardId, "ReportName": reportName } });
                        this.context.propertyPane.refresh();
                        embeddedreport.off("loaded");
                        embeddedreport.off("rendered");
                    });
                    // report.off removes all event handlers for a specific event
                    embeddedreport.off("dataSelected");
                    // report.on will add an event listener.
                    embeddedreport.on("dataSelected", (event: any) => {
                        if (this.context.pageContext.user.email == undefined || this.context.pageContext.user.email == null || this.context.pageContext.user.email == '') {
                            this._appInsightsReportLog.trackEvent({ name: 'Visual Visited', properties: { userID: userID, email: this.context.pageContext.user.displayName, component: this.webpartName, "PageName": event.detail.page.displayName, "Page GUID": event.detail.page.name, "GroupID": this.properties.groupId, "ReportID": this.properties.reportId, "DashBoardID": this.properties.dashboardId, "ReportName": reportName, "Visual": event.detail.visual.title } });
                        }
                        else this._appInsightsReportLog.trackEvent({ name: 'Visual Visited', properties: { userID: userID, email: this.context.pageContext.user.email, component: this.webpartName, "PageName": event.detail.page.displayName, "Page GUID": event.detail.page.name, "GroupID": this.properties.groupId, "ReportID": this.properties.reportId, "DashBoardID": this.properties.dashboardId, "ReportName": reportName, "Visual": event.detail.visual.title } });
                    });
                });

                embeddedreport.on("error", (event: any) => {
                    if (event.detail.message === "Missing_References" || event.detail.message.toString().startsWith("VisualWarningSeeDetails_")) {
                        console.warn("PBI: WARNING: [" + event.detail.message + "] [" + event.detail.detailedMessage + "]");
                    }
                    else if (event.detail.message === "mobileLayoutError") {
                        console.warn("PBI: WARNING: [" + event.detail.message + "] [" + event.detail.detailedMessage + "]");
                    }
                    else {
                        console.error("PBI: [error] [" + event.detail.message + "] [" + event.detail.detailedMessage + "]");
                        // console.error("PBI: [error] " + Object.getOwnPropertyNames(event.detail));
                        // [error] message,detailedMessage
                        let lc = document.getElementById(this.loadingId + this.instanceId);
                        lc.style.display = "none";
                        embeddedreport.off("error");
                        //this.createErrorVisual(event);
                    }
                });
                return embeddedreport;
            }
            else {
                console.error("PBI: REPORT RENDER ERROR: TokenProvider is null or undefined");
                let lc = document.getElementById(this.loadingId + this.instanceId);
                lc.style.display = "none";
                this.createErrorVisual("TOKEN");
            }
        }
        catch (error) {
            console.error("PBI: REPORT RENDER ERROR: ", error);
            let lc = document.getElementById(this.loadingId + this.instanceId);
            lc.style.display = "none";
            this.createErrorVisual(error);
            this._appInsightsErrorLog.trackException({ exception: new Error(error), severityLevel: SeverityLevel.Error, properties: { email: this.context.pageContext.user.email, component: this.webpartName, method: "REPORT RENDER", error, "GroupID": this.properties.groupId, "ReportID": this.properties.reportId, "DashBoardID": this.properties.dashboardId } });
        }
    }
    private async getUserDetails(): Promise<any> {
        return this.GetGraphClient()
            .then(graphClient => {
                return graphClient.api('https://graph.microsoft.com/v1.0/me').get()
                    .then(response => {
                        return response.id;
                    });
            });


    }
    private setBtnContainer(embeddedreport: pbi.Embed): HTMLElement {
        let buttonContainer = document.createElement("div");
        buttonContainer.setAttribute("class", "ButtonContainer");
        buttonContainer.style.alignContent = 'baseline';
        buttonContainer.style.display = 'grid';

        let fullScreenBtn;
        let resetFilterBtn;
        let detailsBtn;

        if (this.properties.enableFullScreen) {
            fullScreenBtn = document.createElement("button");
            fullScreenBtn.setAttribute("id", "fullScreenPowerBiBtn");
            fullScreenBtn.setAttribute("title", "Full screen");
            fullScreenBtn.onclick = () => {
                embeddedreport.fullscreen();
            };

            let fullScreenIcon = document.createElement("i");
            fullScreenIcon.setAttribute("class", "ms-Icon ms-Icon--FullScreenReportMode");
            fullScreenBtn.append(fullScreenIcon);
            buttonContainer.appendChild(fullScreenBtn);

            let styleOnHover = document.createElement("style");
            styleOnHover.appendChild(document.createTextNode("button#fullScreenPowerBiBtn{background:none;border:none;margin: 0 auto auto auto;cursor: pointer;padding: 0px 2px 0 2px;}@font-face{font-family:FabricMDL2Icons;src:url('data:font/truetype;charset=utf-8;base64, d09GRgABAAAAAAhcAA4AAAAAEAgABEzNAAAAAAAAAAAAAAAAAAAAAAAAAABPUy8yAAABRAAAAEYAAABgMYZtD2NtYXAAAAGMAAAAMgAAAUIADejmY3Z0IAAAAcAAAAAgAAAAKgnZCa9mcGdtAAAB4AAAAPAAAAFZ/J7mjmdhc3AAAALQAAAADAAAAAwACAAbZ2x5ZgAAAtwAAABoAAAAaKEttEFoZWFkAAADRAAAADUAAAA2A8/6jGhoZWEAAAN8AAAAGwAAACQQAQiDaG10eAAAA5gAAAAIAAAACA0qASZsb2NhAAADoAAAAAYAAAAGADQAFm1heHAAAAOoAAAAHAAAACAAGQFobmFtZQAAA8QAAAP3AAAJ+o+L8lJwb3N0AAAHvAAAABQAAAAg/1EAeXByZXAAAAfQAAAAiQAAANN4vfIOeJxjYGGbyjiBgZWBgXUWqzEDA6M0hGa+yJDGJMTBysrFyMQIBgxAIMCAAL7BCgoMDs+BkAPMh5AMYHUsEJ4CAwMA2R0ILgAAeJxjYGBgZoBgGQZGBhCwAfIYwXwWBgUgzQKEQP5zh///IaTEQahKBkY2hhEPAHs0B9gAAHicY9BiCGUoYGhgWMXIwNjA7MB4gMEBiwgQAACqHAeVeJxdj79Ow0AMxnMktIQnQDohnXUqQ5WInemGSyTUJSUM56WA1Eqk74CUhcUDz+JuGfNiCMwR/i62v8/6fL9zp/nJfHacpUcqKVacN+Gg1AsO6u2Z/fkhT+82ZWFM1XlW92XBagmia04X9U2waMjQ9ZZMbR4ftpwtYpfFjvDScNKGTuptAHaov8cd4lU8ksUjhBLfT/F9jEv6tSxWhtOLJqwD916z86gBTMVjE3j0GhB/yKQ/dWcT42w5ZdvATnOCRJ/KAvdEmoT7S49/9aCS/4b7bci/q0H1Tdz0FvSHYcGCsKGXZ9tQCRpg+Q6E/GTGAAEAAgAIAAr//wAPAAIApgAABIQFdgADAAcAADcRIRElIREhpgPe/LYCtv1KAAV2+oqUBE4AAAAAAQCAAIAHgAeAAA0AAAERIxEBIRUhETMRASE1B4CA+lsBpf2AgAWl/lsHgP2AAaX6W4ACgP5bBaWAAAB4nGNgZGBgYPE5+7//8p94fpuvDNwcDCCw/+/BBhB9Z8P8gwxAFnsDO4jPycAEEgUAtVINsAAAAHicY2BkYOBgAAEg2cDQwN7AwMiACpgAIjYBnAAFKgCmCAAAgAAAABYANAAAeJxjYGRgYGBi4ANiEGAEk1wgzBgJYgIABIkAg3ictVRPaxw3FH/r3cQuaUwpFHLUoRTHLLOOHQhNTiZpTvHFCYZcCtoZ7YzI7EhImgxTcsgxh36MXgL9FKWFHnvuJ+i5px773pNmdx1vg1voDqP56en9/b2nBYA7o69gBPF3gm/EI/gcdxHvwC58k/AY5c8SniD+NuEb8CnYhG/CZ/Am4V34Gr5PeA++gF8SvgWH8HvCt0c/jyYJ78Phzq8YZTT5BHfFzp8Jj+DL8UXCO7A//i7hMcrfJTxB/GPCN+DO+LeEb4IY/5HwLrjJXsJ7cDgZ/NyCF5MfEr49fjf5K+F9eLH39qf34vjo3gNxpnNnvFkE8dg4a5wM2jSZOK1rca7LKnhxrrxyr1WRPZVzp3Nx9uTZsTj1XgV/rsq2lu7qwVXJhXIePYv72clRPKXDePZclUYJ7YUUwclCLaV7JcxChEpt5Fc601oS52ZpZaOVz7YmX4VgH85mXddly+E8Q5tZ6K0pnbRVP1uYJvjZ2ty31tZaFYIOMvHStGIpe9F6hUlgYiQWwYjcKRnUVBTa21r2UyGbQlin8TRHFYVf6YVVbqlDQHfznouoda4a8oUHXhg3gAVFmF4t1TpTtHmYCmIebadkMwTQjegqnVcbmXUYVDd53RbYplX2pql7caDvCrWcYy5rdfTwsWxZvdBNKZzyATtFrK4DkPnK1yNm4EBjlKCW1AKnMWphuqY2srjMnoxUKUflGAyFaxtsG0ShqEzSqVRtLzOKw9j0SZ0agg6Rn0rPNeacXb/b8B4EHMMR3IMHiM5AQw4ODHh8FxBQ9hiRwztPq0SJRtRAhienUOMj4BxlJVR45nmn8KtQ+zWuBWo+Rbs57sk3xXiC/yzHbO9Zk+zIqoQW/UnUvI7FdXQuOA+fchZwH7M5wWo3bQfLTbvnnI3BVaAOVSXxDcxAgdIlZ/kKZcQSnVSsu42/kvctMjho5/hd4l5iTprZyv4F88RzQOlDmOHT8ZOhvw/tsxRnhrhnLyX7seihR+mCvVG1s63RPedssSOa+yhWFtT7l1yTYCZ6/LbMXWQiMjZok8xw1Q41qA4FU9wXrGe54z1LiA+KY7kz0TZPXlTaS/Ztua9Uc+AzsppzHkMnaq6IrIa8ooXnLrgrksWqhum1ump5X6BNjvsp8xVnPsadruJ8WIHmSeyYpxzX7Zx1qVLSzrGalueu2Mo92dSMDlD/Ln5pQueJl23eYw7/ldu194I9lShzPMch3alhVrdVMES/mtejjRmgSmItgeMNt4D8x1oLlHRcueFb+bHZk5emSnFfTFpjVRG3fLNatqRsh24Ofkiz5pv8zzMa/xmb1Jm19+GG6MQyzQ/lO2emY2//h7v9Nw9IOIgAeJxjYGYAg/9+DOUMmIAJACksAcp4nNvAoM2wiZGTSZtxExeI3M7Vmhtqq8rAob2dOzXYQU8GxOKJ8LDQkASxeJ3NteWFQSw+HRUZER4Qi19OQpiPA8QS4OPhZGcBsQTBAMQS2jChIMAAyGLYzgg3mgluNDPcaBa40axwo9nkJKFGs8ON5oAbzQk3epMwI7v2BgYF19pMCRcAxAEoGgAAAA==') format('truetype')}button#fullScreenPowerBiBtn .ms-Icon--FullScreenReportMode:before{content:'\\E740'}button#fullScreenPowerBiBtn .ms-Icon--FullScreenReportMode{-moz-osx-font-smoothing:grayscale;-webkit-font-smoothing:antialiased;display:inline-block;font-family:FabricMDL2Icons;font-style:normal;font-weight:400;}"));
            document.querySelector("head").appendChild(styleOnHover);
        }

        if (this.properties.enableResetFilter) {
            resetFilterBtn = document.createElement("button");
            resetFilterBtn.setAttribute("id", "resetFilterPowerBiBtn");
            resetFilterBtn.setAttribute("title", "Reset all filters");
            resetFilterBtn.onclick = () => {
                this.render(this.properties.reportPage);
            };
            buttonContainer.appendChild(resetFilterBtn);

            let resetFilterIcon = document.createElement("i");
            resetFilterIcon.setAttribute("class", "ms-Icon ms-Icon--ClearFilter");
            resetFilterBtn.append(resetFilterIcon);

            let styleOnHover = document.createElement("style");
            styleOnHover.appendChild(document.createTextNode("button#resetFilterPowerBiBtn{background:none;border:none;margin: 0 auto auto auto;cursor: pointer;padding: 0px 2px 0 2px;}@font-face{font-family:FabricMDL2Icons;src:url('data:font/truetype;charset=utf-8;base64, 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') format('truetype')}button#resetFilterPowerBiBtn .ms-Icon--FullScreenReportMode:before{content:'\\EF8F'}button#resetFilterPowerBiBtn .ms-Icon--FullScreenReportMode{-moz-osx-font-smoothing:grayscale;-webkit-font-smoothing:antialiased;display:inline-block;font-family:FabricMDL2Icons;font-style:normal;font-weight:400;}"));
            document.querySelector("head").appendChild(styleOnHover);
        }
        if (this.properties.showDetails) {
            let embeddedID;

            if (this.properties.reportId) embeddedID = "Report ID : " + this.properties.reportId
            else if (this.properties.sharedReportId) embeddedID = "Report ID : " + this.properties.sharedReportId
            else if (this.properties.dashboardId) embeddedID = "Dashboard ID : " + this.properties.dashboardId
            else if (this.properties.tileId) embeddedID = "Tile ID : " + this.properties.tileId
            else embeddedID = "ID : -"

            detailsBtn = document.createElement("button");
            detailsBtn.setAttribute("id", "detailsPowerBiBtn");
            detailsBtn.setAttribute("title", "Embedded Workspace ID : " + this.properties.groupId + "\nEmbedded " + embeddedID);
            buttonContainer.appendChild(detailsBtn);

            let detailsBtnImag = document.createElement("img");
            detailsBtnImag.setAttribute("src", this.context.pageContext.web.absoluteUrl + "/SiteAssets/Icons/PowerBI%20Logo.png");
            detailsBtnImag.setAttribute("height", '16px');
            detailsBtn.append(detailsBtnImag);

            let styleOnHover = document.createElement("style");
            styleOnHover.appendChild(document.createTextNode("button#detailsPowerBiBtn{background:none;border:none;margin: 0 auto auto auto;cursor: pointer;padding: 0px 2px 0 2px;}@font-face{font-family:FabricMDL2Icons;src:url('data:font/truetype;charset=utf-8;base64, d09GRgABAAAAAAhcAA4AAAAAEAgABEzNAAAAAAAAAAAAAAAAAAAAAAAAAABPUy8yAAABRAAAAEYAAABgMYZtD2NtYXAAAAGMAAAAMgAAAUIADejmY3Z0IAAAAcAAAAAgAAAAKgnZCa9mcGdtAAAB4AAAAPAAAAFZ/J7mjmdhc3AAAALQAAAADAAAAAwACAAbZ2x5ZgAAAtwAAABoAAAAaKEttEFoZWFkAAADRAAAADUAAAA2A8/6jGhoZWEAAAN8AAAAGwAAACQQAQiDaG10eAAAA5gAAAAIAAAACA0qASZsb2NhAAADoAAAAAYAAAAGADQAFm1heHAAAAOoAAAAHAAAACAAGQFobmFtZQAAA8QAAAP3AAAJ+o+L8lJwb3N0AAAHvAAAABQAAAAg/1EAeXByZXAAAAfQAAAAiQAAANN4vfIOeJxjYGGbyjiBgZWBgXUWqzEDA6M0hGa+yJDGJMTBysrFyMQIBgxAIMCAAL7BCgoMDs+BkAPMh5AMYHUsEJ4CAwMA2R0ILgAAeJxjYGBgZoBgGQZGBhCwAfIYwXwWBgUgzQKEQP5zh///IaTEQahKBkY2hhEPAHs0B9gAAHicY9BiCGUoYGhgWMXIwNjA7MB4gMEBiwgQAACqHAeVeJxdj79Ow0AMxnMktIQnQDohnXUqQ5WInemGSyTUJSUM56WA1Eqk74CUhcUDz+JuGfNiCMwR/i62v8/6fL9zp/nJfHacpUcqKVacN+Gg1AsO6u2Z/fkhT+82ZWFM1XlW92XBagmia04X9U2waMjQ9ZZMbR4ftpwtYpfFjvDScNKGTuptAHaov8cd4lU8ksUjhBLfT/F9jEv6tSxWhtOLJqwD916z86gBTMVjE3j0GhB/yKQ/dWcT42w5ZdvATnOCRJ/KAvdEmoT7S49/9aCS/4b7bci/q0H1Tdz0FvSHYcGCsKGXZ9tQCRpg+Q6E/GTGAAEAAgAIAAr//wAPAAIApgAABIQFdgADAAcAADcRIRElIREhpgPe/LYCtv1KAAV2+oqUBE4AAAAAAQCAAIAHgAeAAA0AAAERIxEBIRUhETMRASE1B4CA+lsBpf2AgAWl/lsHgP2AAaX6W4ACgP5bBaWAAAB4nGNgZGBgYPE5+7//8p94fpuvDNwcDCCw/+/BBhB9Z8P8gwxAFnsDO4jPycAEEgUAtVINsAAAAHicY2BkYOBgAAEg2cDQwN7AwMiACpgAIjYBnAAFKgCmCAAAgAAAABYANAAAeJxjYGRgYGBi4ANiEGAEk1wgzBgJYgIABIkAg3ictVRPaxw3FH/r3cQuaUwpFHLUoRTHLLOOHQhNTiZpTvHFCYZcCtoZ7YzI7EhImgxTcsgxh36MXgL9FKWFHnvuJ+i5px773pNmdx1vg1voDqP56en9/b2nBYA7o69gBPF3gm/EI/gcdxHvwC58k/AY5c8SniD+NuEb8CnYhG/CZ/Am4V34Gr5PeA++gF8SvgWH8HvCt0c/jyYJ78Phzq8YZTT5BHfFzp8Jj+DL8UXCO7A//i7hMcrfJTxB/GPCN+DO+LeEb4IY/5HwLrjJXsJ7cDgZ/NyCF5MfEr49fjf5K+F9eLH39qf34vjo3gNxpnNnvFkE8dg4a5wM2jSZOK1rca7LKnhxrrxyr1WRPZVzp3Nx9uTZsTj1XgV/rsq2lu7qwVXJhXIePYv72clRPKXDePZclUYJ7YUUwclCLaV7JcxChEpt5Fc601oS52ZpZaOVz7YmX4VgH85mXddly+E8Q5tZ6K0pnbRVP1uYJvjZ2ty31tZaFYIOMvHStGIpe9F6hUlgYiQWwYjcKRnUVBTa21r2UyGbQlin8TRHFYVf6YVVbqlDQHfznouoda4a8oUHXhg3gAVFmF4t1TpTtHmYCmIebadkMwTQjegqnVcbmXUYVDd53RbYplX2pql7caDvCrWcYy5rdfTwsWxZvdBNKZzyATtFrK4DkPnK1yNm4EBjlKCW1AKnMWphuqY2srjMnoxUKUflGAyFaxtsG0ShqEzSqVRtLzOKw9j0SZ0agg6Rn0rPNeacXb/b8B4EHMMR3IMHiM5AQw4ODHh8FxBQ9hiRwztPq0SJRtRAhienUOMj4BxlJVR45nmn8KtQ+zWuBWo+Rbs57sk3xXiC/yzHbO9Zk+zIqoQW/UnUvI7FdXQuOA+fchZwH7M5wWo3bQfLTbvnnI3BVaAOVSXxDcxAgdIlZ/kKZcQSnVSsu42/kvctMjho5/hd4l5iTprZyv4F88RzQOlDmOHT8ZOhvw/tsxRnhrhnLyX7seihR+mCvVG1s63RPedssSOa+yhWFtT7l1yTYCZ6/LbMXWQiMjZok8xw1Q41qA4FU9wXrGe54z1LiA+KY7kz0TZPXlTaS/Ztua9Uc+AzsppzHkMnaq6IrIa8ooXnLrgrksWqhum1ump5X6BNjvsp8xVnPsadruJ8WIHmSeyYpxzX7Zx1qVLSzrGalueu2Mo92dSMDlD/Ln5pQueJl23eYw7/ldu194I9lShzPMch3alhVrdVMES/mtejjRmgSmItgeMNt4D8x1oLlHRcueFb+bHZk5emSnFfTFpjVRG3fLNatqRsh24Ofkiz5pv8zzMa/xmb1Jm19+GG6MQyzQ/lO2emY2//h7v9Nw9IOIgAeJxjYGYAg/9+DOUMmIAJACksAcp4nNvAoM2wiZGTSZtxExeI3M7Vmhtqq8rAob2dOzXYQU8GxOKJ8LDQkASxeJ3NteWFQSw+HRUZER4Qi19OQpiPA8QS4OPhZGcBsQTBAMQS2jChIMAAyGLYzgg3mgluNDPcaBa40axwo9nkJKFGs8ON5oAbzQk3epMwI7v2BgYF19pMCRcAxAEoGgAAAA==') format('truetype')}button#detailsPowerBiBtn .ms-Icon--FullScreenReportMode:before{content:'\\E740'}button#detailsPowerBiBtn .ms-Icon--FullScreenReportMode{-moz-osx-font-smoothing:grayscale;-webkit-font-smoothing:antialiased;display:inline-block;font-family:FabricMDL2Icons;font-style:normal;font-weight:400;font-size:16px;}"));
            document.querySelector("head").appendChild(styleOnHover);
        }
        return buttonContainer;
    }

    private initializePropertyPaneSettings(): void {
        isLandscape = true;
        if (BrowserUtilities.IsMobile() === true) {
            isLandscape = (initmql !== null && initmql !== undefined && initmql.matches === true);
            if (BrowserUtilities.IsApple() !== true || (BrowserUtilities.GetIOSVersion() !== null && BrowserUtilities.GetIOSVersion()[0] >= 14)) {
                initmql.addEventListener('change', (mql) => {
                    isLandscape = (mql !== null && mql !== undefined && mql.matches === true);
                    this.render();
                });
            }
            else {
                // iOS < 14
                window.addEventListener("orientationchange", () => {
                    setTimeout(() => {
                        isLandscape = BrowserUtilities.IsWidthLargerThanHeight();
                        this.render();
                    }, 500);
                });
            }
        }

        enableFixedHeightField = this.properties.aspectRatio === "3" || this.properties.aspectRatio === "4";
        enableFixedWidthField = this.properties.aspectRatio === "4";
        enableFixedBackgroundColor = this.properties.aspectRatio === "4";
    }

    private shouldHideWebPart(): boolean {
        //Never hide webpart if we are in edit mode
        if (this.displayMode == DisplayMode.Edit) {
            return false;
        }

        //Hide the webpart if properties are not configured and we are not in edit mode
        if (this.displayMode == DisplayMode.Read && !this.validateWebPartProperties()) {
            return true;
        }

        //Hide webpart if it is configured to be hidden on mobile
        if (BrowserUtilities.IsMobile() && this.properties.hideOnMobile) {
            return true;
        }
    }

    private hideWebPart(): void {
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
        if ((this.properties.reportFitToScreen === true && !BrowserUtilities.IsMobile())) {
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
            if (BrowserUtilities.IsMobile() === true) {
                this.domElement.style.height = height + (this.properties.fixedHeightOnMobileUnit === true ? "vh" : "px");
            }
            else {
                this.domElement.style.height = height + "px";
                if (this.properties.aspectRatio === "4") {
                    this.domElement.style.width = this.properties.fixedWidthOnDesktop + "px";
                    this.domElement.parentElement.style.backgroundColor = this.properties.fixedBackgroundColor;
                }
            }
        }
    }

    private getSuiteBarAndHeaderHeight(): number {
        if (document.getElementById("SuiteNavPlaceholder") && document.getElementById("spSiteHeader")) {
            let suiteBarHeight = document.getElementById("SuiteNavPlaceholder").offsetHeight;
            let headerHeight = document.getElementById("spSiteHeader").offsetHeight;
            return suiteBarHeight + headerHeight;
        }
        else {
            return 0;
        }
    }

    private validateWebPartProperties(): boolean {
        if (
            ((Utilities.IsNullOrEmpty(this.properties.groupId) || Utilities.IsNullOrEmpty(this.properties.reportId)) && (this.properties.pbiVisual == pbiVisuals.Report))
            ||
            ((Utilities.IsNullOrEmpty(this.properties.groupId) || Utilities.IsNullOrEmpty(this.properties.dashboardId)) && (this.properties.pbiVisual == pbiVisuals.Dashboard))
            ||
            ((Utilities.IsNullOrEmpty(this.properties.sharedReportId)) && (this.properties.pbiVisual == pbiVisuals.SharedReport))
            ||
            ((Utilities.IsNullOrEmpty(this.properties.dashboardId) || Utilities.IsNullOrEmpty(this.properties.tileId)) && (this.properties.pbiVisual == pbiVisuals.Tile))
            ||
            ((Utilities.IsNullOrEmpty(this.properties.reportId) || Utilities.IsNullOrEmpty(this.properties.groupId)) && (this.properties.pbiVisual == pbiVisuals.ReportVisual))
        ) {
            console.warn("PBI: Please configure the PowerBI ReportID and WorkspaceID");
            return false;
        }
        return true;
    }

    private createPlaceholderVisual(): void {
        this.domElement.innerHTML = `<div class="${styles.athenapowerbiplaceholder}"><div class="${styles.athenapowerbiplaceholdertext}">Configure a Power BI report embedding here.</div></div>`;
    }

    private async getTokenProvider(): Promise<AadTokenProvider> {
        return this.context.aadTokenProviderFactory.getTokenProvider();
    }

    private async getReportFromPowerBI(accessToken: string): Promise<PowerBiReport> {
        //Use the shared service created to fetch the report metadata/manifest from PowerBI
        if (Utilities.IsNotNullOrEmpty(this.properties.sharedReportId)) {
            return await PowerBiService.GetSharedReport(this.context.serviceScope, this.properties.sharedReportId, azureAccessToken).catch((err) => { throw err; });
        } else {
            return await PowerBiService.GetReport(this.context.serviceScope, this.properties.groupId, this.properties.reportId, azureAccessToken,this.properties.useFabricURL,this.context.pageContext.user.isExternalGuestUser).catch((err) => { throw err; });
        }
    }

    private async getDashboardFromPowerBI(accessToken: string): Promise<PowerBiDashboard> {
        //Use the shared service created to fetch the report metadata/manifest from PowerBI
        if (Utilities.IsNotNullOrEmpty(this.properties.dashboardId)) {
            return await PowerBiService.GetDashboard(this.context.serviceScope, this.properties.groupId, this.properties.dashboardId, azureAccessToken).catch((err) => { throw err; });
        }
    }

    private async getTileFromPowerBI(accessToken: string): Promise<PowerBiDashboardTile> {
        //Use the shared service created to fetch the report metadata/manifest from PowerBI
        if (Utilities.IsNotNullOrEmpty(this.properties.dashboardId)) {
            return await PowerBiService.GetTile(this.context.serviceScope, this.properties.tileId, this.properties.dashboardId, azureAccessToken).catch((err) => { throw err; });
        }
    }

    private createErrorVisual(error?: any): void {
        // console.log("PBI: createErrorVisual()");
        if (this.properties.notAuthorizedMessageSwitch === true) {
            let errLinkText: string = `${Utilities.SimpleEncode(Utilities.IsNotNullOrEmpty(this.properties.notAuthorizedMessageLinkText) ? this.properties.notAuthorizedMessageLinkText : strings.NoAccessLinkTextDefault)}`;
            let errLink: string = `${encodeURI(Utilities.IsNotNullOrEmpty(this.properties.notAuthorizedMessageLink) ? this.properties.notAuthorizedMessageLink : strings.NoAccessLinkDefault)}`;
            let errMessageText: string = `${Utilities.SimpleEncode(Utilities.IsNotNullOrEmpty(this.properties.notAuthorizedMessage) ? this.properties.notAuthorizedMessage : strings.NoAccessMessage)}`;
            let errCodeText: string = (error !== undefined && error !== null && error.toString().indexOf("[401]") < 0) ? '<div class="' + styles.athenapowerbiplaceholdertexterror + '">' + strings.ErrorPreText + error + "</div>" : "";
            let serviceNowText: string = `${Utilities.SimpleEncode(Utilities.IsNotNullOrEmpty(this.properties.serviceNowMessageLinkText) ? this.properties.serviceNowMessageLinkText : "")}`;
            let serviceNowMessageLink: string = `${encodeURI(Utilities.IsNotNullOrEmpty(this.properties.serviceNowMessageLink) ? this.properties.serviceNowMessageLink : "")}`;
            if (serviceNowMessageLink != null)
                this.domElement.innerHTML = `<div class="${styles.athenapowerbiplaceholder}"><div class="${styles.athenapowerbiplaceholdertext}">${errMessageText}</div><div class="${styles.athenapowerbiplaceholdertextlink}"><a href="${errLink}" target="_blank">${errLinkText}</a></div>${errCodeText}<div class="${styles.athenapowerbiplaceholdertextlink}"><a href="${serviceNowMessageLink}" target="_blank">${serviceNowText}</a></div></div></div></div>`;
            else
                this.domElement.innerHTML = `<div class="${styles.athenapowerbiplaceholder}"><div class="${styles.athenapowerbiplaceholdertext}">${errMessageText}</div><div class="${styles.athenapowerbiplaceholdertextlink}"><a href="${errLink}" target="_blank">${errLinkText}</a></div>${errCodeText}</div>`;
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
            case "4":
                calculatedHeight = this.properties.fixedHeightOnDesktop;
                break;
        }

        // If it is a mobile device, then overrule the calculated height, and set it to the fixed mobile height
        // If the mobile height is not set, then keep it as desktop height, but add 10px, because something happens
        // when the report is small in calculated aspect ratio, so that it becomes too low and scroll bar appears. Therefore enlarge a bit.

        if (true === BrowserUtilities.IsMobile() && false === isLandscape) {
            if (this.properties.fixedHeightOnMobile !== undefined && this.properties.fixedHeightOnMobile !== null && this.properties.fixedHeightOnMobile > 0) {
                calculatedHeight = this.properties.fixedHeightOnMobile;
            } else {
                calculatedHeight = calculatedHeight + 10;
                this.properties.fixedHeightOnMobileUnit = false;
            }
        }

        return calculatedHeight;
    }

    // Embed the report
    private async embedReport(report: PowerBiReport): Promise<pbi.Report> {
        if (report === undefined || report === null) {
            console.log("PBI: Report not received");
            throw "Argument error: PowerBi Report not received";
        }

        const iFrameContainer = document.getElementById(this.containerId + this.instanceId);
        iFrameContainer.parentElement.style.margin = "auto";
        let calculatedHeight = this.calculateWebPartHeight();
        this.setWebPartHeight(calculatedHeight);
        let configuration: any = await this.createPowerBiConfiguration(report);

        const powerbi = new pbi.service.Service(pbi.factories.hpmFactory, pbi.factories.wpmpFactory, pbi.factories.routerFactory);
        powerbi.reset(iFrameContainer);
        return <pbi.Report>powerbi.bootstrap(iFrameContainer, configuration);
    }

    private async embedDashboard(dashboard: PowerBiDashboard): Promise<pbi.Report> {
        if (dashboard === undefined || dashboard === null) {
            console.log("PBI: Report not received");
            throw "Argument error: PowerBi Report not received";
        }

        const iFrameContainer = document.getElementById(this.containerId + this.instanceId);
        iFrameContainer.parentElement.style.margin = "auto";

        let calculatedHeight = this.calculateWebPartHeight();
        this.setWebPartHeight(calculatedHeight);

        if (BrowserUtilities.IsMobile()) {
            this.domElement.style.width = this.domElement.offsetWidth + "px";
        }
        else {
            if (this.properties.dashboardWidth != undefined && this.properties.dashboardWidth != null) {
                this.domElement.style.width = this.properties.dashboardWidth + "px";
            }
        }

        if (BrowserUtilities.IsMobile() && this.properties.fixedHeightOnMobile !== undefined && this.properties.fixedHeightOnMobile !== null && this.properties.fixedHeightOnMobile > 0) {
            this.domElement.style.height = this.properties.fixedHeightOnMobile + "px";
        }
        else {
            if (this.properties.dashboardHeight != undefined && this.properties.dashboardHeight != null) {
                this.domElement.style.height = this.properties.dashboardHeight + "px";
            }
        }

        let configuration: any = await this.createPowerBiDashboardConfiguration(dashboard);

        const powerbi = new pbi.service.Service(pbi.factories.hpmFactory, pbi.factories.wpmpFactory, pbi.factories.routerFactory);
        powerbi.reset(iFrameContainer);
        return <pbi.Report>powerbi.bootstrap(iFrameContainer, configuration);
    }

    private async embedTile(tile: PowerBiDashboardTile): Promise<pbi.Report> {
        if (tile === undefined || tile === null) {
            console.log("PBI: Report not received");
            throw "Argument error: PowerBi Report not received";
        }

        const iFrameContainer = document.getElementById(this.containerId + this.instanceId);
        iFrameContainer.parentElement.style.margin = "auto";

        if (BrowserUtilities.IsMobile()) {
            this.domElement.style.width = this.domElement.offsetWidth + "px";
        }
        else {
            this.domElement.style.width = this.properties.tileWidth + "px";
        }
        if (BrowserUtilities.IsMobile() && this.properties.fixedHeightOnMobile !== undefined && this.properties.fixedHeightOnMobile !== null && this.properties.fixedHeightOnMobile > 0) {
            this.domElement.style.height = this.properties.fixedHeightOnMobile + "px";
        }
        else {
            this.domElement.style.height = this.properties.tileHeight + "px";
        }

        let configuration: any = await this.createPowerBiTileConfiguration(tile);
        const powerbi = new pbi.service.Service(pbi.factories.hpmFactory, pbi.factories.wpmpFactory, pbi.factories.routerFactory);
        powerbi.reset(iFrameContainer);
        return <pbi.Report>powerbi.bootstrap(iFrameContainer, configuration);
    }

    private async embedVisual(reportVisual: PowerBiReportVisual, report: PowerBiReport): Promise<pbi.Report> {
        if (reportVisual === undefined || reportVisual === null) {
            console.log("PBI: Report not received");
            throw "Argument error: PowerBi Report not received";
        }

        const iFrameContainer = document.getElementById(this.containerId + this.instanceId);
        iFrameContainer.parentElement.style.margin = "auto";

        if (this.properties.visualHeight !== undefined && this.properties.visualHeight !== null && this.properties.visualHeight > 0) {

            this.domElement.style.width = this.properties.visualWidth + "px";

            if (BrowserUtilities.IsMobile() && this.properties.fixedHeightOnMobile !== undefined && this.properties.fixedHeightOnMobile !== null && this.properties.fixedHeightOnMobile > 0) {
                this.domElement.style.height = this.properties.fixedHeightOnMobile + "px";
            }
            else {
                this.domElement.style.height = this.properties.visualHeight + "px";
            }
        }
        else {
            let calculatedHeight = this.calculateWebPartHeight();
            this.setWebPartHeight(calculatedHeight);
        }
        let configuration;

        if (this.properties.reportVisualName === undefined) {
            configuration = await this.createPowerBiConfiguration(report);
        }
        else {
            configuration = await this.createPowerBiVisualConfiguration(reportVisual);
        }

        const powerbi = new pbi.service.Service(pbi.factories.hpmFactory, pbi.factories.wpmpFactory, pbi.factories.routerFactory);
        powerbi.reset(iFrameContainer);
        return <pbi.Report>powerbi.bootstrap(iFrameContainer, configuration);
    }

    //Documentation of this configuration: https://github.com/Microsoft/PowerBI-JavaScript/wiki/Embed-Configuration-Details#settings
    //Embed for mobile: https://github.com/microsoft/PowerBI-JavaScript/wiki/Embed-For-Mobile
    //New documentation:https://docs.microsoft.com/en-us/javascript/api/overview/powerbi/configure-report-settings
    private async createPowerBiConfiguration(report: PowerBiReport) {
        let configuration: any = {
            type: "report",
            id: report.id,
            embedUrl: report.embedUrl,              //Embed url received from the PowerBI Report configuration received
            accessToken: azureAccessToken,          //Access token received from TokenProvider
            tokenType: models.TokenType.Aad,        //Aad selected because embeding for Organization is chosed over Application embedding
            permissions: models.Permissions.Read,   //Users can only read the report
            viewMode: models.ViewMode.View,         //Show in readonly mode
            layoutType: models.LayoutType.Master,   //Set layout type not to mobile
            pageName: Utilities.IsNullOrEmpty(report.pageName) ? undefined : report.pageName,
            settings: {
                personalBookmarksEnabled: true,
                panes: {
                    pageNavigation: {
                        visible: this.properties.showPageNavigationDesktop,
                        position: models.PageNavigationPosition.Left,
                    },
                    filters: {
                        visible: this.properties.showFilterPaneDesktop,
                        expanded: false,
                    },
                    bookmarks: {
                        visible: this.properties.showBookmarksPane,
                    }
                },
                background: this.properties.showtransparentBackgroundOnDesktop ? models.BackgroundType.Transparent : models.BackgroundType.Default,
            },
        };

        // If we are on a mobile device, then handle all properties for mobile, (if ipad is in landscape, we use desktop view)
        if (true === BrowserUtilities.IsMobile() && false === isLandscape) {
            configuration.settings.layoutType = models.LayoutType.MobilePortrait;
            configuration.settings.panes.filters.visible = this.properties.showFilterPaneMobile;
            configuration.settings.background = this.properties.showtransparentBackgroundOnMobile ? models.BackgroundType.Transparent : models.BackgroundType.Default;
            configuration.settings.panes.bookmarks.visible = false;
        }
        if (true === BrowserUtilities.IsMobile() && isLandscape === true) {
            configuration.settings.panes.bookmarks.visible = false;
        }

        return configuration;
    }

    //Documentation of this configuration: https://github.com/Microsoft/PowerBI-JavaScript/wiki/Embed-Configuration-Details#settings
    //Embed for mobile: https://github.com/microsoft/PowerBI-JavaScript/wiki/Embed-For-Mobile
    //New documentation:https://docs.microsoft.com/en-us/javascript/api/overview/powerbi/configure-report-settings
    private async createPowerBiDashboardConfiguration(dashboard: PowerBiDashboard) {
        let configuration: any;
        if (true === BrowserUtilities.IsMobile() && false === isLandscape) {
            configuration = {
                type: 'dashboard',
                tokenType: models.TokenType.Aad,
                accessToken: azureAccessToken,
                embedUrl: dashboard.embedUrl,
                id: dashboard.id,
                pageView: 'oneColumn',
            };
        } else {
            configuration = {
                type: 'dashboard',
                tokenType: models.TokenType.Aad,
                accessToken: azureAccessToken,
                embedUrl: dashboard.embedUrl,
                id: dashboard.id,
                pageView: 'fitToWidth',
            };
        }

        return configuration;
    }

    //Documentation of this configuration: https://github.com/Microsoft/PowerBI-JavaScript/wiki/Embed-Configuration-Details#settings
    //Embed for mobile: https://github.com/microsoft/PowerBI-JavaScript/wiki/Embed-For-Mobile
    //New documentation:https://docs.microsoft.com/en-us/javascript/api/overview/powerbi/configure-report-settings
    private async createPowerBiTileConfiguration(tile: PowerBiDashboardTile) {
        let configuration: any = {
            accessToken: azureAccessToken,
            dashboardId: tile.dashboardId,
            embedUrl: tile.embedUrl,
            id: tile.id,
            tokenType: models.TokenType.Aad,
            type: 'tile'
        };

        return configuration;
    }

    private async createPowerBiVisualConfiguration(reportVisual: PowerBiReportVisual) {
        var configuration: any = {
            type: 'visual',
            tokenType: models.TokenType.Aad,
            accessToken: azureAccessToken,
            embedUrl: reportVisual.embedUrl,
            id: reportVisual.reportId,
            pageName: reportVisual.pageName,
            visualName: reportVisual.visualName
        };
        return configuration;
    }

    protected reportsByGroupIdList = [];
    protected dashboardsByGroupIdList = [];
    protected tilesByDashboardIdList = [];
    protected pagesByReportIdList = [];
    protected visualsByReportPageList = [];

    protected async onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any) {
        if (propertyPath == "groupId" && (this.properties.pbiVisual === pbiVisuals.Report || this.properties.pbiVisual === pbiVisuals.ReportVisual)) {
            await this.createReportsByGroupIdList();
            this.context.propertyPane.refresh();
        }
        else if (propertyPath == "pbiVisual" && this.properties.groupId != "" && this.properties.groupId != undefined) {
            console.log("property path visual");
            switch (newValue) {
                case "1":
                    await this.createReportsByGroupIdList();
                    this.context.propertyPane.refresh();
                    break;
                case "2":
                    await this.createDashboardsByGroupIdList();
                    this.context.propertyPane.refresh();
                    break;
                default:
                    break;
            }
        }
        else if (propertyPath == "reportsByGroupId" && (this.properties.pbiVisual === pbiVisuals.Report || this.properties.pbiVisual === pbiVisuals.ReportVisual)) {
            this.properties.reportId = newValue;
            this.properties.searchValue = "";
            if (this.properties.pbiVisual === pbiVisuals.ReportVisual) {
                await this.createPagesByReportIdList();
                let pagesByReportIdList = await this.getPagesByReportId();
                let res = pagesByReportIdList.filter((item) => { return item.order + 1 === 1; });
                this.properties.reportPage = res[0].Name;
                this.properties.reportVisualName = undefined;
                this.context.propertyPane.refresh();
            }
        }
        else if (propertyPath == "groupId" && (this.properties.pbiVisual === pbiVisuals.Dashboard || this.properties.pbiVisual === pbiVisuals.Tile)) {
            await this.createDashboardsByGroupIdList();
            this.context.propertyPane.refresh();
        }
        else if (propertyPath == "dashboardsByGroupId" && (this.properties.pbiVisual === pbiVisuals.Dashboard || this.properties.pbiVisual === pbiVisuals.Tile)) {
            this.properties.dashboardId = newValue;
            if (this.properties.pbiVisual === pbiVisuals.Tile) {
                this.properties.tileId = null;
                this.tilesByDashboardIdList = [];
                await this.createTilesByDashboardIdList();
                this.context.propertyPane.refresh();
            }
        }
        else if (propertyPath == "dashboardId" && this.properties.pbiVisual === pbiVisuals.Tile) {
            this.properties.tileId = null;
            await this.createTilesByDashboardIdList();
        }
        else if (propertyPath == "tilesByDashboardId" && this.properties.pbiVisual === pbiVisuals.Tile) {
            this.properties.tileId = newValue;
        }
        else if (propertyPath == "reportPagesByReportId" && this.properties.pbiVisual === pbiVisuals.ReportVisual) {
            let pagesByReportIdList = await this.getPagesByReportId();
            let res = pagesByReportIdList.filter((item) => { return item.order + 1 == newValue; });
            console.log("resulting page to display: " + res[0].Name);
            this.properties.reportPage = res[0].Name;
            this.properties.reportVisualName = undefined;
            this.context.propertyPane.refresh();
        }
        else if (propertyPath == "reportVisualByReportpage" && this.properties.pbiVisual === pbiVisuals.ReportVisual) {
            this.properties.reportVisualName = newValue;
        }
    }

    // @ts-ignore
    protected get dataVersion(): Version {
        return Version.parse("1.0");
    }

    private async getReportsByGroupId(): Promise<PowerBiReport[]> {
        if (Utilities.IsNotNullOrEmpty(this.properties.groupId)) {
            return await PowerBiService.GetReports(this.context.serviceScope, this.properties.groupId, azureAccessToken).catch((err) => { throw err; });
        }
    }
    private async getDashboardsByGroupId(): Promise<PowerBiDashboard[]> {
        if (Utilities.IsNotNullOrEmpty(this.properties.groupId)) {
            return await PowerBiService.GetDashboards(this.context.serviceScope, this.properties.groupId, azureAccessToken).catch((err) => { throw err; });
        }
    }
    private async getTilesByDashboardId(): Promise<PowerBiDashboardTile[]> {
        if (Utilities.IsNotNullOrEmpty(this.properties.dashboardId)) {
            return await PowerBiService.GetTiles(this.context.serviceScope, this.properties.dashboardId, azureAccessToken).catch((err) => { throw err; });
        }
    }

    private async getPagesByReportId(): Promise<PowerBiPage[]> {
        if (Utilities.IsNotNullOrEmpty(this.properties.reportId)) {
            return await PowerBiService.GetPages(this.context.serviceScope, this.properties.reportId, azureAccessToken).catch((err) => { throw err; });
        }
    }

    protected async createReportsByGroupIdList(): Promise<void> {
        let reportsByGroupIdOptionList = [];
        let reportsByGroupIdList = await this.getReportsByGroupId();
        reportsByGroupIdList.sort(this.GetSortOrder("name"));
        reportsByGroupIdList.forEach(report => {
            reportsByGroupIdOptionList.push({
                key: report.id,
                text: report.name
            });
        });
        this.reportsByGroupIdList = reportsByGroupIdOptionList;
    }
    protected async createDashboardsByGroupIdList(): Promise<void> {
        let dashboardsByGroupIdOptionList = [];
        let dashboardsByGroupIdList = await this.getDashboardsByGroupId();
        dashboardsByGroupIdList.sort(this.GetSortOrder("displayName"));
        dashboardsByGroupIdList.forEach(dashboard => {
            dashboardsByGroupIdOptionList.push({
                key: dashboard.id,
                text: dashboard.displayName
            });
        });
        this.dashboardsByGroupIdList = dashboardsByGroupIdOptionList;
    }
    protected async createTilesByDashboardIdList(): Promise<void> {
        let tilesByDashboardIdOptionList = [];
        let tilesByDashboardIdList = await this.getTilesByDashboardId();
        tilesByDashboardIdList.forEach((tile, index) => {
            tilesByDashboardIdOptionList.push({
                key: tile.id,
                text: tile.title === undefined || tile.title === "" ? "Tile " + (index + 1) : tile.title
            });
        });
        this.tilesByDashboardIdList = tilesByDashboardIdOptionList;
    }
    private GetSortOrder(prop) {
        return (a, b) => {
            if (a[prop] > b[prop]) {
                return 1;
            } else if (a[prop] < b[prop]) {
                return -1;
            }
            return 0;
        };
    }
    protected async createPagesByReportIdList(): Promise<void> {
        let pagesByReportIdOptionList = [];
        let pagesByReportIdList = await this.getPagesByReportId();
        pagesByReportIdList.forEach(page => {
            console.log("page: ", page);
            pagesByReportIdOptionList.sort(this.GetSortOrder("displayName"));
            pagesByReportIdOptionList.push({
                key: page.order + 1,
                text: page.displayName,
            });
        });
        this.pagesByReportIdList = pagesByReportIdOptionList;
    }

    protected async createVisualsByReportList(embeddedreport: pbi.Report) {
        this.visualsByReportPageList.length = 0;
        embeddedreport.getPages().then((pages) => {
            var firstPage = pages[0];
            firstPage.getVisuals().then((visuals) => (visuals.forEach(d => {
                if (d.title != undefined && d.title != "") {
                    this.visualsByReportPageList.push({
                        key: d.name,
                        text: d.title,
                    });
                }
            })));
        });

        this.visualsByReportPageList = this.visualsByReportPageList.filter(item => item.title != "" || undefined);
        this.context.propertyPane.refresh();
    }

    protected _onSearch() {
        console.log(this.properties.searchValue);
    }

    protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
        const conditionalGroupFields: IPropertyPaneGroup["groupFields"] = [
            PropertyPaneDropdown("pbiVisual", {
                label: strings.FieldLabelPBIVisualDropdown,
                options: [
                    { key: pbiVisuals.Report, text: "Report" },
                    { key: pbiVisuals.Dashboard, text: "Dashboard" },
                    { key: pbiVisuals.Tile, text: "Tile" },
                    { key: pbiVisuals.SharedReport, text: "SharedReport" },
                    { key: pbiVisuals.ReportVisual, text: "ReportVisual" },
                ],
                selectedKey: pbiVisuals.Report,
            }),
        ];

        if (this.properties.pbiVisual === undefined) {
            this.properties.pbiVisual = (this.properties.sharedReportId === undefined || this.properties.sharedReportId === null) ? pbiVisuals.Report : pbiVisuals.SharedReport;
        }

        if (this.properties.pbiVisual === pbiVisuals.Report) {
            conditionalGroupFields.push(
                PropertyPaneTextField("groupId", {
                    label: strings.FieldLabelGroupId,
                }),
                PropertyPaneDropdown("reportsByGroupId", {
                    label: strings.FieldLabelReportsByGroupId,
                    options: this.reportsByGroupIdList,
                    selectedKey: "1"
                }),
                PropertyPaneTextField("reportId", {
                    label: strings.FieldLabelReportId,
                    disabled: true
                })
            );
        }
        else if (this.properties.pbiVisual === pbiVisuals.Dashboard) {
            conditionalGroupFields.push(
                PropertyPaneTextField("groupId", {
                    label: strings.FieldLabelGroupId,
                }),
                PropertyPaneDropdown("dashboardsByGroupId", {
                    label: strings.FieldLabelDashboardsByGroupId,
                    options: this.dashboardsByGroupIdList,
                    selectedKey: "1"
                }),
                PropertyPaneTextField("dashboardId", {
                    label: strings.FieldLabelDashboardId,
                    disabled: true
                }),
                PropertyPaneTextField("dashboardHeight", {
                    label: strings.FieldLabelDashboardHeight,
                }),
                PropertyPaneTextField("dashboardWidth", {
                    label: strings.FieldLabelDashboardWidth,
                }),
            );
        }
        else if (this.properties.pbiVisual === pbiVisuals.Tile) {
            conditionalGroupFields.push(
                PropertyPaneTextField("groupId", {
                    label: strings.FieldLabelGroupId,
                }),
                PropertyPaneDropdown("dashboardsByGroupId", {
                    label: strings.FieldLabelDashboardsByGroupId,
                    options: this.dashboardsByGroupIdList,
                    selectedKey: "1"
                }),
                PropertyPaneTextField("dashboardId", {
                    label: strings.FieldLabelDashboardId,
                    disabled: true
                }),
                PropertyPaneDropdown("tilesByDashboardId", {
                    label: strings.FieldLabelTilesByDashboardId,
                    options: this.tilesByDashboardIdList,
                    selectedKey: "1"
                }),
                PropertyPaneTextField("tileId", {
                    label: strings.FieldLabelTileId,
                    disabled: true
                }),
                PropertyPaneTextField("tileHeight", {
                    label: strings.FieldLabelTileHeight,
                }),
                PropertyPaneTextField("tileWidth", {
                    label: strings.FieldLabelTileWidth,
                }),
            );
        }
        else if (this.properties.pbiVisual === pbiVisuals.SharedReport) {
            conditionalGroupFields.push(
                PropertyPaneTextField("sharedReportId", {
                    label: strings.FieldLabelReportId,
                }),
            );
        }
        else if (this.properties.pbiVisual === pbiVisuals.ReportVisual) {
            conditionalGroupFields.push(
                PropertyPaneTextField("groupId", {
                    label: strings.FieldLabelGroupId,
                }),
                PropertyPaneDropdown("reportsByGroupId", {
                    label: strings.FieldLabelReportsByGroupId,
                    options: this.reportsByGroupIdList,
                    selectedKey: "1"
                }),
                PropertyPaneTextField("reportId", {
                    label: strings.FieldLabelReportId,
                    disabled: true
                }),
                /*
                PropertyPaneDropdown("reportPagesByReportId", {
                    label: strings.FieldLabelReportPage,
                    options: this.pagesByReportIdList,
                    selectedKey: "1"
                }),
                */
                PropertyPaneTextField("reportPage", {
                    label: strings.FieldLabelReportPage,
                    disabled: true
                }),
                PropertyPaneDropdown("reportVisualByReportpage", {
                    label: strings.FieldLabelReportVisualName,
                    options: (this.properties.searchValue != "" && this.properties.searchValue != undefined) ? this.visualsByReportPageList.filter(item => item.text.toLowerCase().includes(this.properties.searchValue)) : this.visualsByReportPageList,
                    selectedKey: "1"
                }),
                PropertyFieldSearch("searchValue", {
                    key: "search",
                    placeholder: 'filter visuals',
                    value: this.properties.searchValue,
                    onSearch: this._onSearch,
                    styles: { root: { margin: 10 } }
                }),
                PropertyPaneTextField("reportVisualName", {
                    label: strings.FieldLabelReportVisualName,
                    disabled: true
                }),
                PropertyPaneTextField("visualHeight", {
                    label: strings.FieldLabelVisualHeight,
                }),
                PropertyPaneTextField("visualWidth", {
                    label: strings.FieldLabelVisualWidth,
                }),
            );
        }

        return {
            pages: [
                {
                    header: {
                        description: strings.PropertyPaneDescription,
                    },
                    groups: [
                        {
                            groupFields: conditionalGroupFields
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
                                        { key: "4", text: "Fixed height and width" }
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
                                    disabled: !enableFixedHeightField
                                }),
                                PropertyPaneTextField("fixedWidthOnDesktop", {
                                    label: strings.FieldLabelReportFixedWidth,
                                    disabled: !enableFixedWidthField
                                }),
                                PropertyPaneTextField("fixedBackgroundColor", {
                                    label: strings.FieldLabelReportFixedBackgroundColor,
                                    disabled: !enableFixedBackgroundColor
                                }),
                                PropertyPaneTextField("fixedHeightOnMobile", {
                                    label: strings.FieldLabelReportHeightOnMobile,
                                    disabled: false,
                                }),
                                PropertyPaneToggle("fixedHeightOnMobileUnit", {
                                    label: strings.FieldLabelReportHeightOnMobileUnit,
                                    onText: "vh",
                                    offText: "px",
                                    checked: this.properties.fixedHeightOnMobileUnit === true
                                })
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
                                    description: "Default message: " + strings.NoAccessMessage
                                }),
                                PropertyPaneTextField("notAuthorizedMessageLink", {
                                    label: strings.FieldLabelNotAuthorizedMessageLink,
                                    disabled: !this.properties.notAuthorizedMessageSwitch,
                                    description: "Default link: " + strings.NoAccessLinkDefault
                                }),
                                PropertyPaneTextField("notAuthorizedMessageLinkText", {
                                    label: strings.FieldLabelNotAuthorizedMessageLinkText,
                                    disabled: !this.properties.notAuthorizedMessageSwitch,
                                    description: "Default text: " + strings.NoAccessLinkTextDefault
                                }),
                                PropertyPaneTextField("serviceNowMessageLink", {
                                    label: strings.FieldLabelserviceNowMessageLink,
                                    disabled: !this.properties.notAuthorizedMessageSwitch,
                                    description: "Additional Link"
                                }),
                                PropertyPaneTextField("serviceNowMessageLinkText", {
                                    label: strings.FieldLabelserviceNowMessageLinkText,
                                    disabled: !this.properties.notAuthorizedMessageSwitch,
                                    description: "Additional Link Text "
                                })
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
                                PropertyPaneToggle("enableFullScreen", {
                                    label: strings.FieldLabelEnableFullScreen,
                                    onText: "Yes",
                                    offText: "No",
                                    checked: this.properties.enableFullScreen === true
                                }),
                                PropertyPaneToggle("enableResetFilter", {
                                    label: strings.FieldLabelEnableResetFilter,
                                    onText: "Yes",
                                    offText: "No",
                                    checked: this.properties.enableResetFilter === true
                                }),
                                PropertyPaneToggle("showDetails", {
                                    label: strings.FieldLabelShowDetails,
                                    onText: "Yes",
                                    offText: "No",
                                    checked: this.properties.showDetails == undefined ? true : this.properties.showDetails
                                }),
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
                                PropertyPaneToggle("showBookmarksPane", {
                                    label: strings.FieldLabelEnableBookmarksPane,
                                    onText: "Yes",
                                    offText: "No",
                                    checked: this.properties.showBookmarksPane === true
                                }),
                                 PropertyPaneToggle("useFabricURL", {
                                    label: strings.FieldLabelUseFabricURL,
                                    onText: "Yes",
                                    offText: "No",
                                    checked: this.properties.useFabricURL === true
                                }),

                            ],
                        },
                        {
                            groupName: strings.filterWebpartGroupName,
                            groupFields: [
                                PropertyPaneDynamicFieldSet({
                                    label: strings.UserFilterWebPartLabel,
                                    fields: [
                                        PropertyPaneDynamicField('userFilter', {
                                            label: strings.UserFilterWebPartText
                                        })
                                    ]
                                })
                            ]
                        },
                    ],
                },
            ],
        };
    }
}