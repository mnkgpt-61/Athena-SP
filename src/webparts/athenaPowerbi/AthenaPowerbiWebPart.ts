import { Version } from "@microsoft/sp-core-library";
import {
    IPropertyPaneConfiguration,
    PropertyPaneTextField,
    PropertyPaneToggle,
    PropertyPaneSlider,
    PropertyPaneDropdown,
    IPropertyPaneDropdownOption,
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
    workspaceId: string;
    reportId: string;
    reportHeight: boolean;
    reportWidth: boolean;
    showPageTabs: boolean;
    showFiltering: boolean;
    aspectRatio: string;
    phoneHeight: boolean;
}

var isMobile: boolean;
var azureAccessToken: string;
var displayScalaDisabled: boolean;

export default class AthenaPowerbiWebPart extends AthenaBaseWebPart<IAthenaPowerbiWebPartProps> {
    private static powerbiApiResourceId =
        "https://analysis.windows.net/powerbi/api";

    public render(): void {
        this.initializePropertyDefaults();

        this.initializeIsMobile();

        this.clearWebPartMargin();

        this.clearWebPartPadding();

        if (!this.validateWebPartProperties()) {
            this.createPlaceholderVisual();
            return;
        }

        this.displayLoadingMessage();

        this.getTokenProvider()

            .then(this.getAccessToken)

            .then((accessToken: string) => {
                return this.getReportFromPowerBI(accessToken);
            })

            .then((report: PowerBiReport) => {
                return this.embedReport(report);
            })
            .catch((error: any) => {
                console.log("ERROR:", error);
            });
    }

    private initializePropertyDefaults(): void {
        //Initially set the heigh property to be disabled
        displayScalaDisabled = true;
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

    private validateWebPartProperties(): boolean {
        if (
            this.properties.workspaceId == "" ||
            this.properties.reportId == ""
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

    private displayLoadingMessage(): void {
        this.context.statusRenderer.displayLoadingIndicator(
            this.domElement,
            "please wait while getting report"
        );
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
            console.log("Token received!");
        } else {
            throw "AccessToken not received";
        }
        azureAccessToken = accessToken;

        //Use the shared service created to fetch the report metadata/manifest from PowerBI
        console.log(
            "Attempting to get Power BI report. (" +
                this.properties.reportId +
                "/" +
                this.properties.reportId +
                ")"
        );
        return PowerBiService.GetReport(
            this.context.serviceScope,
            this.properties.workspaceId,
            this.properties.reportId
        );
    }

    private embedReport(report: PowerBiReport): void {
        if (!report) {
            throw "Argument error: PowerBi Report not received";
        }

        const containerId: string = "PowerBIContainer_" + this.instanceId;
        this.domElement.innerHTML = `<div id="${containerId}" class="${styles.athenapowerbi}"></div>`;
        const iFrameContainer = document.getElementById(containerId);

        let windowWidth: number = window.innerWidth;
        let wideScreenHeight: number = Number(
            ((windowWidth / 16) * 9).toFixed(0)
        );
        let oldStandardScreenHeight: number = Number(
            ((windowWidth / 4) * 3).toFixed(0)
        );

        this.domElement.style.height = wideScreenHeight + "px";

        if (isMobile) {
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
                    this.domElement.style.height =
                        oldStandardScreenHeight + "px";
                    break;
                case "3":
                    displayScalaDisabled = false;
                    this.context.propertyPane.refresh();
                    this.domElement.style.height =
                        this.properties.reportHeight + "px";
                    break;
            }
        }

        let configuration: any = this.createPowerBiConfiguration(report);

        console.log("Config" + JSON.stringify(configuration));
        this.context.statusRenderer.clearLoadingIndicator(this.domElement);
        const powerbi = new pbi.service.Service(
            pbi.factories.hpmFactory,
            pbi.factories.wpmpFactory,
            pbi.factories.routerFactory
        );
        powerbi.reset(iFrameContainer);
        powerbi.embed(iFrameContainer, configuration);
    }

    private createPowerBiConfiguration(report: PowerBiReport) {
        let configuration: any;
        if (isMobile) {
            configuration = {
                type: "report",
                id: report.id,
                embedUrl: report.embedUrl,
                accessToken: azureAccessToken,
                tokenType: models.TokenType.Aad,
                permissions: models.Permissions.All,
                settings: {
                    panes: {
                        filters: {
                            visible: this.properties.showFiltering,
                        },
                    },
                    layoutType: models.LayoutType.MobilePortrait,
                },
            };
        } else {
            configuration = {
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
                },
            };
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
                            groupName: strings.BasicGroupName,
                            groupFields: [
                                PropertyPaneTextField("workspaceId", {
                                    label: strings.WorkspaceIdFieldLabel,
                                }),
                                PropertyPaneTextField("reportId", {
                                    label: strings.ReportIdFieldLabel,
                                }),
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
                                PropertyPaneDropdown("aspectRatio", {
                                    label: "Select a display ratio",
                                    options: [
                                        {
                                            key: "1",
                                            text: "16:9",
                                        },
                                        {
                                            key: "2",
                                            text: "4:3",
                                        },
                                        {
                                            key: "3",
                                            text: "Custom",
                                        },
                                    ],
                                    selectedKey: "1",
                                }),
                                PropertyPaneSlider("reportHeight", {
                                    label:
                                        "Report Height (If 'Custom' us selected)",
                                    min: 1,
                                    max: 1080,
                                    disabled: displayScalaDisabled,
                                }),
                            ],
                        },
                    ],
                },
            ],
        };
    }
}
