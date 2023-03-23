import { Version, DisplayMode } from "@microsoft/sp-core-library";
import {
    IPropertyPaneConfiguration,
    PropertyPaneSlider,
    PropertyPaneTextField,
    PropertyPaneToggle,
} from "@microsoft/sp-property-pane";
import { escape } from "@microsoft/sp-lodash-subset";
import styles from "./AthenaAlertsWebPart.module.scss";
import * as strings from "AthenaAlertsWebPartStrings";
import {
    IAthenaBaseProperties,
    AthenaBaseWebPart,
} from "../../framework/athenaBaseWebPart";
import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";
import ShowConfigure from "../../components/ShowConfigure";
import { IShowConfigureProps } from "../../components/IShowConfigureProps";

// Generic Imports
import * as React from "react";
import * as ReactDom from "react-dom";

export interface IAthenaAlertsWebPartProps extends IAthenaBaseProperties {
    redirectUrl: string;
    listName: string;
    listItemsCount: number;
    bgColorCritical: string;
    bgColorInformation: string;
    alertListName:string;
    reportPageAlert: boolean;
    currentPageId: number;
}

export default class AthenaAlertsWebPart extends AthenaBaseWebPart<IAthenaAlertsWebPartProps> {
    private _onConfigure = (): void => {
        this.context.propertyPane.open();
    }

    public async render(): Promise<void> {
        if (this.displayMode == DisplayMode.Edit) {
            if (this.properties.listName) {
                // If listname is configured, WebPart is ready - show a placeholder for content editor to be able to see it
                this.domElement.innerHTML =
                    `<div class="${styles.athenaAlerts}">
                    <div class="${styles.placeholder}" style="background-color:${this.properties.bgColorCritical}">
                      <div class="${styles.placeholdertext}" style="color:#FFFFFF">Global Notification bar will be shown here.</div>
                    </div>
                  </div>`;
            } else {
                // If listname is not configured - show the standard configuration placeholder
                const element: React.ReactElement<IShowConfigureProps> = React.createElement(
                    ShowConfigure,
                    { onConfigure: this._onConfigure }
                );
                ReactDom.render(element, this.domElement);
            }
        } else {
            // If we are not in edit mode - render the WebPart
            this.renderListAsync();
        }
    }

    // https://dreamsof.dev/2020-09-21-typescript-upgrade-breaking-dataversion-get-override-spfx11/
    // @ts-ignore
    protected get dataVersion(): Version {
        return Version.parse("1.0");
    }

    private renderListAsync(): void {
        this.getListData().then((response) => {
            this.renderList(response.value);
        });
    }

    private async getListData(): Promise<any> {
        if (this.properties.reportPageAlert) {
            this.properties.currentPageId = this.context.pageContext.listItem ? this.context.pageContext.listItem.id : 0;
            return this.context.spHttpClient.get(
                this.context.pageContext.web.absoluteUrl +
                "/_api/web/lists/GetByTitle('"+this.properties.alertListName+"')/Items?$expand=AthenaReportPage&$select=AthenaReportDomain,ID,EncodedAbsUrl,FileRef,Title,AthenaAlertEnabled,AthenaAlertPriority,AthenaReportPage/Title,AthenaReportPage/ID&$top=10&$orderBy=Id desc&$filter=AthenaAlertEnabled eq 1 and AthenaReportPage/ID eq "+this.properties.currentPageId,
                SPHttpClient.configurations.v1)
                .then((response: SPHttpClientResponse) => {
                    return response.json();
                });
        }
        else {
            return this.context.spHttpClient.get(
                this.context.pageContext.web.absoluteUrl +
                "/_api/web/lists/GetByTitle('" +
                escape(this.properties.listName) +
                "')/Items/?$select=AlertsCategory,Title,AlertsEnabled&$top=" +
                this.properties.listItemsCount +
                "&$orderBy=Id desc&$filter=AlertsEnabled eq 1 and AlertsScope eq 'Local'",
                SPHttpClient.configurations.v1)
                .then((response: SPHttpClientResponse) => { return response.json(); });
        }
    }

    private async renderList(items: any): Promise<void> {
        if (items && items.length > 0) {
            let html = "";
            let alertBgColor ="";
            let alertTextColor="";
            var count = 0;                   
            if (this.properties.reportPageAlert) {
                while (count < items.length) { 
                    switch (items[count].AthenaAlertPriority) {
                        case strings.alertPriorityLow:
                            alertBgColor = "#EBF0FF";
                            alertTextColor = "#002174";
                            break;
                        case strings.alertPriorityMedium:
                            alertBgColor = "#FFFAF4";
                            alertTextColor = "#895506";
                            break;
                        case strings.alertPriorityCritical:
                            alertBgColor = "#FDF4F7";
                            alertTextColor = "#DA0532";
                            break;
                        default:
                            alertBgColor = "#808080";
                            alertTextColor = "#FFFFFF";
                            break;
                    }
                                                          
                        html =
                            html +
                            `
                                <div class="${styles.row}" >
                                    <div class="${styles.column}" style="background-color:${alertBgColor};width:100%" >                                     
                                    <span class="${styles.spanText}" style="color:${alertTextColor}" >${escape(items[count].Title)}</span>                                   
                                    
                                    </div>
                                </div>
                                `;                                 
                    count++;
                }
            }
            else {
                while (count < items.length) {
                    let className: string = items[count].AlertsCategory == "Critical" ? styles.alertCritical : styles.alertInfo;
                    let bgColor: string = items[count].AlertsCategory == "Critical" ? this.properties.bgColorCritical : this.properties.bgColorInformation;
                    bgColor = bgColor === undefined ? "#6c6864" : bgColor;
                    let classNameLink: string = items[count].AlertsCategory == "Critical" ? styles.alertCriticalLink : styles.alertInfoLink;
                    let linkUrl: string = this.properties.redirectUrl && this.properties.redirectUrl.length > 0 ? this.properties.redirectUrl : "#";
                    html =
                        html +
                        `
                        <div class="${styles.row}">
                            <div class="${styles.column} ${className}" style="background-color:${bgColor}">
                            <span class="${styles.spanLabel}">${escape(items[count].AlertsCategory)}: </span>
                            <span class="${styles.spanText}"><a href="${escape(linkUrl)}" class="${classNameLink}">${escape(items[count].Title)}</a></span>
                            </div>
                        </div>
                        `;
                    count++;
                }
            }

            this.domElement.innerHTML = `
              <div class="${styles.athenaAlerts}">
                <div class="${styles.container}">
                  ${html}
                </div>
              </div>`;
        } else {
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
                                PropertyPaneTextField("redirectUrl", {
                                    label: strings.redirectUrlLabel,
                                }),
                                PropertyPaneTextField("listName", {
                                    label: strings.listNameLabel,
                                }),
                                PropertyPaneSlider("listItemsCount", {
                                    min: 1,
                                    max: 10,
                                    step: 1,
                                    label: strings.listItemsCountLabel,
                                    disabled: !(
                                        this.properties.listName &&
                                        this.properties.listName.length > 0
                                    ),
                                }),
                                PropertyPaneTextField("bgColorCritical", {
                                    label: strings.bgColorCriticalLabel,
                                }),
                                PropertyPaneTextField("bgColorInformation", {
                                    label: strings.bgColorInformationLabel,
                                }),
                            ],
                        },
                        {
                            groupName: strings.incidentReportNotificationsGroupName,
                            groupFields: [
                                PropertyPaneToggle("reportPageAlert", {
                                    label: strings.reportPageAlertLabel
                                }),
                                PropertyPaneTextField("alertListName", {
                                    label: strings.listNameLabel,
                                }),
                            ]
                        },

                    ],
                },
            ],
        };
    }
}
