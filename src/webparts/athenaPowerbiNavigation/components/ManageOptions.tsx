import * as React from 'react';
import { Callout, DefaultButton, ActionButton, mergeStyleSets, PrimaryButton, Modal, IconButton, createTheme, ITheme, TextField, DropdownBase, IDropdownOption, Dropdown, DropdownMenuItemType, Label } from 'office-ui-fabric-react';
import * as styles from './ManageOptions.module.scss';
import * as strings from 'AthenaPowerbiNavigationWebPartStrings';
import { Guid } from '@microsoft/sp-core-library';
import { Constants } from '../../../framework/Constants';
import { PowerBiService } from "./../../../services/PowerBiService";
import { AadTokenProvider, AadHttpClient } from "@microsoft/sp-http";
import { Utilities } from '../../../framework/Utilities';
import * as models from "powerbi-models";
import { WebPartContext } from "@microsoft/sp-webpart-base";

const ThemeColorsFromWindow: any = (window as any).__themeState__.theme;
const siteTheme: ITheme = createTheme({ palette: ThemeColorsFromWindow });
const contentStyles = mergeStyleSets({
    container: {
        display: 'flex',
        flexFlow: 'column nowrap',
        alignItems: 'stretch',
    },
    header: [
        // eslint-disable-next-line deprecation/deprecation
        siteTheme.fonts.xLargePlus,
        {
            flex: '1 1 auto',
            color: siteTheme.palette.neutralPrimary,
            display: 'flex',
            alignItems: 'center',
            fontWeight: '600',
            padding: '12px 12px 0 0',
        },
    ],
    body: {
        flex: '4 4 auto',
        padding: '0 24px 24px 24px',
        overflowY: 'hidden',
        selectors: {
            p: { margin: '14px 0' },
            'p:first-child': { marginTop: 0 },
            'p:last-child': { marginBottom: 0 },
        },
    },
});

export interface IManageOptionsProps {
    item: any;
    field: any;
    navigationItemsConfig: any;
    token: string;
    callback: Function;
}

export interface IManageOptionsState {
    isfilterOptionsModalOpen: boolean;
    navigationItemsCollection: any;
    isErrorCalloutVisible: boolean;
}

export default class ManageOptions extends React.Component<IManageOptionsProps, IManageOptionsState> {

    constructor(props: any, state: any) {
        super(props);
        // console.log("INIT - Properties: " + JSON.stringify(props));
        // console.log("INIT [" + this.props.item.NavigationTitle + "] [" + this.props.item.uniqueId + "]");

        var config = this.props.navigationItemsConfig;
        if (config === undefined || config === null || config.length === 0) {
            // console.log("MANAGEOPTIONS - CONFIG IS EMPTY - ADDING");
            config = [{
                NavigationParent: this.props.item.uniqueId,
                uniqueId: Guid.newGuid().toString(),
                reportId: "",
                sharedReportId: "",
                groupId: "",
                dashboardId: "",
                height: "",
                width: "",
                tileId: "",
                reportPage: "",
                visualName: ""
            }];
        }

        if (config.filter((item) => { return item.NavigationParent === this.props.item.uniqueId; }).length == 0) {
            // console.log("MANAGEOPTIONS - CONFIG IS MISSING CURRENT ELEMENT - ADDING");
            config.push({
                NavigationParent: this.props.item.uniqueId,
                uniqueId: Guid.newGuid().toString(),
                reportId: "",
                sharedReportId: "",
                groupId: "",
                dashboardId: "",
                height: "",
                width: "",
                tileId: "",
                reportPage: "",
                visualName: ""
            });
        }

        this.state = {
            isfilterOptionsModalOpen: false,
            isErrorCalloutVisible: false,
            navigationItemsCollection: (this.props.navigationItemsConfig === undefined || this.props.navigationItemsConfig === null)
                ? [{
                    NavigationParent: this.props.item.uniqueId,
                    uniqueId: Guid.newGuid().toString(),
                    reportId: "",
                    sharedReportId: "",
                    groupId: "",
                    dashboardId: "",
                    height: "",
                    width: "",
                    tileId: "",
                    reportPage: "",
                    visualName: ""
                }]
                : this.props.navigationItemsConfig
        };
    }

    protected reportsByGroupIdList = [];
    protected dashboardsByGroupIdList = [];
    protected tilesByDashboardIdList = [];
    protected pagesByReportIdList = [];
    protected visualsByReportPageList = [];
  
    public async componentDidMount() {
    
    }

    public render(): React.ReactElement {
        return (
            <div>
                <PrimaryButton onClick={this.handleClick.bind(this)}>Click here</PrimaryButton>
                <Modal
                    isOpen={this.state.isfilterOptionsModalOpen}
                    onDismiss={this.onShareModalDismiss}
                    styles={{ scrollableContent: { height: '80vh', width: '80vw' } }}>
                    <div className={contentStyles.header}>
                        <IconButton
                            styles={{
                                root: {
                                    color: siteTheme.palette.neutralPrimary,
                                    marginLeft: 'auto',
                                    marginTop: '4px',
                                    marginRight: '2px',
                                },
                                rootHovered: {
                                    color: siteTheme.palette.neutralDark,
                                }
                            }}
                            iconProps={{ iconName: 'Cancel' }}
                            ariaLabel="Close"
                            onClick={this.onShareModalDismiss}
                        />
                    </div>
                    <div className={styles.default.modalHeader} style={{ textAlign: 'left', fontSize: 'large' }}>
                        {this.props.item && this.props.item.NavigationTitle &&
                            strings.FilterOptionPanelHeaderLabel + this.props.item.NavigationTitle + ""
                        }
                    </div>
                    <div className={styles.default.modalMainTable}>
                        <div className={styles.default.tableHeader}>
                        </div>
                        {this.createFilterUI()}
                    </div>
                    <div className={styles.default.modalPanelAction}>
                        <PrimaryButton style={{ marginRight: "15px" }} onClick={this.handleSubmit.bind(this)}>Save</PrimaryButton>
                        <DefaultButton style={{ marginRight: "15px" }} onClick={this.onShareModalDismiss}>Cancel</DefaultButton>
                    </div>
                </Modal >
            </div >
        );
    }

    //Method internally called by render method to create filter values modal at run time.
    private createFilterUI(): JSX.Element {
        let counter = 0;
        // console.log("props: [" + JSON.stringify(this.props) + "]");
        // console.log("navigationItemsCollection: [" + JSON.stringify(this.state.navigationItemsCollection) + "]");
        if (this.state.navigationItemsCollection && this.state.navigationItemsCollection.filter((item) => { return item.NavigationParent === this.props.item.uniqueId; }).length == 0) {
            // console.log("ADDING CONFIGURATION DATA");
            this.addConfigurationData();
        }

        return (<div className={styles.default.tablebody}>
            {this.state.navigationItemsCollection && this.state.navigationItemsCollection.map((element, index) => {
                counter++;
                let isUnknown: boolean = (element.NavigationParent === this.props.item.uniqueId) && (this.props.item.ReportType === null || this.props.item.ReportType === undefined || this.props.item.ReportType === "");
                let isReport: boolean = (element.NavigationParent === this.props.item.uniqueId) && (this.props.item.ReportType === Constants.reportTypeReport);
                let isSharedReport: boolean = (element.NavigationParent === this.props.item.uniqueId) && (this.props.item.ReportType === Constants.reportTypeSharedReport);
                let isDashboard: boolean = (element.NavigationParent === this.props.item.uniqueId) && (this.props.item.ReportType === Constants.reportTypeDashboard);
                let isDashboardTile: boolean = (element.NavigationParent === this.props.item.uniqueId) && (this.props.item.ReportType === Constants.reportTypeDashboardTile);
                let isReportVisual: boolean = (element.NavigationParent === this.props.item.uniqueId) && (this.props.item.ReportType === Constants.reportTypeReportVisual);
                console.log("TTTTTTTTTTTT|@: "+ this.props.token);

                if (true === isReport) {
                    return (
                        <div key={index}>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionGroupIdColumnLabel} name="groupId" value={element.groupId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionReportIdColumnLabel} name="reportId" value={element.reportId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                        </div>
                    );
                }
                else if (true === isSharedReport) {
                    return (
                        <div key={index}>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionReportIdColumnLabel} name="sharedReportId" value={element.sharedReportId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                        </div>
                    );
                }
                else if (true === isDashboard) {
                    return (
                        <div key={index}>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionGroupIdColumnLabel} name="groupId" value={element.groupId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionDashboardIdColumnLabel} name="dashboardId" value={element.dashboardId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionHeightColumnLabel} name="height" value={element.height || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionWidthColumnLabel} name="width" value={element.width || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                        </div>
                    );
                }
                else if (true === isDashboardTile) {
                    return (
                        <div key={index}>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionGroupIdColumnLabel} name="groupId" value={element.groupId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionDashboardIdColumnLabel} name="dashboardId" value={element.dashboardId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionTileIdhColumnLabel} name="tileId" value={element.tileId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionHeightColumnLabel} name="height" value={element.height || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionWidthColumnLabel} name="width" value={element.width || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                        </div>
                    );
                }
                else if (true === isReportVisual) {
                    return (
                        <div key={index}>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionGroupIdColumnLabel} name="groupId" value={element.groupId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionReportIdColumnLabel} name="reportId" value={element.reportId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionReportPageColumnLabel} name="reportPage" value={element.reportPage || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionVisualNameColumnLabel} name="visualName" value={element.visualName || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionHeightColumnLabel} name="height" value={element.height || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionWidthColumnLabel} name="width" value={element.width || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                        </div>
                    );
                }
                else { // (true === isUnknown)
                    return (
                        <div key={index}>
                        </div>
                    );
                }
            })
            }
        </div>);
    }

    //Method called to show callout if there is any error in filter row.
    private toggleIsCalloutVisible = () => {
        this.setState({
            isErrorCalloutVisible: !this.state.isErrorCalloutVisible
        });
    }

    //Method called to set state for filter values modal
    private onShareModalDismiss = () => {
        this.setState({
            isfilterOptionsModalOpen: false
        });
    }

    //Method called when click on button to open filter values modal
    private handleClick(this) {
        this.setState({ isfilterOptionsModalOpen: true });
    }

    //Method called to add filter row in modal
    private addConfigurationData = () => {
        this.setState(prevState => ({
            navigationItemsCollection: [...prevState.navigationItemsCollection, {
                NavigationParent: this.props.item.uniqueId,
                uniqueId: Guid.newGuid().toString(),
                reportId: "",
                sharedReportId: "",
                groupId: "",
                dashboardId: "",
                height: "",
                width: "",
                tileId: "",
                reportPage: "",
                visualName: ""
            }]
        }));
    }
/*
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
         //  await PowerBiService.GetPagesInGroup(this.context.serviceScope, this.properties.reportId,this.properties.groupId,azureAccessToken).catch((err) => { throw err; });
            return await PowerBiService.GetPages(this.context.serviceScope, this.properties.reportId, azureAccessToken).catch((err) => { throw err; });
        }
    }
*/
    private handleChange = (i, e) => {
        // console.log("CHANGE: [" + e.target.name + "] [" + e.target.value + "]");
        if (e.target.name == "height" || e.target.name == "width") {
            e.target.value = e.target.value.replace(/\D/g, "");
        }

        let navigationItemsCollection = [...this.state.navigationItemsCollection];
        navigationItemsCollection[i] = { ...navigationItemsCollection[i], [e.target.name]: e.target.value };
        this.setState({ navigationItemsCollection });
    }

    //Method called when click on Save from filter modal.
    private handleSubmit = (event) => {
        this.props.callback(this.state.navigationItemsCollection);
        this.onShareModalDismiss();
    }
}