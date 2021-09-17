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
import { PowerBiDashboard, PowerBiDashboardTile, PowerBiPage, PowerBiReport } from '../../../models/PowerBiModels';

const ThemeColorsFromWindow: any = (window as any).__themeState__.theme;
const siteTheme: ITheme = createTheme({ palette: ThemeColorsFromWindow });
var pagesByReportIdOptionList: IDropdownOption[] = [];
var dashboardByGroupIdOptionList: IDropdownOption[] = [];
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
    serviceScope: any;
    callback: Function;
}

export interface IManageOptionsState {
    isfilterOptionsModalOpen: boolean;
    navigationItemsCollection: any;
    isDDBind:boolean;
    isErrorCalloutVisible: boolean;
    dashboardByGroupIdOptionList: any[];
    pagesByReportIdOptionList: any[];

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
                visualName: "",
                pageName: ""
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
                visualName: "",
                pageName: ""
            });
        }

        this.state = {
            isfilterOptionsModalOpen: false,
            isErrorCalloutVisible: false,
            isDDBind:false,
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
                    visualName: "",
                    pageName: ""
                }]
                : this.props.navigationItemsConfig,
            pagesByReportIdOptionList: [],
            dashboardByGroupIdOptionList: []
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
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <Dropdown id={index} placeholder={strings.DropDownSelectLabel} label={strings.NavigationOptionPanelOptionReportIdColumnLabel} onChange={this._changeState1} selectedKey={element.reportPage} options={this.state.pagesByReportIdOptionList} />
                                </span>
                            </div>
                        </div>
                    );
                }
                else if (true === isDashboard) {
                    if(false === this.state.isDDBind)
                    {
                        if(element.groupId != '')
                        this.bindDashboardIDList(element.groupId,index);
                    }
                    return (
                        <div key={index}>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionGroupIdColumnLabel} name="groupId" value={element.groupId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <Dropdown id={index} placeholder={strings.DropDownSelectLabel} label={strings.NavigationOptionPanelOptionDashboardIdColumnLabel} onChange={this._changeState} selectedKey={element.dashboardId}   options={this.state.dashboardByGroupIdOptionList} style={{ padding: '0px 5px 0px 5px' }} required />
                                    {/* <TextField label={strings.NavigationOptionPanelOptionDashboardIdColumnLabel} name="dashboardId" value={element.dashboardId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required /> */}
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
            isfilterOptionsModalOpen: false,
            pagesByReportIdOptionList: [],
            dashboardByGroupIdOptionList: []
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

    protected async createReportsByGroupIdList(selectedGroupId): Promise<void> {
        let reportsByGroupIdOptionList = [];
        let reportsByGroupIdList = await this.getReportsByGroupId(selectedGroupId);
        reportsByGroupIdList.forEach(report => {
            reportsByGroupIdOptionList.push({
                key: report.id,
                text: report.name
            });
        });
        this.reportsByGroupIdList = reportsByGroupIdOptionList;
    }
    private async getReportsByGroupId(selectedGroupId): Promise<PowerBiReport[]> {
        if (Utilities.IsNotNullOrEmpty(selectedGroupId)) {
            console.log("Selected group Id :" + selectedGroupId);
            return await PowerBiService.GetReports(this.props.serviceScope, selectedGroupId, this.props.token).catch((err) => { throw err; });
        }
    }
    private async getDashboardsByGroupId(selectedGroupId): Promise<PowerBiDashboard[]> {
        if (Utilities.IsNotNullOrEmpty(selectedGroupId)) {
            return await PowerBiService.GetDashboards(this.props.serviceScope, selectedGroupId, this.props.token).catch((err) => { throw err; });
        }
    }
    private async getTilesByDashboardId(selectedDashboardId): Promise<PowerBiDashboardTile[]> {
        if (Utilities.IsNotNullOrEmpty(selectedDashboardId)) {
            return await PowerBiService.GetTiles(this.props.serviceScope, selectedDashboardId, this.props.token).catch((err) => { throw err; });
        }
    }

    private async getPagesByReportId(selectedReportId): Promise<PowerBiPage[]> {
        if (Utilities.IsNotNullOrEmpty(selectedReportId)) {
            //  await PowerBiService.GetPagesInGroup(this.context.serviceScope, this.properties.reportId,this.properties.groupId,azureAccessToken).catch((err) => { throw err; });
            return await PowerBiService.GetPages(this.props.serviceScope, selectedReportId, this.props.token).catch((err) => { throw err; });
        }
    }

    private handleChange = async (i, e) => {
        console.log("CHANGE: [" + e.target.name + "] [" + e.target.value + "]");
        debugger;
        if (e.target.name == "height" || e.target.name == "width") {
            e.target.value = e.target.value.replace(/\D/g, "");
        }
        let navigationItemsCollection = [...this.state.navigationItemsCollection];
        navigationItemsCollection[i] = { ...navigationItemsCollection[i], [e.target.name]: e.target.value };
        this.setState({ navigationItemsCollection });
        if (this.props.item.ReportType === Constants.reportTypeReport) {
            await this.createReportsByGroupIdList(e.target.value);
        }
        if ((this.props.item.ReportType === Constants.reportTypeSharedReport)) {
            let pagesByReportIdList = [];
            pagesByReportIdList = await this.getPagesByReportId(e.target.value);
            pagesByReportIdList.forEach(list => {
                pagesByReportIdOptionList.push({ key: list.displayName, text: list.displayName,index:i });
            });
            this.setState({ pagesByReportIdOptionList })
        }
        if ((this.props.item.ReportType === Constants.reportTypeDashboard)) {
            if (e.target.name != "height" && e.target.name != "width") {
                // let pagesByReportIdList = [];
                // pagesByReportIdList = await this.getDashboardsByGroupId(e.target.value);
                // pagesByReportIdList.forEach(list => {
                //     dashboardByGroupIdOptionList.push({ key: i, text: list.displayName });
                // });
                // this.setState({ dashboardByGroupIdOptionList })
                this.bindDashboardIDList(e.target.value,i);
            }
        }
    }

    //Method called when click on Save from filter modal.
    private handleSubmit = (event) => {
        this.props.callback(this.state.navigationItemsCollection);
        this.onShareModalDismiss();
    }

     private _changeState1 = (e: React.FormEvent<HTMLDivElement>, item: IDropdownOption): void => {
        let navigationItemsCollection = [...this.state.navigationItemsCollection];
        navigationItemsCollection[item.index] = { ...navigationItemsCollection[item.index], ["reportPage"]: item.text };
        this.setState({ navigationItemsCollection });

    }
    private _changeState = (e: React.FormEvent<HTMLDivElement>, item: IDropdownOption): void => {
        let navigationItemsCollection = [...this.state.navigationItemsCollection];
        navigationItemsCollection[item.index] = { ...navigationItemsCollection[item.index], ["dashboardId"]: item.text };
        this.setState({ navigationItemsCollection });

    }
    private async bindDashboardIDList(groupId,i) {
        let pagesByReportIdList = [];
        this.setState({ isDDBind: true});
        if(this.state.dashboardByGroupIdOptionList.length === 0){
        pagesByReportIdList = await this.getDashboardsByGroupId(groupId);
        pagesByReportIdList.forEach(list => {
            dashboardByGroupIdOptionList.push({ key: list.displayName, text: list.displayName,index:i });
        });
        this.setState({ dashboardByGroupIdOptionList })
       
         
        }
     console.log(this.state.dashboardByGroupIdOptionList);
     console.log(this.state.isDDBind);
    }
    /* private _changeState = (event: React.FormEvent<HTMLDivElement>, item: IDropdownOption): void => {
         let navigationItemsCollection = [...this.state.navigationItemsCollection];
         console.log(event);
         const name = event.target.[event.target.selectedIndex];
         if(name.id)
        // navigationItemsCollection[event.] = { ...navigationItemsCollection[ event.target.id], ["pageName"]: e.text };
         this.setState({ navigationItemsCollection });
     
         console.log(event);
       };*/
}