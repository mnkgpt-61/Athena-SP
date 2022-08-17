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
var reportIdByGroupIDOptionList: IDropdownOption[] = [];
var tilesByDashboardIdOptionList: IDropdownOption[] = [];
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
    isDDBind: boolean;
    isErrorCalloutVisible: boolean;
    dashboardByGroupIdOptionList: any[];
    pagesByReportIdOptionList: any[];
    reportIdByGroupIDOptionList: any[];
    tilesByDashboardIdOptionList: any[];
    selectedDashboard: string;
    selectedPage: string;
    selectedReport: string;
    selectedTitles: string;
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
            isDDBind: false,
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
            dashboardByGroupIdOptionList: [],
            reportIdByGroupIDOptionList: [],
            tilesByDashboardIdOptionList: [],
            selectedDashboard: undefined,
            selectedPage: undefined,
            selectedReport: undefined,
            selectedTitles: undefined
        };
    }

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
                    if (false === this.state.isDDBind && true == this.state.isfilterOptionsModalOpen) {
                        if (element.groupId != '') {
                            this.setState({ selectedReport: element.reportId });
                            this.bindReportIDList(element.groupId, index);
                        }
                        if (element.reportId != '') {
                            this.setState({ selectedPage: element.reportPage });
                            this.bindPageNameList(element.reportId, index);
                        }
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
                                    {/* <TextField label={strings.NavigationOptionPanelOptionReportIdColumnLabel} name="reportId" value={element.reportId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required /> */}
                                    <Dropdown id={index} placeholder={strings.DropDownSelectLabel} label={strings.NavigationOptionPanelOptionReportIdColumnLabel} onChange={this.changeReportID} selectedKey={this.state.selectedReport} options={this.state.reportIdByGroupIDOptionList} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <Dropdown id={index} placeholder={strings.DropDownSelectLabel} label={strings.PropertiesPanelOptionReportpageLabel} onChange={this.changePage} selectedKey={this.state.selectedPage} options={this.state.pagesByReportIdOptionList} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                        </div>
                    );
                }
                else if (true === isSharedReport) {
                    if (false === this.state.isDDBind && true == this.state.isfilterOptionsModalOpen) {

                        if (element.sharedReportId != '') {
                            this.setState({ selectedPage: element.reportPage });
                            this.bindPageNameList(element.sharedReportId, index);
                        }
                    }
                    return (
                        <div key={index}>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionReportIdColumnLabel} name="sharedReportId" value={element.sharedReportId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <Dropdown id={index} placeholder={strings.DropDownSelectLabel} label={strings.PropertiesPanelOptionReportpageLabel} onChange={this.changePage} selectedKey={this.state.selectedPage} options={this.state.pagesByReportIdOptionList} />
                                </span>
                            </div>
                        </div>
                    );
                }
                else if (true === isDashboard) {
                    if (false === this.state.isDDBind && true == this.state.isfilterOptionsModalOpen) {
                        if (element.groupId != '') {
                            this.setState({ selectedDashboard: element.dashboardId });
                            this.bindDashboardIDList(element.groupId, index);
                            this.setState({ selectedDashboard: element.dashboardId });
                        }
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
                                    <Dropdown id={index} placeholder={strings.DropDownSelectLabel} label={strings.NavigationOptionPanelOptionDashboardIdColumnLabel} onChange={this.changeDashboardID} selectedKey={this.state.selectedDashboard} options={this.state.dashboardByGroupIdOptionList} style={{ padding: '0px 5px 0px 5px' }} required />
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

                    if (false === this.state.isDDBind && true == this.state.isfilterOptionsModalOpen) {
                        if (element.groupId != '') {
                            this.setState({ selectedDashboard: element.dashboardId });
                            this.bindDashboardIDList(element.groupId, index);
                        }
                        if (element.dashboardId != '') {
                            this.setState({ selectedTitles: element.tileId });
                            this.bindDashboardTitlesList(element.dashboardId, index);
                        }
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
                                    <Dropdown id={index} placeholder={strings.DropDownSelectLabel} label={strings.NavigationOptionPanelOptionDashboardIdColumnLabel} onChange={this.changeDashboardTilesID} selectedKey={this.state.selectedDashboard} options={this.state.dashboardByGroupIdOptionList} style={{ padding: '0px 5px 0px 5px' }} required />
                                    {/* <TextField label={strings.NavigationOptionPanelOptionDashboardIdColumnLabel} name="dashboardId" value={element.dashboardId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required /> */}
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <Dropdown id={index} placeholder={strings.DropDownSelectLabel} label={strings.NavigationOptionPanelOptionTileIdhColumnLabel} onChange={this.changeDashboardTiles} selectedKey={this.state.selectedTitles} options={this.state.tilesByDashboardIdOptionList} style={{ padding: '0px 5px 0px 5px' }} required />
                                    {/* <TextField label={strings.NavigationOptionPanelOptionTileIdhColumnLabel} name="tileId" value={element.tileId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required /> */}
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
                    if (false === this.state.isDDBind && true == this.state.isfilterOptionsModalOpen) {
                        if (element.groupId != '') {
                            this.setState({ selectedReport: element.reportId });
                            this.bindReportIDList(element.groupId, index);
                        }
                        if (element.reportId != '') {
                            this.setState({ selectedPage: element.reportPage });
                            this.bindPageNameList(element.reportId, index);
                        }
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
                                    {/* <TextField label={strings.NavigationOptionPanelOptionReportIdColumnLabel} name="reportId" value={element.reportId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required /> */}
                                    <Dropdown id={index} placeholder={strings.DropDownSelectLabel} label={strings.NavigationOptionPanelOptionReportIdColumnLabel} onChange={this.changeReportID} selectedKey={this.state.selectedReport} options={this.state.reportIdByGroupIDOptionList} />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <Dropdown id={index} placeholder={strings.DropDownSelectLabel} label={strings.PropertiesPanelOptionReportpageLabel} onChange={this.changePage} selectedKey={this.state.selectedPage} options={this.state.pagesByReportIdOptionList} />
                                </span>
                            </div>
                            {/* <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionReportIdColumnLabel} name="reportId" value={element.reportId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div>
                            <div className={styles.default.tableRow}>
                                <span className={styles.default.tableBodyCell}>
                                    <TextField label={strings.NavigationOptionPanelOptionReportPageColumnLabel} name="reportPage" value={element.reportPage || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} required />
                                </span>
                            </div> */}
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
            isDDBind: false
        });
        this.state.reportIdByGroupIDOptionList.length = 0;
        this.state.dashboardByGroupIdOptionList.length = 0;
        this.state.pagesByReportIdOptionList.length = 0;

    }

    //Method called when click on button to open filter values modal
    private handleClick(this) {
        this.setState({
            isfilterOptionsModalOpen: true,
            isDDBind: false,
        });
        this.state.reportIdByGroupIDOptionList.length = 0;
        this.state.dashboardByGroupIdOptionList.length = 0;
        this.state.pagesByReportIdOptionList.length = 0;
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

    private GetSortOrder(prop) {    
        return (a, b)=> {    
            if (a[prop] > b[prop]) {    
                return 1;    
            } else if (a[prop] < b[prop]) {    
                return -1;    
            }    
            return 0;    
        };    
    }  
    private handleChange = async (i, e) => {
        console.log("CHANGE: [" + e.target.name + "] [" + e.target.value + "]");

        if (e.target.name == "height" || e.target.name == "width") {
            e.target.value = e.target.value.replace(/\D/g, "");
        }
        let navigationItemsCollection = [...this.state.navigationItemsCollection];
        navigationItemsCollection[i] = { ...navigationItemsCollection[i], [e.target.name]: e.target.value };
        this.setState({ navigationItemsCollection });
        if (this.props.item.ReportType === Constants.reportTypeReport) {
            await this.bindReportIDList(e.target.value, i);
        }
        if ((this.props.item.ReportType === Constants.reportTypeSharedReport)) {
            let pagesByReportIdList = [];
            pagesByReportIdList = await this.getPagesByReportId(e.target.value);
           // console.log("JSON Getpages: " + JSON.stringify(pagesByReportIdList));
            pagesByReportIdList.sort(this.GetSortOrder("displayName"));
            //console.log("JSON Getpages After : " + JSON.stringify(pagesByReportIdList));
            pagesByReportIdList.forEach(list => {
                pagesByReportIdOptionList.push({ key: list.displayName, text: list.displayName, index: i });
            });
            this.setState({ pagesByReportIdOptionList });
        }
        if ((this.props.item.ReportType === Constants.reportTypeDashboard)) {
            if (e.target.name != "height" && e.target.name != "width") {
                this.bindDashboardIDList(e.target.value, i);
            }
        }
        if ((this.props.item.ReportType === Constants.reportTypeDashboardTile)) {
            if (e.target.name != "height" && e.target.name != "width") {
                this.bindDashboardIDList(e.target.value, i);
            }
        }
        if (this.props.item.ReportType === Constants.reportTypeReportVisual) {
            await this.bindReportIDList(e.target.value, i);
        }
    }

    //Method called when click on Save from filter modal.
    private handleSubmit = (event) => {
        this.props.callback(this.state.navigationItemsCollection);
        this.onShareModalDismiss();
    }

    /* ALl Dropdowns Change events  */
    private changePage = (e: React.FormEvent<HTMLDivElement>, item: IDropdownOption): void => {
        let navigationItemsCollection = [...this.state.navigationItemsCollection];
        navigationItemsCollection[item.index] = { ...navigationItemsCollection[item.index], ["reportPage"]: item.key };
        this.setState({ navigationItemsCollection });
        this.setState({ selectedPage: item.key.toString() });

    }
    private changeDashboardID = (e: React.FormEvent<HTMLDivElement>, item: IDropdownOption): void => {
        let navigationItemsCollection = [...this.state.navigationItemsCollection];
        navigationItemsCollection[item.index] = { ...navigationItemsCollection[item.index], ["dashboardId"]: item.key };
        this.setState({ navigationItemsCollection });
        this.setState({ selectedDashboard: item.key.toString() });
    }
    private changeDashboardTilesID = (e: React.FormEvent<HTMLDivElement>, item: IDropdownOption): void => {
        let navigationItemsCollection = [...this.state.navigationItemsCollection];
        navigationItemsCollection[item.index] = { ...navigationItemsCollection[item.index], ["dashboardId"]: item.key };
        this.setState({ navigationItemsCollection });
        this.setState({ selectedDashboard: item.key.toString() });
        this.bindDashboardTitlesList(item.key, item.index);
    }
    private changeDashboardTiles = (e: React.FormEvent<HTMLDivElement>, item: IDropdownOption): void => {
        let navigationItemsCollection = [...this.state.navigationItemsCollection];
        navigationItemsCollection[item.index] = { ...navigationItemsCollection[item.index], ["tileId"]: item.key };
        this.setState({ navigationItemsCollection });
        this.setState({ selectedTitles: item.key.toString() });
    }

    private changeReportID = (e: React.FormEvent<HTMLDivElement>, item: IDropdownOption): void => {
        let navigationItemsCollection = [...this.state.navigationItemsCollection];
        navigationItemsCollection[item.index] = { ...navigationItemsCollection[item.index], ["reportId"]: item.key };
        this.setState({ navigationItemsCollection });
        this.bindPageNameList(item.key, item.index);
        this.setState({ selectedReport: item.key.toString() });
    }

    /*All Dropdowns bind */
    private async bindPageNameList(reportId, i): Promise<void> {
        let pagesByReportIdList = [];
        this.setState({ isDDBind: true });
        this.state.pagesByReportIdOptionList.length = 0;
        pagesByReportIdList = await this.getPagesByReportId(reportId);
        if (pagesByReportIdList != undefined && pagesByReportIdList.length > 0) {
            pagesByReportIdList.sort(this.GetSortOrder("displayName"));
            pagesByReportIdList.forEach(list => {
                pagesByReportIdOptionList.push({ key: list.displayName, text: list.displayName, index: i });
            });
            this.setState({ pagesByReportIdOptionList });
        }
    }
    private async bindReportIDList(groupId, i): Promise<void> {
        let pagesByReportIdList = [];
        this.setState({ isDDBind: true });
        this.state.reportIdByGroupIDOptionList.length = 0;
        pagesByReportIdList = await this.getReportsByGroupId(groupId);
        if (pagesByReportIdList != undefined && pagesByReportIdList.length > 0) {
            pagesByReportIdList.sort(this.GetSortOrder("name"));
            pagesByReportIdList.forEach(list => {
                reportIdByGroupIDOptionList.push({ key: list.id, text: list.name, index: i });
            });
            this.setState({ reportIdByGroupIDOptionList });
        }
    }

    private async bindDashboardIDList(groupId, i): Promise<void> {
        let pagesByReportIdList = [];
        this.setState({ isDDBind: true });
        this.state.dashboardByGroupIdOptionList.length = 0;
        pagesByReportIdList = await this.getDashboardsByGroupId(groupId);
        console.log(pagesByReportIdList);
        if (pagesByReportIdList != undefined && pagesByReportIdList.length > 0) {
            pagesByReportIdList.sort(this.GetSortOrder("displayName"));
            pagesByReportIdList.forEach(list => {
                dashboardByGroupIdOptionList.push({ key: list.id, text: list.displayName, index: i });
            });
            this.setState({ dashboardByGroupIdOptionList });
        }
    }
    private async bindDashboardTitlesList(dashboardId, i): Promise<void> {
        let pagesByReportIdList = [];
        this.setState({ isDDBind: true });
        this.state.tilesByDashboardIdOptionList.length = 0;
        pagesByReportIdList = await this.getTilesByDashboardId(dashboardId);
        if (pagesByReportIdList != undefined && pagesByReportIdList.length > 0) {
            pagesByReportIdList.forEach(list => {
                tilesByDashboardIdOptionList.push({ key: list.id, text: list.title, index: i });
            });
            this.setState({ tilesByDashboardIdOptionList });
        }
    }
}