import * as React from 'react';
import { Callout, DefaultButton, ActionButton, mergeStyleSets, PrimaryButton, Modal, IconButton, createTheme, ITheme, TextField } from 'office-ui-fabric-react';
import * as styles from './ManageFilterOptions.module.scss';
import * as strings from 'AthenaPowerbiNavigationWebPartStrings';
import { Guid } from '@microsoft/sp-core-library';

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

export interface IManagefilterOptionsProps {
    item: any;
    field: any;
    filterListsOptions: any;
    callback: Function;
}

export interface IManagefilterOptionsState {
    isfilterOptionsModalOpen: boolean;
    filterSectionCollection: any;
    isErrorCalloutVisible: boolean;
}

export default class ManagefilterOptions extends React.Component<IManagefilterOptionsProps, IManagefilterOptionsState> {
    constructor(props, state) {
        super(props);
        this.state = {
            isfilterOptionsModalOpen: false,
            isErrorCalloutVisible: false,
            filterSectionCollection: (this.props.filterListsOptions == undefined) ? [{ filterCatagory: "", filterOption: "", filterQuery: "", reportId: "", uniqueId: Guid.newGuid().toString() }] : this.props.filterListsOptions
        };

    }

    public componentDidMount = () => {
        if (this.state.filterSectionCollection) {
            if (this.state.filterSectionCollection.filter((item) => { return item.filterCatagory == ""; }).length == 0) {
                this.addClick();
            }
        }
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
                            ariaLabel="Close popup modal"
                            onClick={this.onShareModalDismiss}
                        />
                    </div>
                    <div style={{ textAlign: 'center', fontSize: 'large' }}>
                        {this.props.item && this.props.item.FilterCatagory &&
                            strings.FilterOptionPanelHeaderLabel + this.props.item.FilterCatagory + ""
                        }
                    </div>
                    <div className={styles.default.modalMainTable}>
                        <div className={styles.default.tableHeader}>
                           { <div className={styles.default.tableBodyCell}>{strings.FilterOptionPanelOptionColumnLabel}<IconButton iconProps={{ iconName: 'Asterisk', style: { color: '#d83b01', fontSize: '8px' } }} /></div>}
                          
                           {(( this.props.item.ReportType == "report") ||( this.props.item.ReportType == "sharedReport") ) && <div className={styles.default.tableBodyCell}>{strings.NavigationOptionPanelOptionReportIdColumnLabel}<IconButton iconProps={{ iconName: 'Asterisk', style: { color: '#d83b01', fontSize: '8px' } }} /></div>} 
                            {(( this.props.item.ReportType == "report")||( this.props.item.ReportType == "reportVisual") ||( this.props.item.ReportType == "dashboard")) && <div className={styles.default.tableBodyCell}>{strings.NavigationOptionPanelOptionGroupIdColumnLabel}<IconButton iconProps={{ iconName: 'Asterisk', style: { color: '#d83b01', fontSize: '8px' } }} /></div>}
                            {(( this.props.item.ReportType == "dashboard") ||( this.props.item.ReportType == "dashboardTile")) && <div className={styles.default.tableBodyCell}>{strings.NavigationOptionPanelOptionDashboardIdColumnLabel}<IconButton iconProps={{ iconName: 'Asterisk', style: { color: '#d83b01', fontSize: '8px' } }} /></div>}
                            {(( this.props.item.ReportType == "dashboard")||( this.props.item.ReportType == "dashboardTile") ||( this.props.item.ReportType == "reportVisual")) && <div className={styles.default.tableBodyCell}>{strings.NavigationOptionPanelOptionHeightColumnLabel}<IconButton iconProps={{ iconName: 'Asterisk', style: { color: '#d83b01', fontSize: '8px' } }} /></div>}
                             {(( this.props.item.ReportType == "dashboard")||( this.props.item.ReportType == "dashboardTile") ||( this.props.item.ReportType == "reportVisual")) && <div className={styles.default.tableBodyCell}>{strings.NavigationOptionPanelOptionWidthColumnLabel}<IconButton iconProps={{ iconName: 'Asterisk', style: { color: '#d83b01', fontSize: '8px' } }} /></div>}
                             {( this.props.item.ReportType == "dashboardTile")  && <div className={styles.default.tableBodyCell}>{strings.NavigationOptionPanelOptionTileIdhColumnLabel}<IconButton iconProps={{ iconName: 'Asterisk', style: { color: '#d83b01', fontSize: '8px' } }} /></div>}
                             {( this.props.item.ReportType == "reportVisual")  && <div className={styles.default.tableBodyCell}>{strings.NavigationOptionPanelOptionReportPageColumnLabel}<IconButton iconProps={{ iconName: 'Asterisk', style: { color: '#d83b01', fontSize: '8px' } }} /></div>}
                             {( this.props.item.ReportType == "reportVisual") && <div className={styles.default.tableBodyCell}>{strings.NavigationOptionPanelOptionVisualNameColumnLabel}<IconButton iconProps={{ iconName: 'Asterisk', style: { color: '#d83b01', fontSize: '8px' } }} /></div>}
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
        return (<div className={styles.default.tablebody}>
            {this.state.filterSectionCollection && this.state.filterSectionCollection.map((element, index) => {
                counter++;
//( this.props.item.ReportType == "report") &&
                return (<div key={index} className={styles.default.tableRow}>
                    { (element.filterCatagory == "" || element.filterCatagory == this.props.item.FilterCatagory) && <span className={styles.default.tableBodyCell}>
                        <TextField label="" placeholder={strings.FilterOptionPanelOptionLabel} name="filterOption" value={element.filterOption || ''} onChange={this.handleChange.bind(this, index)} />
                    </span>}
                    {(( this.props.item.ReportType == "report") ||( this.props.item.ReportType == "sharedReport") ) && (element.filterCatagory == "" || element.filterCatagory == this.props.item.FilterCatagory) && <span className={styles.default.tableBodyCell}>
                        <TextField label="" placeholder={strings.PropertiesPanelOptionReportIdLabel} name="reportId" value={element.reportId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} />
                    </span>}
                    {(( this.props.item.ReportType == "report")||( this.props.item.ReportType == "reportVisual") ||( this.props.item.ReportType == "dashboard"))  && (element.filterCatagory == "" || element.filterCatagory == this.props.item.FilterCatagory) && <span className={styles.default.tableBodyCell}>
                        <TextField label="" placeholder={strings.PropertiesPanelOptionGroupIdLabel} name="groupId" value={element.groupId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} />
                    </span>}
                    {(( this.props.item.ReportType == "dashboard") ||( this.props.item.ReportType == "dashboardTile")) &&(element.filterCatagory == "" || element.filterCatagory == this.props.item.FilterCatagory) && <span className={styles.default.tableBodyCell}>
                        <TextField label="" placeholder={strings.PropertiesPanelOptionDashboardIdLabel} name="dashboardId" value={element.dashboardId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} />
                    </span>}
                    {(( this.props.item.ReportType == "dashboard")||( this.props.item.ReportType == "dashboardTile") ||( this.props.item.ReportType == "reportVisual")) &&(element.filterCatagory == "" || element.filterCatagory == this.props.item.FilterCatagory) && <span className={styles.default.tableBodyCell}>
                        <TextField label="" placeholder={strings.PropertiesPanelOptionHeightLabel} name="height" value={element.height || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} />
                    </span>}
                    {(( this.props.item.ReportType == "dashboard")||( this.props.item.ReportType == "dashboardTile") ||( this.props.item.ReportType == "reportVisual")) &&(element.filterCatagory == "" || element.filterCatagory == this.props.item.FilterCatagory) && <span className={styles.default.tableBodyCell}>
                        <TextField label="" placeholder={strings.PropertiesPanelOptionWidthLabel} name="width" value={element.width || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} />
                    </span>}
                    {( this.props.item.ReportType == "dashboardTile") &&(element.filterCatagory == "" || element.filterCatagory == this.props.item.FilterCatagory) && <span className={styles.default.tableBodyCell}>
                        <TextField label="" placeholder={strings.PropertiesPanelOptionTileIdLabel} name="tileId" value={element.tileId || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} />
                    </span>}
                    {( this.props.item.ReportType == "reportVisual") &&(element.filterCatagory == "" || element.filterCatagory == this.props.item.FilterCatagory) && <span className={styles.default.tableBodyCell}>
                        <TextField label="" placeholder={strings.PropertiesPanelOptionReportpageLabel} name="reportPage" value={element.reportPage || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} />
                    </span>}
                    {( this.props.item.ReportType == "reportVisual") && (element.filterCatagory == "" || element.filterCatagory == this.props.item.FilterCatagory) && <span className={styles.default.tableBodyCell}>
                        <TextField label="" placeholder={strings.PropertiesPanelOptionVisualNameLabel} name="visualName" value={element.visualName || ''} onChange={this.handleChange.bind(this, index)} style={{ padding: '0px 5px 0px 5px' }} />
                    </span>}
                    {(element.filterCatagory == "" || element.filterCatagory == this.props.item.FilterCatagory) && <span className={styles.default.tableBodyCell}>
                        <ActionButton title="Show row errors" id={`asset${index}`} disabled={(element.filterOption != '' ) ? true : false} iconProps={{ iconName: 'Error', style: (element.filterOption == '' ) ? { color: '#a80000' } : { color: 'black' } }}
                            onClick={this.toggleIsCalloutVisible} ></ActionButton>
                        {this.state.isErrorCalloutVisible && (element.filterOption == '' ) &&
                            <Callout
                                role="alertdialog"
                                gapSpace={0}
                                target={`#asset${index}`}
                                onDismiss={this.toggleIsCalloutVisible}
                                setInitialFocus
                                calloutMaxWidth={300}
                                styles={{ calloutMain: { padding: '6.5px', maxHeight: '316px' } }}
                            >
                                {<div className={styles.default.errorMessage}>
                                    <p>Field  Issues:</p>
                                    <ul>
                                        <li><b>{(element.filterOption == '') ? strings.FilterValueRequiredMessage : strings.FilterQueryRequiredMessage}</b></li>
                                    </ul>
                                </div>}
                            </Callout>}
                    </span>}
                    { (counter != this.state.filterSectionCollection.length && (element.filterCatagory == "" || element.filterCatagory == this.props.item.FilterCatagory)) ?
                        <span className={styles.default.tableBodyCell}>
                            <ActionButton iconProps={{ iconName: 'Clear', style: { marginLeft: "-15px" } }}
                                onClick={this.removeClick.bind(this, index)}></ActionButton>
                        </span> : (element.filterCatagory == "" || element.filterCatagory == this.props.item.FilterCatagory) &&
                        <span className={styles.default.tableBodyCell}>
                            <ActionButton iconProps={{ iconName: 'Add', style: { marginLeft: "-15px" } }} disabled={(element.filterOption == '' ) ? true : false}
                                onClick={this.addClick.bind(this)}></ActionButton>
                        </span>}
                </div>);
            })
            }
        </div >);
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
        if (this.state.filterSectionCollection.filter((item) => { return item.filterCatagory == ""; }).length == 0) {
            this.addClick();
        }
        this.setState({ isfilterOptionsModalOpen: true });
    }

    //Method called to add filter row in modal
    private addClick = () => {
        this.setState(prevState => ({
            filterSectionCollection: [...prevState.filterSectionCollection, { filterCatagory: "", filterOption: "", filterQuery: "", reportId: "", uniqueId: Guid.newGuid().toString() }]
        }));
    }

    //Method called if any value change
    private handleChange = (i, e) => {
        const { name, value } = e.target;
        let filterSectionCollection = [...this.state.filterSectionCollection];
        filterSectionCollection[i] = { ...filterSectionCollection[i], filterCatagory: this.props.item.FilterCatagory };
        filterSectionCollection[i] = { ...filterSectionCollection[i], [name]: value };
        this.setState({ filterSectionCollection });
    }

    //Method called to remove filter row from modal
    private removeClick = (i) => {
        let filterSectionCollection = [...this.state.filterSectionCollection];
        filterSectionCollection.splice(i, 1);
        this.setState({ filterSectionCollection });
    }

    //Method called when click on Save from filter modal.
    private handleSubmit = (event) => {
        if (this.state.filterSectionCollection.filter((element) => { return element.filterOption == ""; }).length > 0 ) {
            this.removeClick(this.state.filterSectionCollection.length - 1);
        }
        this.props.callback(this.state.filterSectionCollection);
        this.onShareModalDismiss();
    }
}