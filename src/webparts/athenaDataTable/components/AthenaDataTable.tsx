import * as React from 'react';
import styles from './AthenaDataTable.module.scss';
import { IAthenaDataTableProps } from './IAthenaDataTableProps';
import { IAthenaDataTableState, IColumnFilter } from './IAthenaDataTableState';
import { DetailsDialog } from '../../../components/Dialog/DetailsDialog';
import { Checkbox, ColumnActionsMode, ComboBox, ContextualMenu, DetailsHeader, DetailsList, DetailsListLayoutMode, DialogType, DirectionalHint, Dropdown, IColumn, IContextualMenuItem, IContextualMenuProps, IDetailsListStyles, IGroup, IIconProps, MessageBar, Panel, PrimaryButton, SearchBox, SelectionMode, Stack } from 'office-ui-fabric-react';
import * as strings from 'AthenaDataTableWebPartStrings';
import { DatatablePagination } from '../../../components/DatatablePagination/DatatablePagination';
import { Placeholder } from "@pnp/spfx-controls-react/lib/Placeholder";
import { DisplayMode } from '@microsoft/sp-core-library';
import { TextField } from 'office-ui-fabric-react/lib/TextField';
import { SPService } from '../../../services/SPService';
import { Link, Selection, IRenderFunction, IDetailsHeaderProps, IDetailsColumnRenderTooltipProps } from 'office-ui-fabric-react';
import { WebPartTitle } from '@pnp/spfx-controls-react';
import { RenderImageOrLink } from '../../../components/RenderImageOrLink/RenderImageOrLink';
import { RenderProfilePicture } from '../../../components/RenderProfilePicture/RenderProfilePicture';
import { ExportListItemsToCSV } from '../../../components/DatatableExportToCSV/ExportItemsToCSV';
import { csvCellFormatter } from '../../../components/DatatableExportToCSV/ExportItemsToCSVFormatter';
import { IPropertyPaneDropdownOption } from '@microsoft/sp-property-pane';
import OrganizerView from './OrganizerView';
import { Utils } from './utilities';
import { useRef } from 'react';
import { filter } from 'lodash';


let tempArray={};
let subMenuItemsForChoiceColumnsObject={};
const gridStyles: Partial<IDetailsListStyles> = {
  root: {
    overflowX: "auto",
    selectors: {
      "& [role=grid]": {
        display: "flex",
        flexDirection: "column",
        alignItems: "normal",

      },
      ".ms-TextField": {
        padding: "0px 3px;"
      }
    }
  },
  headerWrapper: {
    flex: "0 0 auto",
    selectors: {
      "& [role=presentation]": {
        selectors: {
          "& [role=row]": {
            height: "102px;",
            selectors: {
              ".ms-DetailsHeader-cellIsCheck": {
                height: "82px;"
              }
            }
          }
        }
      }
    }
  },
  contentWrapper: {
    flex: "1 1 auto"
  }
};

const filterIcon: IIconProps = { iconName: 'Filter' };

let refreshWPAfterCancelRegByOrg: boolean = false;
let refreshWPAfterFilterChange: boolean = false;
let refreshWPAfterPast: boolean = false;
export default class AthenaDataTable extends React.Component<IAthenaDataTableProps, IAthenaDataTableState> {
  private _services: SPService = null;
  private _selection: Selection;
  private sortByField: string[];
  private checkboxref=React.createRef<HTMLInputElement>();
  private submenuRef=React.createRef<HTMLInputElement>();
  constructor(props: IAthenaDataTableProps) {
    super(props);
    this._selection = new Selection({
      onSelectionChanged: () => this.setState({ selectionDetails: this._getSelectionDetails() }),
    });
    this.state = {
      listItems: [],
      columns: [],
      groups: [],
      page: 1,
      searchText: '',
      rowsPerPage: 15,
      sortingFields: '',
      sortingGroupField: '',
      sortDirection: 'asc',
      contentType: '',
      pageOfItems: [],
      selectionDetails: this._getSelectionDetails(),
      openDialog: false,
      selectedItem: {},
      columnFilters: [],
      filteredItems: [],
      contextualMenuProps: null,
      subMenuItems:[],
      subMenuItemsForChoiceColumns:{},
      columnMultiSelectFilters:{},
      filterPredefinedChoiceclmnValues:{}
    };
    this._services = new SPService(this.props.context);
    this._onConfigure = this._onConfigure.bind(this);
    this.getSelectedListItems = this.getSelectedListItems.bind(this);
  }

  public openDialog(item) {
    return function () {
      this.setState({ selectedItem: item, openDialog: true });
    };
  }

  public closeDialog() {
    this.setState({ openDialog: false });
  }

  public componentDidMount() {
    this.getSelectedListItems();
  }

  private getUserProfileUrl = (loginName: string) => {
    return this._services.getUserProfileUrl(loginName);
  }

  public componentDidUpdate(prevProps: IAthenaDataTableProps) {
    if (prevProps.list !== this.props.list) {
      this.props.onChangeProperty("list");
    }
    else if (this.props.fields != prevProps.fields) {
      this.getSelectedListItems();
    }
    else if (refreshWPAfterCancelRegByOrg) {
      refreshWPAfterCancelRegByOrg = false;
      if (this.props.individualColumnFilter) {
        this.filterListItemsByColumnsFilter(this.state.listItems, this.state.columnFilters);
      }
    }
  }
  public async getSelectedListItemForModal(id) {
    let modalFields = this.props.modalFields || [];
    if (modalFields.length) {
      let items = await this._services.getListItemForModal(this.props.list, modalFields, this.props.webUrl, id);
      let data = modalFields.reduce((ob, f) => {
        if (f.key == "FileLeafRef") {
          ob[f.text] = this.formatColumnValue(items['FileRef'], "FileLeafRef");
        }
        else
          ob[f.text] = items[f.key] ? this.formatColumnValue(items[f.key], f.fieldType) : '-';
        return ob;
      }, {});

      this.setState({ selectedItem: data, openDialog: true });
    }

  }
  public async getSelectedListItems() {
    let fields = this.props.fields || [];
    if (fields.length) {
      let wpFilter: string = "";
      if (this.props.filterByToggle && this.props.filterByToggle.toString() === "true") {
        let lastOperator = null;
        let operator = null;
        let today: string = (new Date()).toISOString();
        today = `${today.substring(0, today.indexOf('T'))}T00:00:00Z`;
        if (this.props.filterByCollectionData !== undefined && this.props.filterByCollectionData.length > 0) {
          for (let i = 0; i < this.props.filterByCollectionData.length; i++) {
            operator = (this.props.filterByCollectionData[i].operator === undefined || this.props.filterByCollectionData[i].operator === null) ? " or " : this.props.filterByCollectionData[i].operator;
            lastOperator = (lastOperator === undefined || lastOperator === null) ? "" : lastOperator;
            if (this.props.filterByCollectionData[i].fieldType === "PeoplePerson") {
              wpFilter = wpFilter + lastOperator + this.props.filterByCollectionData[i].columnNameProperty + this.props.filterByCollectionData[i].condition + "'" + this.props.context.pageContext.user.email + "'";
            }
            else if (this.props.filterByCollectionData[i].fieldType === "Date") {
              wpFilter = wpFilter + lastOperator + this.props.filterByCollectionData[i].columnNameProperty + this.props.filterByCollectionData[i].condition + "datetime'" + today + "'";
            }
            else
              wpFilter = wpFilter + lastOperator + this.props.filterByCollectionData[i].columnNameProperty + this.props.filterByCollectionData[i].condition + "'" + this.props.filterByCollectionData[i].valueFilterCondition + "'";
            lastOperator = operator;
          }
        }

      }

      let listItems = await this._services.getListItems(this.props.list, fields, this.props.webUrl, this.props.enableOrganizerView, wpFilter, refreshWPAfterPast);
      /** Format list items for data grid */
      listItems = listItems && listItems.map(item => ({
        id: item.Id, ...fields.reduce((ob, f) => {
          if (f.key == "FileLeafRef") {
            ob[f.key] = this.formatColumnValue(item.FileRef, "FileLeafRef");
          }
          else
            ob[f.key] = item[f.key] ? this.formatColumnValue(item[f.key], f.fieldType) : '-';
          return ob;
        }, {})
      }));
      let groupedArray: any;
      if (this.props.conditionalFormattingData != null) {
        groupedArray = this.groupByKey(this.props.conditionalFormattingData, 'TitleField');
      }
      let dataGridColumns: IColumn[] = [...fields].map(f => ({
        key: f.key as string,
        name: f.text,
        fieldName: f.key as string,
        isResizable: true,
        //onColumnClick: this.props.sortBy && this.props.sortBy.filter(field => field === f.key).length ? this.handleSorting(f.key as string) : undefined,
        minWidth: 70,
        maxWidth: 200,
        headerClassName: styles.colHeader,
        isMultiline: true,
        data: groupedArray,
        filterAriaLabel: f.fieldType,
        columnActionsMode: ColumnActionsMode.hasDropdown,
        onColumnClick: this._onColumnClick,
        onColumnContextMenu: this._onColumnContextMenu,

      }));
      //-----------------------------------
      dataGridColumns.forEach(field=>{
        if(field.filterAriaLabel == "SP.FieldMultiChoice" || field.filterAriaLabel == "SP.FieldChoice"){

          let utility = new Utils(this.props.context);

          utility.getChoiceFieldPredefinedValues(this.props.webUrl,this.props.list,field.key)
          .then(predefinedValues=>{
            subMenuItemsForChoiceColumnsObject[field.key]=predefinedValues;
          });


        }
      });

      //-----------------------------------

      let dataGridGroup: IGroup[];
      if (this.props.enableGrouping && this.props.enableGrouping.toString() === "true") {
        this.setState({ sortingGroupField: this.props.groupBy });
        let filteredItems = this.sortGroupingItems(listItems);
        dataGridGroup = filteredItems
          .reduce((acc, cur) => {
            let sortField = this.state.sortingGroupField;
            let nameofField = cur[sortField];
            const group = {
              key: nameofField,
              name: `${nameofField}`,
              startIndex: 0,
              count: 1,
            };
            if (acc.length === 0) {
              acc.push(group);
              return acc;
            }
            else if (acc[acc.length - 1].key !== nameofField) {
              const { count, startIndex } = acc[acc.length - 1];
              acc.push({
                ...group,
                startIndex: count + startIndex,
              });
              return acc;
            }
            acc[acc.length - 1].count++;
            return acc;
          }, []);
      }

      this.setState({ listItems: listItems, filteredItems: listItems, columns: dataGridColumns, groups: dataGridGroup,subMenuItemsForChoiceColumns:subMenuItemsForChoiceColumnsObject,filterPredefinedChoiceclmnValues:subMenuItemsForChoiceColumnsObject });
    }
  }


  private _onColumnClick=(ev: React.MouseEvent<HTMLElement>, column: IColumn)=> {

    if (column.columnActionsMode !== ColumnActionsMode.disabled) {
      this.setState({
        contextualMenuProps: this._getContextualMenuProps(ev, column)
      });
    }
  }

  private _onColumnContextMenu(column: IColumn, ev: React.MouseEvent<HTMLElement>) {

    if (column.columnActionsMode !== ColumnActionsMode.disabled) {
      this.setState({
        contextualMenuProps: this._getContextualMenuProps(ev, column)
      });
    }
  }
  private _getContextualMenuProps=(ev: React.MouseEvent<HTMLElement>, column: IColumn): IContextualMenuProps=> {

    let utility = new Utils(this.props.context);
    let items: IContextualMenuItem[] = utility.GetSortingMenuItems(column, this.handleSorting);

    if (this.isFilterable(column.key)) {
      items.push({
        key: 'filterBy',
        name: 'Filter by ',// + column.name,
        canCheck: true,
        checked: column.isFiltered,
        onClick:()=>{this._GetColumnFilterValues(ev,column);}
       /* subMenuProps: {

          items:this._GetFilterValues(column)
        }*/
      });
    }

    return {
      items: items,
      target: ev.currentTarget as HTMLElement,
      directionalHint: DirectionalHint.bottomLeftEdge,
      gapSpace: 10,
      isBeakVisible: true,

      onDismiss: this._onContextualMenuDismissed,
     // onDismiss:()=>{}


    };
  }


  private _onContextualMenuDismissed=(ev)=> {

    this.setState({
      contextualMenuProps: null//,isPanelOpen:true
    });
  }
  /**private _onSortColumn(column: IColumn, isSortedDescending: boolean) {
  column = _.find(this.state.columns, c => c.fieldName === column.fieldName);
    column.isSortedDescending = isSortedDescending;
    column.isSorted = true;

    //reset the other columns
    let modifeidColumns: IColumn[] = this.state.columns;
    _.map(modifeidColumns, (c: IColumn) => {
      if (c.fieldName != column.fieldName) {
        c.isSorted = false;
        c.isSortedDescending = false;
      }
    });

    let modifiedDocs: any = this.state.displayedDocuments;

    modifiedDocs = _.orderBy(
      modifiedDocs,
      [(document) => {
        console.log(document[column.fieldName]);
        console.log(typeof (document[column.fieldName]));

        if (column.data == Number) {
          if (document[column.fieldName]) {
            return parseInt(document[column.fieldName]);
          }
          return 0;
        }
        if (column.data == Date) {
          if (document[column.fieldName]) {

            return new Date(document[column.fieldName]);
          }
          return new Date(0);
        }

        return document[column.fieldName];
      }],
      [column.isSortedDescending ? "desc" : "asc"]);

    this.setState({
      displayedDocuments: modifiedDocs,
      showResetFilters: true,
      columns: modifeidColumns
    });
  }*/
  private _GetColumnFilterValues =(ev: React.MouseEvent<HTMLElement>, column: IColumn)=>{

    console.log(this.state.filterPredefinedChoiceclmnValues);
    if(column.filterAriaLabel == "SP.FieldMultiChoice" || column.filterAriaLabel == "SP.FieldChoice"){
      this.setState({subMenuItems:this.state.subMenuItemsForChoiceColumns[column.key],contextualMenuProps: null,isPanelOpen:true,filterPredefinedChoiceclmnValues:this.state.filterPredefinedChoiceclmnValues});
    }

  }
 /* private _GetFilterValues =(ev: React.MouseEvent<HTMLElement>, column: IColumn)=>{//=(column: IColumn): IContextualMenuItem[]=> {


    let utility = new Utils(this.props.context);
    console.log(column);
    let filters = utility.GetFilterValues(column, this.state.listItems, this.ClickFilter);
    this.setState({subMenuItems:filters,contextualMenuProps: null,isPanelOpen:true});
    //return filters;
  }*/

 /* public ClickFilter=(ev?: React.MouseEvent<HTMLElement>, item?: IContextualMenuItem): void=> {

    //ev && ev.preventDefault();

    if (item) {
      let columns = this.state.columns;

      columns.filter(matchColumn => matchColumn.key === item.data)
        .forEach((filteredColumn: IColumn) => {
          filteredColumn.isFiltered = true;
        });

      let documents = this.state.filteredItems;
      let newDocs = [];
      if (item.data != "Tags") {
        newDocs = documents.filter(matchDoc => matchDoc[item.data] === item.key);
      }
      else {
        for (let i = 0; i < documents.length; i++) {
          let itemValue: string = documents[i][item.data];
          if (itemValue.indexOf(item.key) > -1) {
            newDocs.push(documents[i]);
          }
        }
      item.isChecked=!item.isChecked;
            }
      this.setState({ filteredItems: newDocs });
    }
  }*/

  // one approach of how to control where to have filter menu
  private isFilterable(columnKey: string): boolean {
    return columnKey != "Name";
  }
  public groupByKey(array, key) {
    return array
      .reduce((hash, obj) => {
        if (obj[key] === undefined) return hash;
        return Object.assign(hash, { [obj[key]]: (hash[obj[key]] || []).concat(obj) });
      }, {});
  }

  private _onConfigure() {
    this.props.context.propertyPane.open();
  }

  public formatColumnValue(value: any, type: string, fromcolumnfilter?: boolean) {
    if (!value) {
      return value;
    }
    switch (type) {
      case 'SP.FieldDateTime':
        value = new Date(value).toLocaleString("en-IN", { timeZone: "UTC" });
        break;
      case 'SP.FieldMultiChoice':
        value = (value instanceof Array) ? value.join() : value;
        break;
      case 'SP.Taxonomy.TaxonomyField':
        value = value['Label'];
        break;
      case 'SP.FieldLookup':
        value = value['Title'];
        break;
      case 'SP.FieldUser':
        if (fromcolumnfilter) {
          value = value.props.displayName;
        }
        else {
          let loginName = value['Name'];
          let userName = value['Title'];
          value = <RenderProfilePicture loginName={loginName} displayName={userName} getUserProfileUrl={() => this.getUserProfileUrl(loginName)}  ></RenderProfilePicture>;
        }
        break;
      case 'SP.FieldMultiLineText':
        value = <div dangerouslySetInnerHTML={{ __html: value }}></div>;
        break;
      case 'SP.FieldText':
        value = value;
        break;
      case 'SP.FieldComputed':
        value = value;
        break;
      case 'FileLeafRef':
        let docName = value.split('/')[value.split('/').length - 1];
        value = <RenderImageOrLink url={value} description={docName} ></RenderImageOrLink>;
        break;
      case 'SP.FieldUrl':
        let url = value['Url'];
        let description = value['Description'];
        value = <RenderImageOrLink url={url} description={description}></RenderImageOrLink>;
        break;
      case 'SP.FieldLocation':
        value = JSON.parse(value).DisplayName;
        break;
      default:
        break;
    }
    return value;
  }

  private handlePaginationChange(pageNo: number, rowsPerPage: number) {
    this.setState({ page: pageNo, rowsPerPage: rowsPerPage });
  }

  public handleSearch(event: React.ChangeEvent<HTMLInputElement>) {
    this.setState({ searchText: event.target.value });
  }

  public filterListItems() {
    let { searchBy, enableSorting } = this.props;
    let { sortingFields, filteredItems, searchText } = this.state;
    if (filteredItems && filteredItems.length > 0) {
      if (searchText) {
        if (searchBy) {
          filteredItems = filteredItems && filteredItems.length && filteredItems.filter(l => searchBy.some(field => {
            if (field === 'FileLeafRef')
              return (l[field].props.description && l[field].props.description.toString().toLowerCase().includes(searchText.toLowerCase()));
            else if (l[field].props != null && l[field].props != undefined) {
              if (l[field].props.displayName && l[field].props.displayName.toString().toLowerCase().includes(searchText.toLowerCase())) {
                return (l[field].props.displayName && l[field].props.displayName.toString().toLowerCase().includes(searchText.toLowerCase()));
              }
            }
            else
              return (l[field] && l[field].toString().toLowerCase().includes(searchText.toLowerCase()));
          }));
        }
      }
    }
    if (enableSorting && sortingFields) {
      filteredItems = this.sortListItems(filteredItems);
    }
    return filteredItems;
  }

  private sortListItems(listItems: any[]) {
    const { sortingFields, sortDirection } = this.state;
    const isAsc = sortDirection === 'asc' ? 1 : -1;
    let sortFieldDetails = this.props.fields.filter(f => f.key === sortingFields)[0];
    let sortFn: (a, b) => number;
    switch (sortFieldDetails.fieldType) {
      case 'SP.FieldDateTime':
        sortFn = (a, b) => ((new Date(a[sortingFields]).getTime() > new Date(b[sortingFields]).getTime()) ? 1 : -1) * isAsc;
        break;
      case 'SP.FieldNumber':
        sortFn = (a, b) => ((a[sortingFields] > b[sortingFields]) ? 1 : -1) * isAsc;
        break;
      case 'SP.Field':
        sortFn = (a, b) => ((a[sortingFields] > b[sortingFields]) ? 1 : -1) * isAsc;
        break;
      default:
        sortFn = (a, b) => ((a[sortingFields].localeCompare(b[sortingFields], undefined, { sensitivity: 'base' }))) * isAsc;
        break;
    }
    listItems.sort(sortFn);
    return listItems;
  }

  private sortGroupingItems(listItems: any[]) {
    const { sortingGroupField, sortDirection } = this.state;
    const isAsc = sortDirection === 'asc' ? 1 : -1;
    let sortFieldDetails = this.props.fields.filter(f => f.key === sortingGroupField)[0];
    let sortFn: (a, b) => number;
    switch (sortFieldDetails.fieldType) {
      case 'SP.FieldDateTime':
        sortFn = (a, b) => ((new Date(a[sortingGroupField]).getTime() > new Date(b[sortingGroupField]).getTime()) ? 1 : -1) * isAsc;
        break;
      case 'SP.FieldNumber':
        sortFn = (a, b) => ((a[sortingGroupField] > b[sortingGroupField]) ? 1 : -1) * isAsc;
        break;
      case 'SP.Field':
        sortFn = (a, b) => ((a[sortingGroupField] > b[sortingGroupField]) ? 1 : -1) * isAsc;
        break;
      default:
        sortFn = (a, b) => ((a[sortingGroupField].localeCompare(b[sortingGroupField], undefined, { sensitivity: 'base' }))) * isAsc;
        break;
    }
    listItems.sort(sortFn);
    return listItems;
  }


  private paginateFn = (filterItem: any[]) => {
    let { rowsPerPage, page } = this.state;
    return (rowsPerPage > 0
      ? filterItem.slice((page - 1) * rowsPerPage, (page - 1) * rowsPerPage + rowsPerPage)
      : filterItem
    );
  }

  private handleSorting = (column:IColumn, sorDirection:string, property?: string) =>/* (event: React.MouseEvent<unknown>, column: IColumn) =>*/ {
    property = column.key;
   // let { sortingFields, sortDirection } = this.state;
   let { sortingFields } = this.state;
    const isAsc =/* sortingFields && sortingFields === property && */sorDirection == 'Asc';
    let updateColumns = this.state.columns.map(c => {
      return c.key === property ? { ...c, isSorted: true, isSortedDescending: (isAsc ? false : true) } : { ...c, isSorted: false, isSortedDescending: true };
    });
    this.setState({ sortDirection: (isAsc ? 'asc' : 'desc'), sortingFields: property, columns: updateColumns });
  }

  private _onRenderDetailsHeader: IRenderFunction<IDetailsHeaderProps> = (detailsHeaderProps: IDetailsHeaderProps, defaultRender) => {
    if (this.props.individualColumnFilter) {
      let onRenderColumnHeader: IRenderFunction<IDetailsColumnRenderTooltipProps> = tooltipHostProps => {
        let column = tooltipHostProps.column;

        if (column === undefined) {
          return (
            <div className={tooltipHostProps.hostClassName}>
              <span>{tooltipHostProps.children}</span>
            </div>
          );
        }
        else {
          let filterCol: IColumnFilter = this.state.columnFilters.find(colFilter => colFilter.columnName == column.key);
          return (
            <>
              <span>{tooltipHostProps.children}</span>
              <SearchBox placeholder="Filter" iconProps={filterIcon} value={filterCol ? filterCol.filterToApply : ""}
                  onChange={(ev, value) => this.filterColumnListItems(column.key, value, column.filterAriaLabel)} onClear={e => this.filterColumnListItems(column.key, "", "SP.FieldText")} />
            </>);
        }
      };

      return (<DetailsHeader
        {...detailsHeaderProps}
        onRenderColumnHeaderTooltip={onRenderColumnHeader} />
      );
    }
    else {
      return <DetailsHeader
        {...detailsHeaderProps}
        layoutMode={DetailsListLayoutMode.justified}
        styles={{ root: { backgroundColor: 'transparent' } }}
      />;
    }
  }

  public filterColumnListItems = (propertyName: string, propertyValue: string, columnType) => {
    try {
      let isNewFilter: boolean = true;
      let clearFilter: boolean = false;
      let isMoreRestricted: boolean = false;
      let newFitlers: IColumnFilter[] = this.state.columnFilters.filter(filterValue => {
        if (filterValue.columnName === propertyName) {
          isMoreRestricted = filterValue.filterToApply.length < propertyValue.length;
          filterValue.filterToApply = propertyValue;
          isNewFilter = false;

        }
        if (filterValue.filterToApply && filterValue.filterToApply.length > 0) { //Remove empty filters
          return filterValue;
        }
        else {
          clearFilter = true;
        }
      });

      if (isNewFilter) newFitlers.push({ columnName: propertyName, filterToApply: propertyValue, columnType });

      let itemsToRefine = clearFilter ? this.state.listItems : (isMoreRestricted ? this.state.filteredItems : this.state.listItems);
      this.filterListItemsByColumnsFilter(itemsToRefine, newFitlers);
    }
    catch (error) {
      console.error("error - filterColumnListItems");
    }
  }

  public filterListItemsByColumnsFilter = (itemsToRefine: any[], newFilters: IColumnFilter[], isFromClearFilter?: boolean) => {

    if (this.props.individualColumnFilter) {
      let newItems: Array<any> = [];
      itemsToRefine.map(item => {
        let itemFounded: boolean = true;
        newFilters.map(filternew => {
          let value: any;
          if (item[filternew.columnName].props != null) {
            value = this.formatColumnValue(item[filternew.columnName], filternew.columnType, true);
          }
          else {
            value = this.formatColumnValue(item[filternew.columnName], filternew.columnType);
          }
          if (value == undefined || value == "" || value.toString().toLowerCase().indexOf(filternew.filterToApply.toLowerCase()) < 0) {
            itemFounded = false;
          }
        });
        if (itemFounded) newItems.push(item);
      });

      this.setNewFilterState(newItems, newFilters);
    }
    else {
      this.setNewFilterState(itemsToRefine, newFilters);
    }
  }
  private setNewFilterState(items: any[], columnFilters: IColumnFilter[]) {
    this.setState({ filteredItems: items, columnFilters });
  }
  private _getSelectionDetails(): string {
    const selectionCount = this._selection.getSelectedCount();
    switch (selectionCount) {
      case 0:
        return strings.NoItemsSelectedText;
      case 1:
        refreshWPAfterCancelRegByOrg = false;
        return strings.ItemSelectedText + (this._selection.getSelection()[0]);
      default:
        return `${selectionCount}`;
    }
  }

  private _onItemInvoked = (column, props) => {
    this.getSelectedListItemForModal(column.id);
  }
  public callBackFromOrganizerView = (v) => {
    if (v == "CancelledRegistration") {
      refreshWPAfterCancelRegByOrg = true;
      this.getSelectedListItems();
    }
    else if (v == "FutureEventsRegistration") {
      refreshWPAfterPast = false;
      this.getSelectedListItems();

    }
    else if (v == "PastEventsRegistration") {
      refreshWPAfterPast = true;
      this.getSelectedListItems();
    }
  }
  private _onRenderItemColumn(item: any, index: number, column: IColumn): JSX.Element {
    if (column.fieldName === 'Title' || column.fieldName === 'LinkTitle') {
      return <Link data-selection-invoke={true} style={{ color: 'blue' }} >{item[column.fieldName]}</Link>;
    }
    if (column.data != null) {
      let arrayChioces = column.data[column.fieldName];
      let colorBackground, colorFont;
      let colValues=[];
      if (arrayChioces != null) {
          let colValueFormat=[];
          colValues= item[column.fieldName].split(/[,]+/);
          colValues.forEach(value=>{
            arrayChioces.forEach(element => {
              if (value === element.OptionsField) {
                colorBackground = element.Backgroundcolor;
                colorFont = element.fontcolor;
              }
            });
            colValueFormat.push( <div className={styles.columnCustom} style={{ backgroundColor: colorBackground }}><span style={{ color: colorFont }}>{value}</span></div>);
            colorBackground ='#';
            colorFont='#';

          });

          return  (<div>{colValueFormat}</div>);
        }

    }
    return item[column.fieldName];
  }
  private exportDataFormatter(fields: Array<IPropertyPaneDropdownOption & { fieldType: string }>, listItems: any[], cellFormatterFn: (value: any, type: string) => any) {
    return listItems && listItems.map(item => ({
      ...fields.reduce((ob, f) => {
        ob[f.text] = item[f.key] ? cellFormatterFn(item[f.key], f.fieldType) : '-';
        return ob;
      }, {})
    }));
  }

  public ClickMultiFilter=()=>{


    let newColumnMultiFilters={};
    let collectedKeys={};
    let tempstate      =this.state.columnMultiSelectFilters;
    let eleExistsForFilter:boolean=false;
    let updatedChoiceColumnKeyValues=[];
    for (let key in tempArray) {
      if (tempArray.hasOwnProperty(key)) {
        console.log(`Key: ${key}`);

        /** Get the array associated with the key */
        const array = tempArray[key];

        array.forEach(eachobj=>{

          /*this.state.subMenuItemsForChoiceColumns[key].forEach((obj,index)=>{
                    if(obj.key===eachobj.key)
                    {

                     obj.isChecked=eachobj.isChecked;
                     if(newColumnMultiFilters[key]){
                      newColumnMultiFilters[key].push(eachobj.name);
                     }
                     else{
                      newColumnMultiFilters[key]=[];
                      newColumnMultiFilters[key].push(eachobj.name);
                     }
                    }

                  });
                  */
                   updatedChoiceColumnKeyValues=
                    this.state.subMenuItemsForChoiceColumns[key].map(obj=>{
                      if(obj.key===eachobj.key){

                        if(newColumnMultiFilters[key]){
                          newColumnMultiFilters[key].push(eachobj.name);
                        }
                        else{
                          newColumnMultiFilters[key]=[];
                          newColumnMultiFilters[key].push(eachobj.name);
                        }

                        return {...obj,isChecked:eachobj.isChecked};
                      }
                      else {
                        return obj;
                      }
                    });
                    this.setState({subMenuItemsForChoiceColumns:{...this.state.subMenuItemsForChoiceColumns,[key]:updatedChoiceColumnKeyValues}});


                  if(eachobj.isChecked==true){
                    if(collectedKeys[key]){
                      collectedKeys[key].push(eachobj.key);

                    }
                    else{
                      collectedKeys[key]=[];
                      collectedKeys[key].push(eachobj.key);
                    }
                    eleExistsForFilter=true;
                  }

        });
        console.log( this.state.filterPredefinedChoiceclmnValues );
        debugger;
          /* this.state.subMenuItemsForChoiceColumns[key].forEach(element => {
              if(element.isChecked==true){
                if(collectedKeys[key]){
                  collectedKeys[key].push(element.key);

                }
                else{
                  collectedKeys[key]=[];
                  collectedKeys[key].push(element.key);
                }
                eleExistsForFilter=true;
              }

            });*/
        collectedKeys[key]=eleExistsForFilter?collectedKeys[key]:[];
      }

      if(tempstate[key])
        {
          tempstate={...tempstate,[key]:collectedKeys[key]};
        }
        else{
          tempstate[key]=[];
          tempstate={...tempstate,[key]:collectedKeys[key]};
        }
    }
    tempArray={};
    console.log( this.state.filterPredefinedChoiceclmnValues);
debugger;
    this.multiSelectFilterApply(this.state.listItems,tempstate);

  }
  public multiSelectFilterApply=(products, filters)=>{
    /*let newdrilledItems=[];
    let itemFound:boolean=true;
    itemstodril.map(item=>{
      multiselectfilters.map(multiFilter=>{
        if(item[multiFilter.data]==multiFilter.name){
          newdrilledItems.push(item);
        }
      });
    });*/

    let newdrilledItems=[];
    const filterKeys = Object.keys(filters);
    newdrilledItems=products.filter(product => {
      return filterKeys.every(key => {
        if (!filters[key].length) return true;
        let splitValues=product[key].split(/[,]+/);
        if (Array.isArray(splitValues) && splitValues.length>1) {
         //return product[key].some(keyEle => filters[key].includes(keyEle));
         return splitValues.some(keyEle => filters[key].includes(keyEle));
        }
        return filters[key].includes(product[key]);
      });
    });

     let applyFilterIconToColumns=this.state.columns.map(c=>{
    let exists = filterKeys.some(key=>{
      return (key.includes(c.key) && filters[key].length>0);
    }) ;

     return exists?{ ...c,isFiltered:true}:{...c,isFiltered:false};

     });
console.log(newdrilledItems);

  this.setState({isPanelOpen:false,filteredItems:newdrilledItems,columnMultiSelectFilters:filters,columns:applyFilterIconToColumns});
  }

/*public clearColumnMultiSelectFilters=(ColumnKeyToClear)=>{
  tempArray[ColumnKeyToClear]=this.state.subMenuItems.map(i=>{
    return {...i,isChecked:false};
  });
  this.setState({subMenuItems:tempArray[ColumnKeyToClear],isPanelOpen:true});
}*/
public _onResetFiltersClicked=()=>{
  let columnsReset=this.state.columns.map(c=>{
   return {...c,isFiltered:false};
  });
  console.log(this.state.filterPredefinedChoiceclmnValues);
  this.setState({columns:columnsReset,filteredItems:this.state.listItems,subMenuItemsForChoiceColumns:this.state.filterPredefinedChoiceclmnValues});



}

  public render(): React.ReactElement<IAthenaDataTableProps> {

    let filteredItems = [];
    filteredItems = this.filterListItems();
    let { list, fields, enablePagination, displayMode, enableSearching, title } = this.props;
    let { columns, groups } = this.state;
    let filteredPageItems = enablePagination ? this.paginateFn(filteredItems) : filteredItems;



    return (
      <div className={styles.athenaDataTable}>
        {

          this.props.list == "" || this.props.list == undefined ?
            <Placeholder
              iconName='Edit'
              iconText={strings.ConfigureIconText}
              description={strings.ConfigureWebpartDescription}
              buttonLabel={strings.ConfigureWebpartButtonLabel}
              hideButton={displayMode === DisplayMode.Read}
              onConfigure={this._onConfigure} /> : <><>

                {list && fields && fields.length ?
                  <div>
                    <div className="ms-Grid-row">
                      <div className={`ms-Grid-col ms-sm12 ms-xl12`}>
                        <WebPartTitle
                          title={title}
                          displayMode={DisplayMode.Read}
                          updateProperty={() => { }}>
                        </WebPartTitle>

                      </div>
                      <div className={`ms-Grid-col ms-sm12 ms-xl2`} style={{ marginTop: "10px" }}>
                        {(this.props.enableOrganizerView && this.props.enableDownloadAsCSV)
                          ? <ExportListItemsToCSV
                            columnHeader={columns.map(c => c.name)}
                            listName={list}
                            description={title}
                            dataSource={() => this.exportDataFormatter(fields, filteredItems, csvCellFormatter)}
                          /> : <></>}
                      </div>
                    </div>
                    <div className="ms-Grid-row">
                      <div className={`ms-Grid-col ms-sm12`}>
                        {this.props.enableOrganizerView &&
                          <OrganizerView
                            listName={list}
                            webUrl={this.props.webUrl}
                            selectedItem={this._selection.getSelection()[0]}
                            context={this.props.context}
                            callback={this.callBackFromOrganizerView}
                          />
                        }

                      </div>
                      <div className="ms-Grid-row">
                      <div className={`ms-Grid-col ms-sm12`}>
                          <i className="ms-Icon ms-Icon--ClearFilter"
                          aria-hidden="false"
                          role="button"
                          onClick={this._onResetFiltersClicked}
                          style={{ minWidth: '250px',float: 'right'}} >
                           </i>
                        </div>
                      </div>

                      <div className={`ms-Grid-col ms-sm12 ms-xl6`} style={{ marginTop: "10px" }}>
                        {enableSearching ?
                          <TextField
                            onChange={this.handleSearch.bind(this)}
                            placeholder="Search"
                            className={styles.txtSearchBox}
                          />
                          : <></>}
                      </div>
                    </div>
                    <div className="ms-Grid-row">
                      <div className={`ms-Grid-col ms-sm12 ms-xl12`}>
                        <div id="generateTable" >
                          {filteredPageItems.length >= 0 && (
                            this.props.enableOrganizerView ?
                              (
                                <>
                                  <DetailsList
                                    items={filteredPageItems}
                                    columns={columns}
                                    selectionMode={SelectionMode.single}
                                    layoutMode={DetailsListLayoutMode.fixedColumns}
                                    isHeaderVisible={true}
                                    onItemInvoked={this._onItemInvoked}
                                    onRenderDetailsHeader={(detailsHeaderProps) => this._onRenderDetailsHeader(detailsHeaderProps)}
                                    selection={this._selection}
                                    setKey="set"
                                    onRenderItemColumn={this._onRenderItemColumn}
                                    ariaLabelForSelectionColumn='Toggle selection'
                                    ariaLabelForSelectAllCheckbox='Toggle selection for all items'
                                    styles={this.props.individualColumnFilter ? gridStyles : {}}
                                    groups={groups}
                                  />
                                   <ContextualMenu {...this.state.contextualMenuProps} />
                                  {!filteredPageItems.length &&
                                    <Stack horizontalAlign='center'>
                                      <label>{strings.NoItem}</label>
                                    </Stack>
                                  }
                                </>

                              ) : (
                                <>
                                  <DetailsList
                                    items={filteredPageItems}
                                    columns={columns}
                                    groups={groups}
                                    selectionMode={SelectionMode.none}
                                    layoutMode={DetailsListLayoutMode.fixedColumns}
                                    isHeaderVisible={true}
                                    onItemInvoked={this._onItemInvoked}
                                    onRenderDetailsHeader={(detailsHeaderProps) => this._onRenderDetailsHeader(detailsHeaderProps)}
                                    selection={this._selection}
                                    setKey="set"
                                    onRenderItemColumn={this._onRenderItemColumn}
                                    styles={this.props.individualColumnFilter ? gridStyles : {}}
                                  />
                                   <ContextualMenu {...this.state.contextualMenuProps} />
                                <Panel
                                  isOpen={this.state.isPanelOpen}
                                  onDismiss={() => this.setState({isPanelOpen:false})} // Close the panel when it's dismissed
                                  headerText="Submenu Panel"
                                  closeButtonAriaLabel="Close"
                                  isLightDismiss
                                >

                                  <Stack tokens={{ childrenGap: 10 }}>

                                    {this.state.subMenuItems.map((item) => (

                                   <Checkbox  label={item.key}
                                   defaultChecked={item.isChecked==undefined?false:item.isChecked}
                                   componentRef={this.checkboxref}
                                   onChange={(ev,checked)=>{
                                      let keyexists=tempArray[item.data]?true:false;


                                     if(keyexists){
                                      if(checked){

                                        tempArray[item.data].push({ ...item, isChecked: checked });}
                                        else{
                                          tempArray[item.data].push({ ...item, isChecked: checked });
                                        }
                                     }
                                     else{
                                      tempArray[item.data]=[];
                                      tempArray[item.data].push({...item,isChecked: checked});
                                     }
                                     checked=!this.checkboxref.current.checked;

                                  }}
                                     />


                                   ))}




                                    <PrimaryButton text="Apply" onClick={this.ClickMultiFilter}/>

                                  </Stack>
                                </Panel>
                                  {!filteredPageItems.length &&
                                    <Stack horizontalAlign='center'>
                                      <label>{strings.NoItem}</label>
                                    </Stack>
                                  }
                                </>
                              )
                          )

                          }
                          <div>
                            {this.props.enablePagination ?
                              <DatatablePagination
                                currentPage={this.state.page}
                                totalItems={filteredItems.length}
                                onChange={this.handlePaginationChange.bind(this)}
                              />
                              : <></>}
                          </div>
                        </div>
                      </div>

                    </div>
                    {this.state.openDialog ?
                      <DetailsDialog
                        open={this.state.openDialog}
                        item={this.state.selectedItem}
                        onClose={this.closeDialog.bind(this)}
                      >
                      </DetailsDialog>
                      : <></>
                    }

                  </div> : <MessageBar>
                    {strings.ListFieldValidation}
                  </MessageBar>}</>
            </>
        }
      </div >
    );
  }
}