import * as React from 'react';
import styles from './AthenaDataTable.module.scss';
import { IAthenaDataTableProps } from './IAthenaDataTableProps';
import { IAthenaDataTableState, IColumnFilter } from './IAthenaDataTableState';
import { DetailsDialog } from '../../../components/Dialog/DetailsDialog';
import { Checkbox, ColumnActionsMode, ContextualMenu, DetailsHeader, DetailsList, DetailsListLayoutMode, DialogType, DirectionalHint, IColumn, IContextualMenuItem, IContextualMenuProps, IDetailsListStyles, IGroup, IIconProps, MessageBar, Panel, PrimaryButton, SearchBox, SelectionMode, Stack } from '@fluentui/react';
import * as strings from 'AthenaDataTableWebPartStrings';
import { DatatablePagination } from '../../../components/DatatablePagination/DatatablePagination';
import { Placeholder } from "@pnp/spfx-controls-react/lib/Placeholder";
import { DisplayMode } from '@microsoft/sp-core-library';
import { TextField } from '@fluentui/react/lib/TextField';
import { SPService } from '../../../services/SPService';
import { Link, Selection, IRenderFunction, IDetailsHeaderProps, IDetailsColumnRenderTooltipProps } from '@fluentui/react';
import { WebPartTitle } from '@pnp/spfx-controls-react';
import { RenderImageOrLink } from '../../../components/RenderImageOrLink/RenderImageOrLink';
import { RenderProfilePicture } from '../../../components/RenderProfilePicture/RenderProfilePicture';
import { ExportListItemsToCSV } from '../../../components/DatatableExportToCSV/ExportItemsToCSV';
import { csvCellFormatter } from '../../../components/DatatableExportToCSV/ExportItemsToCSVFormatter';
import { IPropertyPaneDropdownOption } from '@microsoft/sp-property-pane';
import OrganizerView from './OrganizerView';
import { DataTableUtilities } from './DataTableUtilities';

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

const searchIcon: IIconProps = { iconName: 'Search' };

let refreshWPAfterCancelRegByOrg: boolean = false;
let refreshWPAfterFilterChange: boolean = false;
let refreshWPAfterPast: boolean = false;
let clmMultiSelectFilterValuesObject={};
let collectedItemsFromPanel={};

export default class AthenaDataTable extends React.Component<IAthenaDataTableProps, IAthenaDataTableState> {
  private _services: SPService = null;
  private _dataTableUtilitiesServices: DataTableUtilities = null;
  private _selection: Selection;
  private checkboxref=React.createRef<HTMLInputElement>();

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
      columnMultiSelectFilterMenu: null,
      columnMultiSelectFilterValues:{},
      columnMultiSelectFilterPanelItems:[],
      columnMultiSelectFilters:{},
      columnMultiSelectFilterPredefinedValues:{}
    };
    this._services = new SPService(this.props.context);
    this._dataTableUtilitiesServices = new DataTableUtilities(this.props.context);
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
        onColumnClick: this._onColumnClick,
        minWidth: 70,
        maxWidth: 200,
        headerClassName: styles.colHeader,
        isMultiline: true,
        data: groupedArray,
        filterAriaLabel: f.fieldType,
        /**If columnfilter enabled, column header has dropdown
         * otherwise column header is clickable
          */
        columnActionsMode:this.props.enableColumnFilter?ColumnActionsMode.hasDropdown:ColumnActionsMode.clickable
      }));

      if (this.props.enableColumnFilter) {
        dataGridColumns.forEach(field => {
          if (field.filterAriaLabel == "SP.FieldMultiChoice" || field.filterAriaLabel == "SP.FieldChoice") {
            this._dataTableUtilitiesServices.getChoiceFieldPredefinedValues(this.props.webUrl, this.props.list, field.key)
              .then(predefinedValues => {
                clmMultiSelectFilterValuesObject[field.key] = predefinedValues.sort((a, b) => (a.data > b.data) ? 1 : -1);
              });
          }
        });
      }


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

      this.setState({
        listItems: listItems,
        filteredItems: listItems,
        columns: dataGridColumns,
        groups: dataGridGroup,
        columnMultiSelectFilterValues:clmMultiSelectFilterValuesObject,
        columnMultiSelectFilterPredefinedValues:clmMultiSelectFilterValuesObject});
    }
  }

  private _onColumnClick = (ev: React.MouseEvent<HTMLElement>, column: IColumn) => {

    if (column.columnActionsMode == ColumnActionsMode.hasDropdown) {
      this.setState({
        columnMultiSelectFilterMenu: this._getClmnMultiSelectFilterMenu(ev, column)
      });
    }
    if (column.columnActionsMode == ColumnActionsMode.clickable) {
      return this.props.sortBy && this.props.sortBy.filter(field => field === column.key).length ? this.handleSorting(column) : undefined;
    }
  }

  private _getClmnMultiSelectFilterMenu=(ev: React.MouseEvent<HTMLElement>, column: IColumn): IContextualMenuProps=> {

    let menuitems: IContextualMenuItem[] = this._dataTableUtilitiesServices.GetSortingMenuItems(column, this.handleSorting);

    if (this.isFilterable(column.filterAriaLabel)) {
      menuitems.push({
        key: 'filterBy',
        name: 'Filter by ',
        canCheck: true,
        checked: column.isFiltered,
        onClick:()=>{this._GetColumnFilterValuesForPanel(ev,column);}
      });
    }

    return {
      items: menuitems,
      target: ev.currentTarget as HTMLElement,
      directionalHint: DirectionalHint.bottomLeftEdge,
      gapSpace: 10,
      isBeakVisible: true,
      onDismiss: this._onContextualMenuDismissed,
    };
  }
/**
 * @param columnKey
 * @returns true for multichoice and choice columns other false
 */
  private isFilterable(columnKey: string): boolean {
    return (columnKey == "SP.FieldMultiChoice" || columnKey == "SP.FieldChoice");
  }

  private _onContextualMenuDismissed=(ev)=> {
    this.setState({
      columnMultiSelectFilterMenu: null
    });
  }
  /**
   * @param ev
   * @param column column data for fetching choice column predefinedvalues
   */
  private _GetColumnFilterValuesForPanel =(ev: React.MouseEvent<HTMLElement>, column: IColumn)=>{
    if(column.filterAriaLabel == "SP.FieldMultiChoice" || column.filterAriaLabel == "SP.FieldChoice"){
      this.setState({
        columnMultiSelectFilterPanelItems:this.state.columnMultiSelectFilterValues[column.key],
        columnMultiSelectFilterMenu: null,
        isPanelOpen:true
      });
    }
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

  /**
   * column level multi select filter
   * collect all filters
   */
  public onApplyColumnMultiSelectFilter = () => {

    let collectedData = {};
    let tempColumnCollectedFilters = this.state.columnMultiSelectFilters;
    let eleExistsForFilter: boolean = false;
    let updatedclmnMultiSelectFilterValues = [];
    for (let key in collectedItemsFromPanel) {
      if (collectedItemsFromPanel.hasOwnProperty(key)) {
        /** Get the array associated with the key */
        const collectedItemsArray = collectedItemsFromPanel[key];
        updatedclmnMultiSelectFilterValues = this.state.columnMultiSelectFilterValues[key];
        collectedItemsArray.forEach(CIAobj => {
          updatedclmnMultiSelectFilterValues =
            updatedclmnMultiSelectFilterValues.map(UCobj => {
              if (UCobj.data === CIAobj.data) {
                return { ...UCobj, isChecked: CIAobj.isChecked };
              }
              else {
                return UCobj;
              }
            });

        });

        this.setState({
          columnMultiSelectFilterValues: { ...this.state.columnMultiSelectFilterValues, [key]: updatedclmnMultiSelectFilterValues }
        });
        updatedclmnMultiSelectFilterValues.forEach(element => {
          if (element.isChecked == true) {
            if (collectedData[key]) {
              collectedData[key].push(element.data);

            }
            else {
              collectedData[key] = [];
              collectedData[key].push(element.data);
            }
            eleExistsForFilter = true;
          }

        });
        collectedData[key] = eleExistsForFilter ? collectedData[key] : [];
      }

      if (tempColumnCollectedFilters[key]) {
        tempColumnCollectedFilters = { ...tempColumnCollectedFilters, [key]: collectedData[key] };
      }
      else {
        tempColumnCollectedFilters[key] = [];
        tempColumnCollectedFilters = { ...tempColumnCollectedFilters, [key]: collectedData[key] };
      }
    }
    collectedItemsFromPanel = {};

    this.executeMultiSelectFilter(this.state.listItems, tempColumnCollectedFilters);

  }
  /**
   *
   * @param products Items to filter
   * @param msFilters multiselect filter values  to apply
   */
  public executeMultiSelectFilter = (products, msFilters) => {
    let newdrilledItems = [];
    const filterKeys = Object.keys(msFilters);
    newdrilledItems = products.filter(product => {
      return filterKeys.every(key => {
        if (!msFilters[key].length) return true;
        let splitValues = product[key].split(/[,]+/);
        if (Array.isArray(splitValues) && splitValues.length > 1) {
          return splitValues.some(keyEle => msFilters[key].includes(keyEle));
        }
        return msFilters[key].includes(product[key]);
      });
    });

    let applyFilterIconToColumns = this.state.columns.map(c => {
      let exists = filterKeys.some(key => {
        return (key.includes(c.key) && msFilters[key].length > 0);
      });

      return exists ? { ...c, isFiltered: true } : { ...c, isFiltered: false };

    });
    this.setState({
      isPanelOpen: false,
      filteredItems: newdrilledItems,
      columnMultiSelectFilters: msFilters,
      columns: applyFilterIconToColumns
    });
  }

  public filterListItems() {
    let { searchBy, enableSorting,enableColumnFilter } = this.props;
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
    if ((enableSorting || enableColumnFilter) && sortingFields) {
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
    let sortedItems=[...listItems].sort(sortFn);
    return sortedItems;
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

  private handleSorting = (column: IColumn, sorDirection?: string) => {
    let property = column.key;
    if (this.props.enableColumnFilter) {
      const isAsc = sorDirection == 'Asc';
      let updateColumns = this.state.columns.map(c => {
        return c.key === property ? { ...c, isSorted: true, isSortedDescending: (isAsc ? false : true) } : { ...c, isSorted: false, isSortedDescending: true };
      });
      this.setState({
        sortDirection: (isAsc ? 'asc' : 'desc'),
        sortingFields: property,
        columns: updateColumns
      });

    }
    else {
      let { sortingFields, sortDirection } = this.state;
      const isAsc = sortingFields && sortingFields === property && sortDirection === 'asc';
      let updateColumns = this.state.columns.map(c => {
        return c.key === property ? { ...c, isSorted: true, isSortedDescending: (isAsc ? false : true) } : { ...c, isSorted: false, isSortedDescending: true };
      });
      this.setState({
        sortDirection: (isAsc ? 'desc' : 'asc'),
        sortingFields: property,
        columns: updateColumns
      });
    }
  }

  public onResetFiltersClicked = () => {
    let columnsReset = this.state.columns.map(c => {
      return { ...c, isFiltered: false, isSorted: false };
    });
    this.setState({
      columns: columnsReset,
      filteredItems: this.state.listItems,
      columnMultiSelectFilterValues: this.state.columnMultiSelectFilterPredefinedValues,
      columnMultiSelectFilters: {},
      sortingFields:''
     });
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
          let search: IColumnFilter = this.state.columnFilters.find(colFilter => colFilter.columnName == column.key);
          return (
            <>
              <span>{tooltipHostProps.children}</span>
              <SearchBox placeholder="Search" iconProps={searchIcon} value={search ? search.filterToApply : ""}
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
 /** column search: Collect search values from columns to apply
  * @param propertyName  column name or key
  * @param propertyValue search value
  * @param columnType column filed type either text, choice etc.,.
  */
  public filterColumnListItems = (propertyName: string, propertyValue: string, columnType) => {
    try {
      let isNewFilter: boolean = true;
      let clearFilter: boolean = false;
      let isMoreRestricted: boolean = false;
      let newFitlers: IColumnFilter[] = this.state.columnFilters.filter(filter => {
        if (filter.columnName === propertyName) {
          isMoreRestricted = filter.filterToApply.length < propertyValue.length;
          filter.filterToApply = propertyValue;
          isNewFilter = false;

        }
        if (filter.filterToApply && filter.filterToApply.length > 0) { //Remove empty filters
          return filter;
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

  /**
   *
   * @param itemsToRefine  items to search
   * @param newFilters collection search texts to apply
   * @param isFromClearFilter boolean to clear column search
   */
  public filterListItemsByColumnsFilter = (itemsToRefine: any[], newFilters: IColumnFilter[], isFromClearFilter?: boolean) => {

    if (this.props.individualColumnFilter) {
      let newItems: Array<any> = [];
      itemsToRefine.map(item => {
        let itemFounded: boolean = true;
        newFilters.map(filter => {
          let value: any;
          if (item[filter.columnName].props != null) {
            value = this.formatColumnValue(item[filter.columnName], filter.columnType, true);
          }
          else {
            value = this.formatColumnValue(item[filter.columnName], filter.columnType);
          }
          if (value == undefined || value == "" || value.toString().toLowerCase().indexOf(filter.filterToApply.toLowerCase()) < 0) {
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
                    {((this.props.title != undefined && this.props.title != '') || (this.props.enableOrganizerView && this.props.enableDownloadAsCSV)) &&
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
                    }
                    {(this.props.enableColumnFilter || this.props.enableOrganizerView || enableSearching) &&
                    <div className="ms-Grid-row">
                      <div className={`ms-Grid-col ms-sm12 ms-xl10`}>
                        {this.props.enableColumnFilter &&
                          <i className="ms-Icon ms-Icon--ClearFilter"
                            aria-hidden="false"
                            role="button"
                            title='Reset All '
                            onClick={this.onResetFiltersClicked}
                            style={{ minWidth: '250px', float: 'right', fontSize: '18px' }} >
                          </i>
                        }
                      </div>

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
                  }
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
                                  <ContextualMenu {...this.state.columnMultiSelectFilterMenu} />
                                <Panel
                                  isOpen={this.state.isPanelOpen}
                                  onDismiss={() => this.setState({ isPanelOpen: false })} // Close the panel when it's dismissed
                                  headerText={"Filter by " + (this.state.columnMultiSelectFilterPanelItems.length>0? this.state.columnMultiSelectFilterPanelItems[0].key:'')}
                                  closeButtonAriaLabel="Close"
                                  isLightDismiss
                                  isFooterAtBottom={true}
                                  onRenderFooterContent={()=>{
                                    return <PrimaryButton text="Apply" onClick={this.onApplyColumnMultiSelectFilter} />;
                                  }}
                                >
                                  <Stack tokens={{ childrenGap: 10 }}>
                                    {this.state.columnMultiSelectFilterPanelItems.map((item) => (
                                      <Checkbox
                                        label={item.data}
                                        defaultChecked={item.isChecked == undefined ? false : item.isChecked}
                                        componentRef={this.checkboxref}
                                        onChange={(ev, checked) => {
                                          let keyexists = collectedItemsFromPanel[item.key] ? true : false;
                                          if (keyexists) {
                                            if (checked) {
                                              collectedItemsFromPanel[item.key].push({ ...item, isChecked: checked });
                                            }
                                            else {
                                              collectedItemsFromPanel[item.key].push({ ...item, isChecked: checked });
                                            }
                                          }
                                          else {
                                            collectedItemsFromPanel[item.key] = [];
                                            collectedItemsFromPanel[item.key].push({ ...item, isChecked: checked });
                                          }
                                          checked = !this.checkboxref.current.checked;

                                        }}
                                      />
                                    ))}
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