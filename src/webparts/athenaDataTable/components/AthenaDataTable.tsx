import * as React from 'react';
import styles from './AthenaDataTable.module.scss';
import { IAthenaDataTableProps } from './IAthenaDataTableProps';
import { IAthenaDataTableState } from './IAthenaDataTableState';
import { DetailsDialog } from '../../../components/Dialog/DetailsDialog';
import { DetailsList, DetailsListLayoutMode, IColumn, MessageBar, PrimaryButton, SelectionMode } from 'office-ui-fabric-react';
import * as strings from 'AthenaDataTableWebPartStrings';
import { DatatablePagination } from '../../../components/DatatablePagination/DatatablePagination';
import { Placeholder } from "@pnp/spfx-controls-react/lib/Placeholder";
import { DisplayMode } from '@microsoft/sp-core-library';
import { TextField } from 'office-ui-fabric-react/lib/TextField';
import { SPService } from '../../../services/SPService';
import { Link, Selection, IRenderFunction, IDetailsHeaderProps, TooltipHost, IDetailsColumnRenderTooltipProps } from 'office-ui-fabric-react';
import { WebPartTitle } from '@pnp/spfx-controls-react';
import { RenderImageOrLink } from '../../../components/RenderImageOrLink/RenderImageOrLink';
import { RenderProfilePicture } from '../../../components/RenderProfilePicture/RenderProfilePicture';
import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions, MSGraphClient } from '@microsoft/sp-http';
export default class AthenaDataTable extends React.Component<IAthenaDataTableProps, IAthenaDataTableState> {
  private _services: SPService = null;
  private _selection: Selection;
  constructor(props: IAthenaDataTableProps) {
    super(props);
    this._selection = new Selection({
      onSelectionChanged: () => this.setState({ selectionDetails: this._getSelectionDetails() }),
    });
    this.state = {
      listItems: [],
      columns: [],
      page: 1,
      searchText: '',
      rowsPerPage: 20,
      sortingFields: '',
      sortDirection: 'asc',
      contentType: '',
      pageOfItems: [],
      selectionDetails: this._getSelectionDetails(),
      openDialog: false,
      selectedItem: {}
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
      let listItems = await this._services.getListItems(this.props.list, fields, this.props.webUrl);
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
        onColumnClick: this.props.sortBy && this.props.sortBy.filter(field => field === f.key).length ? this.handleSorting(f.key as string) : undefined,
        minWidth: 70,
        maxWidth: 200,
        headerClassName: styles.colHeader,
        isMultiline: true,
        data: groupedArray

      }));
      this.setState({ listItems: listItems, columns: dataGridColumns });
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

  public formatColumnValue(value: any, type: string) {
    if (!value) {
      return value;
    }
    switch (type) {
      case 'SP.FieldDateTime':
        value = value;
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
        let loginName = value['Name'];
        let userName = value['Title'];
        value = <RenderProfilePicture loginName={loginName} displayName={userName} getUserProfileUrl={() => this.getUserProfileUrl(loginName)}  ></RenderProfilePicture>;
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
    let { sortingFields, listItems, searchText } = this.state;
    if (searchText) {
      if (searchBy) {
        listItems = listItems && listItems.length && listItems.filter(l => searchBy.some(field => {
          if (field === 'FileLeafRef')
            return (l[field].props.description && l[field].props.description.toString().toLowerCase().includes(searchText.toLowerCase()));
          else if (l[field].props != null) {
            if (l[field].props.displayName && l[field].props.displayName.toString().toLowerCase().includes(searchText.toLowerCase())) {
              return (l[field].props.displayName && l[field].props.displayName.toString().toLowerCase().includes(searchText.toLowerCase()));
            }
          }
          else
            return (l[field] && l[field].toString().toLowerCase().includes(searchText.toLowerCase()));
        }));
      }
    }
    if (enableSorting && sortingFields) {
      listItems = this.sortListItems(listItems);
    }
    return listItems;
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

  private paginateFn = (filterItem: any[]) => {
    let { rowsPerPage, page } = this.state;
    return (rowsPerPage > 0
      ? filterItem.slice((page - 1) * rowsPerPage, (page - 1) * rowsPerPage + rowsPerPage)
      : filterItem
    );
  }

  private handleSorting = (property: string) => (event: React.MouseEvent<unknown>, column: IColumn) => {
    property = column.key;
    let { sortingFields, sortDirection } = this.state;
    const isAsc = sortingFields && sortingFields === property && sortDirection === 'asc';
    let updateColumns = this.state.columns.map(c => {
      return c.key === property ? { ...c, isSorted: true, isSortedDescending: (isAsc ? false : true) } : { ...c, isSorted: false, isSortedDescending: true };
    });
    this.setState({ sortDirection: (isAsc ? 'desc' : 'asc'), sortingFields: property, columns: updateColumns });
  }


  private _onRenderDetailsHeader: IRenderFunction<IDetailsHeaderProps> = (props, defaultRender) => {
    if (!props) {
      return null;
    }
    const onRenderColumnHeaderTooltip: IRenderFunction<IDetailsColumnRenderTooltipProps> = tooltipHostProps => (
      <TooltipHost {...tooltipHostProps} />
    );
    return defaultRender!({
      ...props,
      onRenderColumnHeaderTooltip,
    });

  }
  private _getSelectionDetails(): string {
    const selectionCount = this._selection.getSelectedCount();
    this.setState({
      selectionDetails: this._selection.getSelection()
    });
    switch (selectionCount) {
      case 0:
        return strings.NoItemsSelectedText;
      case 1:
        return strings.ItemSelectedText + (this._selection.getSelection()[0]);
      default:
        return `${selectionCount}`;
    }
  }

  private _onItemInvoked = (column, props) => {
    this.getSelectedListItemForModal(column.id);
  }

  private _onRenderItemColumn(item: any, index: number, column: IColumn): JSX.Element {
    if (column.fieldName === 'Title' || column.fieldName === 'LinkTitle') {
      return <Link data-selection-invoke={true} style={{ color: 'blue' }} >{item[column.fieldName]}</Link>;
    }
    if (column.data != null) {
      let arrayChioces = column.data[column.fieldName];
      let colorBackground, colorFont;
      if (arrayChioces != null) {
        arrayChioces.forEach(element => {
          if (item[column.fieldName] === element.OptionsField) {
            colorBackground = element.Backgroundcolor;
            console.log(element.fontcolor);
            colorFont = element.fontcolor;
          }
        });
        return <div className={styles.columnCustom} style={{ backgroundColor: colorBackground }}><span style={{ color: colorFont }}>{item[column.fieldName]}</span></div>;
      }

    }
    return item[column.fieldName];
  }
  private _graphClient: MSGraphClient;
  protected GetGraphClient(): Promise<MSGraphClient> {
    return this._graphClient ? Promise.resolve(this._graphClient) :
      this.props.context.msGraphClientFactory.getClient()
        .then(graphClient => {
          this._graphClient = graphClient;
          return graphClient;
        });
  }
  private _OnRegister = async (): Promise<void> => {
    try{
      let itemId =(this._selection.getSelection()[0] as any).id;
      const fullUrl = this.props.context.pageContext.web.absoluteUrl +
        `/_api/web/lists/getByTitle('AthenaEventAttendees')/Items(${itemId})`;
      const headers: any = {
        'X-HTTP-Method': 'MERGE',
        'IF-Match': '*'
      };
      const itemDefinition: any = {
        "AthenaAttendeesStatus": "Cancelled"
       
      };
      const spHttpClientOption: ISPHttpClientOptions = {
        'body': JSON.stringify(itemDefinition),
        'headers': headers
      };
      this.props.context.spHttpClient.post(fullUrl, SPHttpClient.configurations.v1, spHttpClientOption)
        .then((response: SPHttpClientResponse) => {
          if (response.status === 204) {
            this.getSelectedListItems();
            alert("Training Status is changed sucessfully");
          }
          else {
           
            return false;
          }
        });
      } 
      catch(error) {
        console.log("Failed to update the item in AthenaEventAttendees list");
       
      }
  }
  public render(): React.ReactElement<IAthenaDataTableProps> {
    let filteredItems = this.filterListItems();
    let { list, fields, enablePagination, displayMode, enableSearching, title } = this.props;
    let { columns } = this.state;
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
                      <div className={`ms-Grid-col ms-sm6 ms-xl6`}>
                        <WebPartTitle
                          title={title}
                          displayMode={DisplayMode.Read}
                          updateProperty={() => { }}>
                        </WebPartTitle>
                        <PrimaryButton text='Cancel' onClick={this._OnRegister} />
                      </div>
                      <div>
                      </div>
                      <div className={`ms-Grid-col ms-sm12 ms-xl6`}>
                        {enableSearching ?
                          <TextField
                            onChange={this.handleSearch.bind(this)}
                            placeholder="Search"
                            className={styles.txtSearchBox} />
                          : <></>}
                      </div>
                    </div>
                    <div id="generateTable" >
                      {filteredPageItems.length > 0 ? (
                        <DetailsList
                          items={filteredPageItems}
                          columns={columns}
                          selectionMode={SelectionMode.single}
                          layoutMode={DetailsListLayoutMode.fixedColumns}
                          isHeaderVisible={true}
                          onItemInvoked={this._onItemInvoked}
                          onRenderDetailsHeader={this._onRenderDetailsHeader}
                          selection={this._selection}
                          setKey="set"
                          onRenderItemColumn={this._onRenderItemColumn}
                          ariaLabelForSelectAllCheckbox="Toggle selection for all items"
                          ariaLabelForSelectionColumn="Toggle selection"
                          checkButtonAriaLabel="Row checkbox"
                        />
                      ) :
                        (
                          <p>{strings.NoItem}</p>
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
                    {this.state.openDialog ?
                      <DetailsDialog
                        open={this.state.openDialog}
                        item={this.state.selectedItem}
                        onClose={this.closeDialog.bind(this)}
                      >
                      </DetailsDialog>
                      : <></>}
                  </div> : <MessageBar>
                    {strings.ListFieldValidation}
                  </MessageBar>}</>
            </>
        }
      </div >
    );
  }
}