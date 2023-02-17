import { IColumn } from "office-ui-fabric-react";

export interface IAthenaDataTableState {
  listItems: any[];
  columns: IColumn[];
  page: number;
  rowsPerPage?: number;
  searchText: string;
  contentType: string;
  sortingFields: string;
  pageOfItems: any[];
  sortDirection: 'asc' | 'desc';
  selectionDetails:any;
  selectedItem: any;  
  openDialog: boolean;  
  columnFilters:IColumnFilter[];
  filteredItems:any[];
}
export interface IColumnFilter {
  columnName: string;
  filterToApply: string;
  columnType: any;
}
