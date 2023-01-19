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
  hideConfirmDialog:boolean;
  noofPersonsEnrolled:number;
  maximumCapacity:number;
  isShow:boolean;
  comments:string;
  isLoading:boolean;
  yesBtnIsDisabled:boolean;
}
