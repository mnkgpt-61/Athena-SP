import { IContextualMenuProps } from "office-ui-fabric-react";
import { IColumn, IGroup } from "office-ui-fabric-react/lib/DetailsList";

export interface IAthenaDataTableState {
  listItems: any[];
  columns: IColumn[];
  groups: IGroup[];
  page: number;
  rowsPerPage?: number;
  searchText: string;
  contentType: string;
  sortingFields: string;
  sortingGroupField: string;
  pageOfItems: any[];
  sortDirection: 'asc' | 'desc';
  selectionDetails:any;
  selectedItem: any;
  openDialog: boolean;
  columnFilters:IColumnFilter[];
  filteredItems:any[];

  contextualMenuProps?: IContextualMenuProps;
  isPanelOpen?:boolean;
  subMenuItems?:any[];
  subMenuItemsForChoiceColumns:{};
  columnMultiSelectFilters?:{};
  filterPredefinedChoiceclmnValues:{};


}
export interface IColumnFilter {
  columnName: string;
  filterToApply: string;
  columnType: any;
}
