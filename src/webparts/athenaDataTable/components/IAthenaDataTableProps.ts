import { DisplayMode } from "@microsoft/sp-core-library";
import { IPropertyPaneDropdownOption } from "@microsoft/sp-property-pane";
import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IAthenaDataTableProps {
  context: WebPartContext;
  displayMode: DisplayMode;
  title: string;
  list: string;
  fields: Array<IPropertyPaneDropdownOption & { fieldType: string }>;
  fieldDetails: any[];
  onChangeProperty: any;
  enableSorting: boolean;
  enableSearching: boolean;
  enablePagination: boolean;
  searchBy: string[];
  sortBy: string[];
  fieldOrder: Array<any>;
  webUrl:any;
  modalFields:Array<IPropertyPaneDropdownOption & { fieldType: string }>;
  conditionalFormattingData:any;
  enableOrganizerView:boolean;
  enableDownloadAsCSV:boolean;
  individualColumnFilter:boolean;
  filterByCollectionData:any;
  filterByToggle:boolean;
  peoplePickerField:string;
  groupBy: string;
  enableGrouping:boolean;
  enableColumnFilter:boolean;
}
