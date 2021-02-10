export interface IListRollupFilterProps {
  // event: DynamicProperty<any>;
  // description: string;
  // eventUserFilterChange: DynamicProperty<any>;
  // searchText: DynamicProperty<any>;
  filterLists: any[];
  filterListsOptions: any;
  onEventSelected: (event: any) => void;
  doConfigure: boolean;
  onConfigure: () => void;
  displayLayout: string;
}
