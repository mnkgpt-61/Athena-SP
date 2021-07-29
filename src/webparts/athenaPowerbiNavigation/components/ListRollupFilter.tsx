// PnP and React
import { IDropdownOption } from 'office-ui-fabric-react/lib/Dropdown';
import { Placeholder } from "@pnp/spfx-controls-react/lib/Placeholder";
import * as React from 'react';

// Athena Imports
import ListRollupFilterControlDropdown from './ListRollupFilterControlDropDown';
import ListRollupFilterControlButtons from './ListRollupFilterControlButtons';
import { IFilterSelected } from '../../../models/IFilterSelected';
import { IFilterControlOptions } from '../../../models/IFilterControlOptions';
import { IPropertiesReturn, IPropertiesReturnMulti } from '../../../models/IPropertiesReturn';
import { Constants } from '../../../framework/Constants';
import * as strings from 'AthenaListRollupFilterWebPartStrings';
import styles from './ListRollupFilter.module.scss';

export interface IListRollupFilterProps {
  filterLists: any[];
  filterListsOptions: any;
  onEventSelected: (event: any) => void;
  doConfigure: boolean;
  onConfigure: () => void;
  displayLayout: string;
}

export interface IListRollupFilterState {
  SelectedFilters: IFilterSelected[];
  FilterControlLists: IFilterControlOptions[];
}

export default class ListRollupFilter extends React.Component<IListRollupFilterProps, IListRollupFilterState> {
  constructor(props, state) {
    super(props);
    this.state = { SelectedFilters: [], FilterControlLists: [] };
  }

  public componentDidMount(): void {
    /*
    Array.from(document.getElementsByTagName("button"))
  .forEach( b => b.click() );
  */
  /*let listRollupElement = document.querySelector("[class^='ListRollupFilter']");
    if(listRollupElement != null){
      let allButtons = listRollupElement.getElementsByTagName("button");
      console.log("Buttons found: " + allButtons[0].id);
      allButtons[0].click();
      console.log("Buttons clicked: ");
    }*/
    let regex = new RegExp(/^[0-9a-zA-Z ]*$/);
    let filterControlLists: IFilterControlOptions[] = [];
    if (this.props.filterLists && this.props.filterLists.length > 0) {
      this.props.filterLists.forEach((ddl) => {
        let options: any[] = [];
        if (ddl.MultiSelect === Constants.valueNo && ddl.ControlType === Constants.controltypeDropdown) {
          options.push({ key: Constants.defaultListKeyValue, text: strings.DropDownSelectLabel });
        }

        if (this.props.filterListsOptions && this.props.filterListsOptions.length > 0) {
          this.props.filterListsOptions.forEach((ddloption) => {
            if (ddloption.filterCatagory === ddl.FilterCatagory) {
              options.push({ key: ddloption.uniqueId, text: regex.exec(ddloption.filterOption)[0] });
            }
          });
        }
        filterControlLists.push({ key: ddl.uniqueId, title: regex.exec(ddl.FilterCatagory)[0], multi: ddl.MultiSelect, options: options, displayLabel: ddl.ShowLabel, controltype: ddl.ControlType });
      });
    }
    this.setState({ SelectedFilters: [], FilterControlLists: filterControlLists });
  }

  public render(): React.ReactElement<IListRollupFilterProps> {
    return (
      <div className={styles.ListRollupFilter}>
        {(this.props.doConfigure && window.location.search.indexOf(Constants.editMode) >= 0) &&
          <Placeholder
            iconName='Edit'
            iconText={strings.PlaceholderIconText}
            description={strings.PlaceholderDescription}
            buttonLabel={strings.PlaceholderButton}
            onConfigure={this.props.onConfigure} />}
        {!this.props.doConfigure &&
          <div className={styles.container}>
            {(this.props.displayLayout === undefined || this.props.displayLayout === null || this.props.displayLayout === Constants.layoutHorisontal) &&
              <div className={styles.row}>
                {this.state.FilterControlLists && this.state.FilterControlLists.map((element, index) => {
                  if (element.controltype === Constants.controltypeDropdown) {
                    return (
                      <ListRollupFilterControlDropdown displayLayout={this.props.displayLayout} element={element} onChange={this.onFilterChange} defaultSelectedKey={Constants.defaultListKeyValue}></ListRollupFilterControlDropdown>
                    );
                  }
                  else {
                    return (
                      <ListRollupFilterControlButtons displayLayout={this.props.displayLayout} element={element} onChange={this.onFilterChange} defaultSelectedKey={Constants.defaultListKeyValue}></ListRollupFilterControlButtons>
                    );
                  }
                })}
              </div>
            }
            {(this.props.displayLayout === Constants.layoutVertical) && this.state.FilterControlLists && this.state.FilterControlLists.map((element, index) => {
              if (element.controltype === Constants.controltypeDropdown) {
                return (
                  <ListRollupFilterControlDropdown displayLayout={this.props.displayLayout} element={element} onChange={this.onFilterChange} defaultSelectedKey={Constants.defaultListKeyValue}></ListRollupFilterControlDropdown>
                );
              }
              else {
                return (
                  <ListRollupFilterControlButtons displayLayout={this.props.displayLayout} element={element} onChange={this.onFilterChange} defaultSelectedKey={Constants.defaultListKeyValue}></ListRollupFilterControlButtons>
                );
              }
            })
            }
          </div>
        }
      </div>
    );
  }

  public onFilterChange = ((e: React.FormEvent<HTMLDivElement>, item: IDropdownOption, id: string, isMulti: boolean) => {
    if (item && (e.type === "change" || e.type === "click")) {
      let selections: IFilterSelected[] = [];
      let found: boolean = false;
      if (this.state.SelectedFilters.length > 0) {
        this.state.SelectedFilters.map((element: IFilterSelected, index) => {
          if (element.id === id) {
            found = true;
            if (isMulti === false) {  // Single selection control
              if (item.key !== Constants.defaultListKeyValue) {
                selections.push({ id: id, items: [item] });
              }
            }
            else {  // Multi selection control
              let options: any[] = element.items.filter((option) => { return option.key !== item.key; });
              if (item.selected !== undefined && item.selected === true) {
                options.push(item);
              }
              if (options.length > 0) {
                selections.push({ id: id, items: options });
              }
            }
          }
          else {
            selections.push(element); // Not current dropdown control
          }
        });

        if (found === false) {
          if (item.key !== Constants.defaultListKeyValue) {
            selections.push({ id: id, items: [item] }); // New dropdown control
          }
        }
      }
      else {
        if (item.key !== Constants.defaultListKeyValue) {
          selections.push({ id: id, items: [item] }); // First item
        }
      }

      this.setState({ SelectedFilters: selections });
      let eventVal: IPropertiesReturn = { DropDownSingle: [], DropDownMulti: [], GroupId: "", ReportId: "", DashboardId: "", Height: null, Width: null, TileId: "",ReportPage: "", ReportVisualName: "", ReportType: ""};
      selections.map((dropdown, i1) => {
        let multi: IPropertiesReturnMulti = { options: [] };
        dropdown.items.map((option, i2) => {
          let listQuery = this.props.filterListsOptions.filter((queryoption: any) => { return queryoption.uniqueId === option.key; });
          if (listQuery !== undefined) {
            if (dropdown.items.length > 1) {
              multi.options.push(listQuery[0].filterQuery);
            }
            else {
              let listMain = this.props.filterLists.filter((queryoption: any) => {return queryoption.FilterCatagory == listQuery[0].filterCatagory; });
              eventVal.ReportId = listQuery[0].reportId;
              eventVal.GroupId = listQuery[0].groupId;
              eventVal.DashboardId = listQuery[0].dashboardId;
              eventVal.Height = listQuery[0].height;
              eventVal.Width = listQuery[0].width;
              eventVal.ReportType = listMain[0].ReportType;
              eventVal.TileId = listQuery[0].tileId;
              eventVal.ReportPage = listQuery[0].reportPage;
              eventVal.ReportVisualName = listQuery[0].visualName;
              eventVal.DropDownSingle.push(listQuery[0].filterQuery);
              console.log("Query value: " + listQuery[0].filterQuery);
              console.log("Report type: " + listMain[0].ReportType );
            }
          }
        });
        if (dropdown.items.length > 1) {
          eventVal.DropDownMulti.push(multi);
        }
      });
      this.props.onEventSelected(eventVal);
    }
  });
}
