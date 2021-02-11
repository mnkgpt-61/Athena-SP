import * as React from 'react';
import styles from './ListRollupFilter.module.scss';
import { IListRollupFilterProps } from './IListRollupFilterProps';
import { Dropdown, IDropdownOption } from 'office-ui-fabric-react/lib/Dropdown';
import { Placeholder } from "@pnp/spfx-controls-react/lib/Placeholder";

import * as strings from 'AthenaListRollupFilterWebPartStrings';

import { IFilterSelected } from '../../../models/IFilterSelected';
import { IFilterDropDownList } from '../../../models/IFilterDropDownList';
import { IFilterReturn, IFilterReturnMulti } from '../../../models/IFilterReturn';


export interface IListRollupFilterState {
  SelectedFilters: IFilterSelected[];
  DropdownLists: IFilterDropDownList[];
}

export default class ListRollupFilter extends React.Component<IListRollupFilterProps, IListRollupFilterState> {
  private defaultListKeyValue: string = "KEY_HEADERTEXT_LIST";
  constructor(props, state) {
    super(props);
    this.state = { SelectedFilters: [], DropdownLists: [] };
  }

  public componentDidMount(): void {
    let regex = new RegExp(/^[0-9a-zA-Z ]*$/);
    let dropdownLists: IFilterDropDownList[] = [];
    if (this.props.filterLists && this.props.filterLists.length > 0) {
      this.props.filterLists.forEach((ddl) => {
        let options: any[] = [];
        if (ddl.MultiSelect === "No") {
          options.push({ key: this.defaultListKeyValue, text: strings.DropDownSelectLabel });
        }

        if (this.props.filterListsOptions && this.props.filterListsOptions.length > 0) {
          this.props.filterListsOptions.forEach((ddloption) => {
            if (ddloption.filterCatagory === ddl.FilterCatagory) {
              options.push({ key: ddloption.uniqueId, text: regex.exec(ddloption.filterOption)[0] });
            }
          });
        }
        dropdownLists.push({ key: ddl.uniqueId, title: regex.exec(ddl.FilterCatagory)[0], multi: ddl.MultiSelect, options: options });
      });
    }
    this.setState({ SelectedFilters: [], DropdownLists: dropdownLists });
  }

  public render(): React.ReactElement<IListRollupFilterProps> {
    return (
      <div className={styles.ListRollupFilter}>
        {(this.props.doConfigure && window.location.search.indexOf("Mode=Edit") >= 0) &&
          <Placeholder
            iconName='Edit'
            iconText={strings.PlaceholderIconText}
            description={strings.PlaceholderDescription}
            buttonLabel={strings.PlaceholderButton}
            onConfigure={this.props.onConfigure} />}
        {!this.props.doConfigure &&
          <div className={styles.container}>
            {(this.props.displayLayout === "Horisontal") &&
              <div className={styles.row}>
                {this.state.DropdownLists && this.state.DropdownLists.map((element, index) => {
                  return (
                    <div className={styles.columnHorisontal}>
                      {(element.multi === "No")
                        ?
                        <Dropdown id={element.key} placeholder={strings.DropDownSelectLabel} label={element.title} styles={{ label: { color: "inherit" } }} className={styles.dropdownStyles} onChange={(e, item) => { this.onDropdownChange(e, item, element.key, false); }} options={element.options} defaultSelectedKey={this.defaultListKeyValue} />
                        :
                        <Dropdown id={element.key} placeholder={strings.DropDownSelectLabel} label={element.title} styles={{ label: { color: "inherit" } }} className={styles.dropdownStyles} onChange={(e, item) => { this.onDropdownChange(e, item, element.key, true); }} options={element.options} multiSelect />
                      }
                    </div>
                  );
                })}
              </div>
            }
            {(this.props.displayLayout === "Vertical") && this.state.DropdownLists && this.state.DropdownLists.map((element, index) => {
              return (
                <div className={styles.row}>
                  <div className={styles.columnVertical}>
                    {(element.multi === "No")
                      ?
                      <Dropdown id={element.key} placeholder={strings.DropDownSelectLabel} label={element.title} styles={{ label: { color: "inherit" } }} className={styles.dropdownStyles} onChange={(e, item) => { this.onDropdownChange(e, item, element.key, false); }} options={element.options} defaultSelectedKey={this.defaultListKeyValue} />
                      :
                      <Dropdown id={element.key} placeholder={strings.DropDownSelectLabel} label={element.title} styles={{ label: { color: "inherit" } }} className={styles.dropdownStyles} onChange={(e, item) => { this.onDropdownChange(e, item, element.key, true); }} options={element.options} multiSelect />
                    }
                  </div>
                </div>
              );
            })
            }
          </div>
        }
      </div>
    );
  }

  public onDropdownChange = ((e: React.FormEvent<HTMLDivElement>, item: IDropdownOption, id: string, isMulti: boolean) => {
    if (item && (e.type === "change" || e.type === "click")) {
      let selections: IFilterSelected[] = [];
      let found: boolean = false;
      if (this.state.SelectedFilters.length > 0) {
        this.state.SelectedFilters.map((element: IFilterSelected, index) => {
          if (element.id === id) {
            found = true;
            if (isMulti === false) {  // Single selection control
              if (item.key !== this.defaultListKeyValue) {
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
          if (item.key !== this.defaultListKeyValue) {
            selections.push({ id: id, items: [item] }); // New dropdown control
          }
        }
      }
      else {
        if (item.key !== this.defaultListKeyValue) {
          selections.push({ id: id, items: [item] }); // First item
        }
      }
      this.setState({ SelectedFilters: selections });

      let eventVal: IFilterReturn = { DropDownMulti: [], DropDownSingle: [] };
      selections.map((dropdown, i1) => {
        let multi: IFilterReturnMulti = { options: [] };
        dropdown.items.map((option, i2) => {
          let listQuery = this.props.filterListsOptions.filter((queryoption: any) => { return queryoption.uniqueId === option.key; });
          if (listQuery !== undefined) {
            if (dropdown.items.length > 1) {
              multi.options.push(listQuery[0].filterQuery);
            }
            else {
              eventVal.DropDownSingle.push(listQuery[0].filterQuery);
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
