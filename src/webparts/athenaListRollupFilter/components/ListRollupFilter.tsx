import * as React from 'react';
import styles from './ListRollupFilter.module.scss';
import { IListRollupFilterProps } from './IListRollupFilterProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { Dropdown, DropdownMenuItemType, IDropdownOption, IDropdownStyles } from 'office-ui-fabric-react/lib/Dropdown';
import * as strings from 'AthenaListRollupFilterWebPartStrings';

export default class ListRollupFilter extends React.Component<IListRollupFilterProps, {}> {
  // const selectedKeys = React.useState<string[]>([]);
  // const setSelectedKeys = React.useState<string[]>([]);

  public render(): React.ReactElement<IListRollupFilterProps> {

    const DropdownControlledMultiExampleOptions = [
      { key: 'fruitsHeader', text: 'Fruits', itemType: DropdownMenuItemType.Header },
      { key: 'apple', text: 'Apple' },
      { key: 'banana', text: 'Banana' },
      { key: 'orange', text: 'Orange', disabled: true },
      { key: 'grape', text: 'Grape' },
      { key: 'divider_1', text: '-', itemType: DropdownMenuItemType.Divider },
      { key: 'vegetablesHeader', text: 'Vegetables', itemType: DropdownMenuItemType.Header },
      { key: 'broccoli', text: 'Broccoli' },
      { key: 'carrot', text: 'Carrot' },
      { key: 'lettuce', text: 'Lettuce' },
      { key: 'f0727cb5-342c-4c1e-a2e0-af3b81b22df6', text: 'guid1' },
      { key: '00727cb5-342c-4c1e-a2e0-af3b81b22df6', text: 'guid2' },
    ];

    let regex = new RegExp(/^[0-9a-zA-Z ]*$/);
    let dropdownLists: any[] = [];
    if (this.props.filterLists && this.props.filterLists.length > 0 && this.props.filterListsOptions && this.props.filterListsOptions.length > 0) {
      this.props.filterLists.forEach((ddl) => {
        let dropdownList: any[] = [];
        this.props.filterListsOptions.forEach((ddloption) => {
          if (ddloption.filterCatagory === ddl.FilterCatagory) {
            dropdownList.push({ key: ddloption.uniqueId, text: regex.exec(ddloption.filterOption) });
          }
        });
        dropdownLists.push({ title: regex.exec(ddl.FilterCatagory), multi: ddl.MultiSelect, options: dropdownList });
      });
    }

    return (
      <div className={styles.ListRollupFilter}>
        <div className={styles.container}>
          <div className={styles.row}>
            {dropdownLists && dropdownLists.map((element, index) => {
              return (<div className={styles.column}>
                { (element.multi === "No")
                  ?
                  <Dropdown id={element.key} placeholder={strings.DropDownSelectLabel} label={element.title} styles={{ label: { color: "inherit" } }} className={styles.dropdownStyles} onChange={this.props.onEventSelected.bind(this)} onSelect={this.props.onEventSelected.bind(this)} options={element.options} defaultSelectedKey="" />
                  :
                  <Dropdown id={element.key} placeholder={strings.DropDownSelectLabel} label={element.title} styles={{ label: { color: "inherit" } }} className={styles.dropdownStyles} onChange={this.props.onEventSelected.bind(this)} onSelect={this.props.onEventSelected.bind(this)} options={element.options} multiSelect />
                }
              </div>
              );
            })}
          </div>
        </div>
      </div>
    );
  }

  /**
 * Language Dropdown items handle change event
 */
  public onDropdownChange = ((event: React.FormEvent<HTMLDivElement>, item: IDropdownOption) => {
    if (item) {
      // setSelectedKeys(
      //   item.selected ? [...this.selectedKeys, item.key as string] : this.selectedKeys.filter(key => key !== item.key),
      // );

      console.log("-> Item: " + JSON.stringify(item));

      this.props.onEventSelected(event);
    }
  });

}
