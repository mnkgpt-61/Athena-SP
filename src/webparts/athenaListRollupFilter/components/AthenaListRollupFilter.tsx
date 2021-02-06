import * as React from 'react';
import styles from './AthenaListRollupFilter.module.scss';
import { IAthenaListRollupFilterProps } from './IAthenaListRollupFilterProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { Dropdown, DropdownMenuItemType, IDropdownOption, IDropdownStyles } from 'office-ui-fabric-react/lib/Dropdown';

export default class AthenaListRollupFilter extends React.Component<IAthenaListRollupFilterProps, {}> {
  // const selectedKeys = React.useState<string[]>([]);
  // const setSelectedKeys = React.useState<string[]>([]);

  public render(): React.ReactElement<IAthenaListRollupFilterProps> {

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
    ];

    console.log("COLLECTION: " + JSON.stringify(this.props.generalCollectionData));
    console.log("FILTER VAL: " + JSON.stringify(this.props.generalFilterValuesCollection));

    return (
      <div className={styles.athenaListRollupFilter}>
        <div className={styles.container}>
          <div className={styles.row}>
            <div className={styles.column}>
              <Dropdown id="ddl1" placeholder="Select Items" label="dropdown1" styles={{ label: { color: "inherit" } }} className={styles.dropDownStyles} onChange={this.props.onEventSelected.bind(this)} onSelect={this.props.onEventSelected.bind(this)} options={DropdownControlledMultiExampleOptions} defaultSelectedKey=""  />
            </div>
            <div className={styles.column}>
              <Dropdown id="ddl2" placeholder="Select Items" label="dropdown2" styles={{ label: { color: "inherit" } }} className={styles.dropDownStyles} onChange={this.props.onEventSelected.bind(this)} onSelect={this.props.onEventSelected.bind(this)} options={DropdownControlledMultiExampleOptions} multiSelect />
            </div>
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
