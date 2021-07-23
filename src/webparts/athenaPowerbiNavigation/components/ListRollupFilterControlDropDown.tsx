// PnP, React and Fluent UI
import * as React from 'react';
import { Dropdown } from 'office-ui-fabric-react/lib/Dropdown';

// Athena imports
import { IListRollupFilterControlProps } from './IListRollupFilterControlProps';
import { Constants } from '../../../framework/Constants';
import * as strings from 'AthenaListRollupFilterWebPartStrings';
import styles from './ListRollupFilter.module.scss';

export interface IListRollupFilterControlState {
}

export default class ListRollupFilterControlDropdown extends React.Component<IListRollupFilterControlProps, IListRollupFilterControlState> {
  constructor(props, state) {
    super(props);
  }
  public componentDidMount(): void {
  }

  public render(): React.ReactElement<IListRollupFilterControlProps> {
    if (this.props.displayLayout === Constants.layoutHorisontal && this.props.element.multi === Constants.valueNo) {
      return (
        <div className={styles.columnHorisontal}>
          <Dropdown id={this.props.element.key} placeholder={strings.DropDownSelectLabel} label={this.props.element.displayLabel === Constants.valueYes ? this.props.element.title : ""} styles={{ label: { color: "inherit" } }} className={styles.dropdownStyles} onChange={(e, item) => { this.props.onChange(e, item, this.props.element.key, false); }} options={this.props.element.options} defaultSelectedKey={this.props.defaultSelectedKey} />
        </div>
      );
    }
    else if (this.props.displayLayout === Constants.layoutHorisontal && this.props.element.multi !== Constants.valueNo) {
      return (
        <div className={styles.columnHorisontal}>
          <Dropdown id={this.props.element.key} placeholder={strings.DropDownSelectLabel} label={this.props.element.displayLabel === Constants.valueYes ? this.props.element.title : ""} className={styles.dropdownStyles} onChange={(e, item) => { this.props.onChange(e, item, this.props.element.key, true); }} options={this.props.element.options} multiSelect />
        </div>
      );
    }
    else if (this.props.displayLayout === Constants.layoutVertical && this.props.element.multi === Constants.valueNo) {
      return (
        <div className={styles.row}>
          <div className={styles.columnVertical}>
            <Dropdown id={this.props.element.key} placeholder={strings.DropDownSelectLabel} label={this.props.element.displayLabel === Constants.valueYes ? this.props.element.title : ""} className={styles.dropdownStyles} onChange={(e, item) => { this.props.onChange(e, item, this.props.element.key, false); }} options={this.props.element.options} defaultSelectedKey={this.props.defaultSelectedKey} />
          </div>
        </div>
      );
    }
    else if (this.props.displayLayout === Constants.layoutVertical && this.props.element.multi !== Constants.valueNo) {
      return (
        <div className={styles.row}>
          <div className={styles.columnVertical}>
            <Dropdown id={this.props.element.key} placeholder={strings.DropDownSelectLabel} label={this.props.element.displayLabel === Constants.valueYes ? this.props.element.title : ""} className={styles.dropdownStyles} onChange={(e, item) => { this.props.onChange(e, item, this.props.element.key, true); }} options={this.props.element.options} multiSelect />
          </div>
        </div>
      );
    }
    else {
      return (<div></div>);
    }
  }
}
