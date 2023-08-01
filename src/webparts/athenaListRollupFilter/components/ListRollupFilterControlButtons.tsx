// PnP, React and Fluent UI
import * as React from 'react';
//import { IDropdownOption, PrimaryButton, Label } from 'office-ui-fabric-react';
//import { Stack, IStackStyles, IStackTokens, IStackItemStyles } from 'office-ui-fabric-react';

// Athena imports
import { IListRollupFilterControlProps } from './IListRollupFilterControlProps';
import { Constants } from '../../../framework/Constants';
import * as strings from 'AthenaListRollupFilterWebPartStrings';
import styles from './ListRollupFilter.module.scss';
import { IDropdownOption } from 'office-ui-fabric-react/lib/Dropdown';
import { PrimaryButton } from 'office-ui-fabric-react/lib/Button';
import { IStackItemStyles, IStackStyles, IStackTokens, Stack } from 'office-ui-fabric-react/lib/Stack';
import { Label } from 'office-ui-fabric-react/lib/Label';

export interface ListRollupFilterControlButtonsState {
  ActiveButtons: string[];
}

// React Stack Properties and Elements
const stackStyles: IStackStyles = {
  root: {
  },
};

// React Stack Properties and Elements
const stackItemStyles: IStackItemStyles = {
  root: {
    alignItems: 'center',
    display: 'flex',
    justifyContent: 'center',
    border: 0
  },
};

// React Stack Properties and Elements
const stackItemStylesHorizontal: IStackItemStyles = {
  root: {
    alignItems: 'center',
    display: 'flex',
    width: '100%',
    justifyContent: 'center',
    border: 0
  },
};

// React Stack Properties and Elements
const stackItemStylesLabel: IStackItemStyles = {
  root: {
    alignItems: 'center',
    display: 'flex',
    justifyContent: 'center',
    paddingLeft: 0,
    paddingRight: 0,
    paddingBottom: 0,
    paddingTop: 0,
    marginLeft: 12,
    marginRight: 8,
    marginBottom: 0,
    marginTop: 0
  },
};

// React Stack Properties and Elements
const stackTokens: IStackTokens = {
  childrenGap: 2
};


export default class ListRollupFilterControlButtons extends React.Component<IListRollupFilterControlProps, ListRollupFilterControlButtonsState> {
  constructor(props, state) {
    super(props);
    this.state = { ActiveButtons: [] };
  }

  public componentDidMount(): void {
    this.setState({ ActiveButtons: [] });
  }

  public render(): React.ReactElement<IListRollupFilterControlProps> {
    return (
      <div>
        {(this.props.element.displayLabel && this.props.element.displayLabel === Constants.valueYes) ? <Stack horizontal horizontalAlign='start' verticalAlign='end' wrap styles={stackStyles} tokens={stackTokens}><Stack.Item styles={stackItemStylesLabel}><Label>{this.props.element.title}: </Label></Stack.Item></Stack> : ""}

        {this.props.displayLayout === Constants.layoutHorisontal
          ?
          <Stack horizontal wrap styles={stackStyles} tokens={stackTokens}>
            {this.props.element.options.map((element, index) => {
              return (
                <Stack.Item styles={stackItemStyles}>
                  <PrimaryButton id={element.key} disabled={false} checked={this.state.ActiveButtons.indexOf(element.key) >= 0} onClick={(e) => { this.onClick(e, element, this.props.element.key, this.props.element.multi); }} className={this.state.ActiveButtons.indexOf(element.key) >= 0 ? styles.buttonSelected : styles.button}>{element.text}</PrimaryButton>
                </Stack.Item>
              );
            })}
          </Stack>
          :
          <Stack wrap styles={stackStyles} tokens={stackTokens}>
            {this.props.element.options.map((element, index) => {
              return (
                <Stack.Item styles={stackItemStylesHorizontal}>
                  <PrimaryButton id={element.key} disabled={false} checked={this.state.ActiveButtons.indexOf(element.key) >= 0} onClick={(e) => { this.onClick(e, element, this.props.element.key, this.props.element.multi); }} className={this.state.ActiveButtons.indexOf(element.key) >= 0 ? styles.buttonSelected : styles.button}>{element.text}</PrimaryButton>
                </Stack.Item>
              );
            })}
          </Stack>
        }
      </div>
    );
  }

  public onClick = ((e: any, element: any, filterId: string, isMulti: string) => {
    let buttons: string[] = [];
    let found: boolean = false;

    this.state.ActiveButtons.map((btnid, index) => {
      if (btnid === element.key) {
        found = true;
      }

      if (btnid !== element.key && isMulti === Constants.valueYes) {
        buttons.push(btnid);
      }
    });

    if (found == false) {
      buttons.push(element.key);
    }

    let item: IDropdownOption;
    if (this.props.element.controltype === Constants.controltypeButtons && isMulti === Constants.valueNo && buttons.length === 0) {
      item = { key: Constants.defaultListKeyValue, text: strings.DropDownSelectLabel, selected: true };
    }
    else {
      item = { key: element.key, text: element.text, selected: !found };
    }
    this.setState({ ActiveButtons: buttons });
    this.props.onChange(e, item, filterId, isMulti === Constants.valueYes);
  });
}
