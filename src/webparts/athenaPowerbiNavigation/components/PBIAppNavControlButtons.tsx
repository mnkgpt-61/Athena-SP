// PnP, React and Fluent UI
import * as React from 'react';
import { IDropdownOption, PrimaryButton, Label } from 'office-ui-fabric-react';
import { Stack, IStackStyles, IStackTokens, IStackItemStyles } from 'office-ui-fabric-react';

// Athena imports
import { IPBIAppNavControlProps } from './IPBIAppNavControlProps';
import { Constants } from '../../../framework/Constants';
import * as strings from 'AthenaListRollupFilterWebPartStrings';
import styles from './PBIAppNav.module.scss';

export interface PBIAppNavControlButtonsState {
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


export default class PBIAppNavControlButtons extends React.Component<IPBIAppNavControlProps, PBIAppNavControlButtonsState> {
  constructor(props, state) {
    super(props);
    this.state = { ActiveButtons: [] };
  }

  public componentDidMount(): void {
    this.setState({ ActiveButtons: [] });
  }

  public render(): React.ReactElement<IPBIAppNavControlProps> {
    return (
      <div>
        <Stack horizontal wrap styles={stackStyles} tokens={stackTokens}>
          {this.props.elements.map((element, index) => {
            return (
              <Stack.Item styles={stackItemStyles}>
                <PrimaryButton
                  id={element.key}
                  disabled={false}
                  checked={this.state.ActiveButtons.indexOf(element.key) >= 0}
                  onClick={(e) => { this.onClick(e, element, element.key); }}
                  className={this.state.ActiveButtons.indexOf(element.key) >= 0 ? styles.buttonSelected : styles.button}>
                  {element.title}
                </PrimaryButton>
              </Stack.Item>
            );
          })}
        </Stack>
      </div>
    );
  }

  public onClick = ((e: any, element: any, buttonId: string) => {
    let buttons: string[] = [];
    let found: boolean = false;
    buttons.push(element.key);
    let item: IDropdownOption = { key: element.key, text: element.text, selected: true };
    this.setState({ ActiveButtons: buttons });
    this.props.onChange(e, item, buttonId);
  });

}
