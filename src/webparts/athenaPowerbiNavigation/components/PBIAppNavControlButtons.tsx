// PnP, React and Fluent UI
import * as React from 'react';
// Athena imports
import { IPBIAppNavControlProps } from './IPBIAppNavControlProps';
import styles from './PBIAppNav.module.scss';
import { IStackStyles, IStackItemStyles, IStackTokens, Stack, PrimaryButton, IDropdownOption, IconButton, Dropdown, Label } from '@fluentui/react';

export interface PBIAppNavControlButtonsState {
  ActiveButtons: string[];
  selectedKey?:string;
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
    this.state = {
      ActiveButtons: [],
    };
  }

  private getDropdownOptions(): IDropdownOption[] {
    return this.props.elements.map((el) => ({
      key: el.key,
      text: el.text,
      title: el.controlTooltip,
    }));
  }

  private onDropdownChange = (
    event: React.FormEvent<HTMLDivElement>,
    option?: IDropdownOption
  ): void => {
    if (!option) return;

    const selectedKey = option.key as string;
    const element = this.props.elements.find((el) => el.key === selectedKey);

    const item = { key: element?.key, text: element?.text, selected: true };

    // update state with the single selected key
    this.setState({ selectedKey });

    // pass a single string (not string[]) to onChange
    this.props.onChange?.(event, item, selectedKey);
  };


  public render(): React.ReactElement<IPBIAppNavControlProps> {
    return (
      <div className={styles.navWrapper}>
       <Label style={{ marginBottom: '8px',padding:'3px',marginLeft:'50px' }}>Select a Report:</Label>
        <Dropdown
          placeholder="Select option(s)"
          options={this.getDropdownOptions()}
          selectedKey={this.state.ActiveButtons[0]}
          onChange={this.onDropdownChange}
          styles={{
            dropdown: { minWidth: 220,margin:'5px' },
          }}
        />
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
