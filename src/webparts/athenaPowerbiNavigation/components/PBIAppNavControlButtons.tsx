// PnP, React and Fluent UI
import * as React from 'react';
// Athena imports
import { IPBIAppNavControlProps } from './IPBIAppNavControlProps';
import styles from './PBIAppNav.module.scss';
import { IStackStyles, IStackItemStyles, IStackTokens, Stack, PrimaryButton, IDropdownOption, IconButton, Dropdown, Label, IDropdownStyles } from '@fluentui/react';

export interface PBIAppNavControlButtonsState {
  ActiveButtons: string[];
  selectedKey?: string;
}
const dropdownStyles: Partial<IDropdownStyles> = {
  root: {
    maxWidth: 360,
  },
  title: {
    background: '#f3f3f3',     // light grey like your screenshot
    border: '1px solid #e5e5e5',
    borderRadius: 8,
    height: 44,                 // taller control
    lineHeight: 42,
    padding: '0 40px 0 14px',   // room for text and chevron
    color: '#444',
    fontSize: 14,
    fontWeight: 500,
  },
  caretDownWrapper: {
    right: 10,
  },
  caretDown: {
    color: '#6b6b6b',           // chevron color
    fontSize: 16,
  },
  dropdownItem: {
    fontSize: 14,
  },
  dropdownItemSelected: {
    background: '#efefef',
  },
  // Hover / focus states
  titleIsOpen: {
    borderColor: '#c8c8c8',
  },
  titleIsHovered: {
    borderColor: '#d0d0d0',
    background: '#f6f6f6',
  },
  titleIsFocused: {
    borderColor: '#0078d4',     // Fluent blue for focus
    boxShadow: '0 0 0 2px rgba(0,120,212,0.2)',
  },
};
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

  public componentDidMount(): void {
    
    
  this.setState({
    ActiveButtons: []
  });

  }

  private getDropdownOptions(): IDropdownOption[] {
    
    return this.props.elements.map((el) => ({
      key: el.key,
      text: el.text,
      title: el.text,
    }));
  }
  private getDefaultSelection(){
    const firstKey = this.props.elements?.[0]?.key;
    console.log("first key :"+firstKey)
    return firstKey;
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
      <div>
        {this.props.orientationOfNavigation ? (
          <div className={styles.navWrapper}>
             <Dropdown
              label="Select Report"
              placeholder="Select Report"
              options={this.getDropdownOptions()}
              defaultSelectedKey={this.getDefaultSelection()}
              selectedKey={this.state.selectedKey}
              onChange={this.onDropdownChange}
              styles={dropdownStyles}
            />
          </div>) : (
          <div>
            <Stack horizontal wrap styles={stackStyles} tokens={stackTokens}>
              {this.props.elements.map((element, index) => {
                return (
                  <Stack.Item styles={stackItemStyles}>
                    <PrimaryButton
                      id={element.key}
                      disabled={false}
                      title={element.controlTooltip}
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
        )}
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
