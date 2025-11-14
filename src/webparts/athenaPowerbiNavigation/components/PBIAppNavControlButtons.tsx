// PnP, React and Fluent UI
import * as React from 'react';
// Athena imports
import { IPBIAppNavControlProps } from './IPBIAppNavControlProps';
import styles from './PBIAppNav.module.scss';
import { IStackStyles, IStackItemStyles, IStackTokens, Stack, PrimaryButton, IDropdownOption, ActionButton, Link, Icon } from '@fluentui/react';

export interface PBIAppNavControlButtonsState {
  ActiveButtons: string[];
  showAll: boolean;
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
const stackTokens: IStackTokens = {
  childrenGap: 2
};


export default class PBIAppNavControlButtons extends React.Component<IPBIAppNavControlProps, PBIAppNavControlButtonsState> {
  constructor(props, state) {
    super(props);
    this.state = { ActiveButtons: [], showAll: false };
  }

  public componentDidMount(): void {
    this.setState({ ActiveButtons: [] });
  }

  toggleShowAll = () => {
    this.setState({ showAll: !this.state.showAll });
  };

  public render(): React.ReactElement<IPBIAppNavControlProps> {
    const visibleItems = this.state.showAll ? this.props.elements : this.props.elements.slice(0, 3);
    return (
      <div>
        <Stack horizontal wrap styles={stackStyles} tokens={stackTokens}>
          {visibleItems.map((element, index) => {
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
          })

          }
          {this.props.elements.length > 5 && (
            <Stack.Item>


              <Link
                onClick={this.toggleShowAll}
                style={{ color: 'black', margin: '4px' }} // Inline CSS
              >

                <Icon iconName={this.state.showAll ? 'ChevronUp' : 'ChevronDown'} styles={{ root: { marginRight: 4,color: 'black' } }} />
                {this.state.showAll ? 'Show Less' : 'More Reports'}
              </Link>


            </Stack.Item>
          )}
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
