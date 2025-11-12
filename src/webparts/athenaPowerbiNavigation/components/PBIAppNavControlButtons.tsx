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
