import * as React from 'react';
import { IAthenaPopupPageProps } from './IAthenaPopupPageProps';
import { PrimaryButton, ActionButton, getTheme, mergeStyleSets, Modal, IIconProps, IconButton, IButtonStyles } from 'office-ui-fabric-react';
import { ShowTextLabel } from 'AthenaPopupPageWebPartStrings';

export interface IAthenaPopupPageState {
  isModalOpen: boolean;
}

// TODO: Check if url contains ? -> then replace with &
// TODO: Check if url contains env= -> then replace with env=WebView
// https://learn.microsoft.com/en-us/microsoft-365/community/query-string-url-tricks-sharepoint-m365
// https://developer.microsoft.com/en-us/fluentui#/controls/web/modal
export default class AthenaPopupPage extends React.Component<IAthenaPopupPageProps, IAthenaPopupPageState> {
  constructor(props, state) {
    super(props);
    this.state = { isModalOpen: false };
  }

  public render(): React.ReactElement<IAthenaPopupPageProps> {
    const cancelIcon: IIconProps = { iconName: 'Cancel' };
    const theme = getTheme();
    const FLOW_LEFT: number = 0;
    const FLOW_CENTER: number = 1;
    const FLOW_RIGHT: number = 2;

    // float: floatValue
    // 'text-align': floatValue
    let floatValue: string = (this.props.flowLocation === undefined || this.props.flowLocation === null || this.props.flowLocation === FLOW_LEFT) ? 'left' : this.props.flowLocation === FLOW_RIGHT ? 'right' : 'center';

    const contentStyles = mergeStyleSets({
      container: {
        display: 'flex',
        flexFlow: 'column nowrap',
        alignItems: 'stretch',
        width: this.props.setWidthPct + '%',
        height: this.props.setHeightPct + '%'
      },
      header: {
        padding: '0px 0px 0px 0px',
        margin: '0px 0px 0px 0px',
      },
      iframebox: {
        display: 'flex',
        flexFlow: 'column nowrap',
        alignItems: 'stretch',
        width: '100%',
        height: '95%',
        'overflow-y': 'auto',
        'overflow-x': 'hidden'
      },
      controlwrapper: {
        'text-align': floatValue,
        padding: '0px 0px 0px 0px',
        margin: '0px 0px 0px 0px',
      },
      nomargin: {
        padding: '0px 0px 0px 0px',
        margin: '0px 0px 0px 0px',
      },
      iframe: {
        padding: '0px 0px 0px 0px',
        margin: '0px 0px 0px 0px',
        width: '100%',
        height: '100%',
      },
      buttonBackground: {
        root: {
          color: theme.palette.neutralPrimary
        },
        rootHovered: {
          color: theme.palette.neutralDark
        },
      },
    });

    const iconButtonStyles: Partial<IButtonStyles> = {
      root: {
        color: theme.palette.neutralPrimary,
        marginLeft: 'auto',
        marginTop: '2px',
        marginRight: '2px',
        marginBottom: '2px'
      },
      rootHovered: {
        color: theme.palette.neutralDark,
      },
    };

    let popupUrl: string = (this.props.popupUrl === undefined || this.props.popupUrl === null) ? window.location.protocol + "//" + window.location.host : this.props.popupUrl;
    let url: string = popupUrl.concat("?env=WebView");

    if (popupUrl.includes("?")) {
      if (!popupUrl.includes("?env=") && !popupUrl.includes("&env=")) {
        url = popupUrl.concat("&env=WebView");
      }
    }

    let btn: any = null;

    let showIcon: boolean = (this.props.showIcon === undefined || this.props.showIcon === null) ? false : this.props.showIcon;
    let showTextLabel: boolean = (this.props.showTextLabel === undefined || this.props.showTextLabel === null) ? false : this.props.showTextLabel;
    let iconName: string = (this.props.iconName === undefined || this.props.iconName === null) ? "" : this.props.iconName;
    let buttonText: string = (this.props.buttonText === undefined || this.props.buttonText === null) ? "" : this.props.buttonText;

    const btnIcon: IIconProps = { iconName: this.props.iconName };
    if (showIcon === true && showTextLabel === true && iconName !== "") {
      btn = (<ActionButton styles={iconButtonStyles} onClick={() => this.setState({ isModalOpen: true })} iconProps={btnIcon} allowDisabledFocus disabled={false} checked={true}>{buttonText}</ActionButton>);
    }
    else if (showIcon === true && showTextLabel === false && iconName !== "") {
      btn = (<IconButton styles={iconButtonStyles} onClick={() => this.setState({ isModalOpen: true })} iconProps={btnIcon} title={buttonText} ariaLabel={buttonText} disabled={false} checked={true} />);
    }
    else {
      btn = (<PrimaryButton onClick={() => this.setState({ isModalOpen: true })}>{buttonText}</PrimaryButton>);
    }

    // <PrimaryButton onClick={() => this.setState({ isModalOpen: true })}>{this.props.buttonText}</PrimaryButton>
    return (
      <div className={contentStyles.controlwrapper}>
        {btn}
        <Modal
          titleAriaId="athenapopuptitleid"
          isOpen={this.state.isModalOpen === true}
          onDismiss={() => this.setState({ isModalOpen: false })}
          isBlocking={false}
          containerClassName={contentStyles.container}
          dragOptions={undefined}
          className={contentStyles.nomargin}
        >
          <div className={contentStyles.header}>
            <IconButton styles={iconButtonStyles} iconProps={cancelIcon} ariaLabel={this.props.closeButtonText} onClick={() => this.setState({ isModalOpen: false })} />
          </div>
          <span id="athenapopuptitleid" className={contentStyles.nomargin}></span>
          <div className={contentStyles.iframebox}>
            <iframe src={url} name="athenapopupiframeid" allowFullScreen={true} className={contentStyles.iframe}></iframe>
          </div>
        </Modal>
      </div>
    );
  }
}
