import * as React from 'react';
import { IAthenaPopupPageProps } from './IAthenaPopupPageProps';
import { PrimaryButton, getTheme, mergeStyleSets, FontWeights, Modal, IIconProps, IconButton, IButtonStyles } from 'office-ui-fabric-react';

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

    let floatValue = this.props.flowRight ? 'right': 'left';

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
        float: floatValue;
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

    console.log("POPUPURL: " + url);

    return (
      <div className={contentStyles.controlwrapper}>
        <PrimaryButton onClick={() => this.setState({ isModalOpen: true })}>{this.props.buttonText}</PrimaryButton>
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
