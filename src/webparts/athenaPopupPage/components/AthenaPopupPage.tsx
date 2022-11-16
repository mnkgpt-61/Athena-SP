import * as React from 'react';
import styles from './AthenaPopupPage.module.scss';
import { IAthenaPopupPageProps } from './IAthenaPopupPageProps';
import { PrimaryButton, getTheme, mergeStyleSets, FontWeights, Modal, IIconProps, IconButton, IButtonStyles } from 'office-ui-fabric-react';

const cancelIcon: IIconProps = { iconName: 'Cancel' };

const theme = getTheme();
const contentStyles = mergeStyleSets({
  container: {
    display: 'flex',
    flexFlow: 'column nowrap',
    alignItems: 'stretch',
    width: '90%',
    height: '90%'
  },
  header: [
    // eslint-disable-next-line deprecation/deprecation
    theme.fonts.xLargePlus,
    {
      flex: '1 1 auto',
      borderBottom: `2px solid ${theme.palette.themePrimary}`,
      color: theme.palette.neutralPrimary,
      display: 'flex',
      alignItems: 'right',
      fontWeight: FontWeights.semibold,
      padding: '0px 0px 0px 0px',
    },
  ],
  iframebox: {
    display: 'flex',
    flexFlow: 'column nowrap',
    alignItems: 'stretch',
    width: '100%',
    height: '95%',
    'overflow-y': 'auto',
    'overflow-x': 'hidden'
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
    const { popupUrl, buttonText, closeButtonText } = this.props;

    let url: string = popupUrl + "?env=WebView";
    return (
      <div className={contentStyles.nomargin}>
        <PrimaryButton onClick={() => this.setState({ isModalOpen: true })}>{buttonText}</PrimaryButton>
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
            <IconButton styles={iconButtonStyles} iconProps={cancelIcon} ariaLabel={closeButtonText} onClick={() => this.setState({ isModalOpen: false })} />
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
