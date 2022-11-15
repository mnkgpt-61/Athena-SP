// import * as React from 'react';
// import { useId, useBoolean } from '@fluentui/react-hooks';
// import styles from './AthenaPopupPage.module.scss';
// import { IAthenaPopupPageProps } from './IAthenaPopupPageProps';
// import { escape } from '@microsoft/sp-lodash-subset';

// import { Callout, ActionButton, PrimaryButton, createTheme, ITheme, TextField, getTheme, mergeStyleSets, FontWeights, ContextualMenu, Toggle, Modal, IDragOptions, IIconProps, Stack, IStackProps, DefaultButton, IconButton, IButtonStyles } from 'office-ui-fabric-react';


// const cancelIcon: IIconProps = { iconName: 'Cancel' };

// const theme = getTheme();
// const contentStyles = mergeStyleSets({
//     container: {
//         display: 'flex',
//         flexFlow: 'column nowrap',
//         alignItems: 'stretch',
//     },
//     header: [
//         // eslint-disable-next-line deprecation/deprecation
//         theme.fonts.xLargePlus,
//         {
//             flex: '1 1 auto',
//             borderTop: `4px solid ${theme.palette.themePrimary}`,
//             color: theme.palette.neutralPrimary,
//             display: 'flex',
//             alignItems: 'center',
//             fontWeight: FontWeights.semibold,
//             padding: '12px 12px 14px 24px',
//         },
//     ],
//     body: {
//         flex: '4 4 auto',
//         padding: '0 24px 24px 24px',
//         overflowY: 'hidden',
//         selectors: {
//             p: { margin: '14px 0' },
//             'p:first-child': { marginTop: 0 },
//             'p:last-child': { marginBottom: 0 },
//         },
//     },
// });
// const stackProps: Partial<IStackProps> = {
//     horizontal: true,
//     tokens: { childrenGap: 40 },
//     styles: { root: { marginBottom: 20 } },
// };
// const iconButtonStyles: Partial<IButtonStyles> = {
//     root: {
//         color: theme.palette.neutralPrimary,
//         marginLeft: 'auto',
//         marginTop: '4px',
//         marginRight: '2px',
//     },
//     rootHovered: {
//         color: theme.palette.neutralDark,
//     },
// };

// // https://developer.microsoft.com/en-us/fluentui#/controls/web/modal
// export const AthenaPopupModalFunction: React.FunctionComponent = () => {
//     const isDraggable: boolean = false;

//     let isModalOpen: boolean = false;

//     // const {
//     //   popupUrl,
//     //   buttonText,
//     //   isDarkTheme,
//     //   environmentMessage,
//     //   hasTeamsContext,
//     //   userDisplayName
//     // } = this.props;

//     // const titleId = useId('title');

//     return (
//         <section className={`${styles.athenaPopupPage}`}>
//             {/* <div className={styles.welcome}>
//           <img alt="" src={isDarkTheme ? require('../assets/welcome-dark.png') : require('../assets/welcome-light.png')} className={styles.welcomeImage} />
//           <h2>Well done, {escape(userDisplayName)}!</h2>
//           <div>{environmentMessage}</div>
//           <div>Web part property value: <strong>{escape(popupUrl)}</strong></div>
//         </div> */}
//             <div>
//                 <h3>Welcome to SharePoint Framework!</h3>
//                 <p>
//                     The SharePoint Framework (SPFx) is a extensibility model for Microsoft Viva, Microsoft Teams and SharePoint. It's the easiest way to extend Microsoft 365 with automatic Single Sign On, automatic hosting and industry standard tooling.
//                 </p>
//                 <DefaultButton onClick={() => isModalOpen = true} text="OPEN DIALOG" />

//                 <Modal
//                     titleAriaId="MYTITLE"
//                     isOpen={isModalOpen}
//                     onDismiss={() => isModalOpen = false}
//                     isBlocking={false}
//                     containerClassName={contentStyles.container}
//                     dragOptions={undefined}
//                 >
//                     <iframe src="https://m365x78790616.sharepoint.com/sites/ATHENA/SitePages/REPORTS-AND-DASHBOARDS.aspx" name="myiFrame" height="400px" width="600px"></iframe>

//                     <div className={contentStyles.header}>
//                         <span id="MYTITLE">Lorem Ipsum</span>
//                         <IconButton
//                             styles={iconButtonStyles}
//                             iconProps={cancelIcon}
//                             ariaLabel="Close popup modal"
//                             onClick={() => isModalOpen = false}
//                         />
//                     </div>
//                 </Modal>
//             </div>
//         </section>
//     );
// }

