/* istanbul ignore file */
declare interface IAthenaPowerbiWebPartStrings {
  FieldLabelserviceNowMessageLinkText: string;
  FieldLabelserviceNowMessageLink: string;
  PropertyPaneDescription: string;

  // PowerBI Report reference
  FieldLabelPBIVisualDropdown: string;
  PropertyPaneGroupReport: string;
  PropertyPaneGroupMyReport: string;
  FieldLabelReportId: string;
  FieldLabelGroupId: string;
  FieldLabelDashboardId: string;
  FieldLabelTileId: string;
  FieldLabelReportPage: string;
  FieldLabelReportVisualName: string;
  FieldLabelReportsByGroupId: string;
  FieldLabelDashboardsByGroupId: string;
  FieldLabelTilesByDashboardId: string;
  FieldLabelVisualSearch: string;
  FieldLabelReportVisualDropdown: string;

  // Report size configuration
  FieldLabelVisualHeight: string;
  FieldLabelVisualWidth: string;
  FieldLabelTileHeight: string;
  FieldLabelTileWidth: string;
  FieldLabelDashboardHeight: string;
  FieldLabelDashboardWidth: string;
  PropertyPaneGroupReportSize: string;
  FieldLabelReportFitToScreen: string;
  FieldLabelAspectRatioDropdown: string;
  FieldLabelReportFixedHeight: string;
  FieldLabelReportFixedWidth: string;
  FieldLabelReportHeightOnMobile: string;
  FieldLabelReportHeightOnMobileUnit: string;
  FieldLabelReportFixedBackgroundColor: string;

  // Error handling
  NoAccessMessage: string;
  NoAccessLinkDefault: string;
  NoAccessLinkTextDefault: string;
  ErrorPreText: string;


  // Communication setup
  PropertyPaneGroupCommunication: string;
  FieldLabelNotAuthorizedMessageSwitch: string;
  FieldLabelNotAuthorizedMessage: string;
  FieldLabelNotAuthorizedMessageLink: string;
  FieldLabelNotAuthorizedMessageLinkText: string;

  // Link configuration
  PropertyPaneGroupLink: string;
  FieldLabelEnableReportClickLink: string;
  FieldLabelReportClickLinkUrl: string;

  // Advanced Configuration
  PropertyPaneGroupAdvancedConfiguration: string;
  PropertyPaneGroupAdvancedConfiguration: string;
  FieldLabelEnableFullScreen: string;
  FieldLabelEnableResetFilter: string;
  FieldLabelShowDetails:string;
  FieldLabelEnableHideOnMobile: string;
  FieldLabelEnablePageNavigationDesktop: string;
  FieldLabelEnableFilterPaneDesktop: string;
  FieldLabelEnableFilterPaneMobile: string;
  FieldLabelEnableTransparentBackgrounDesktop: string;
  FieldLabelEnableTransparentBackgrounMobile: string;
  FieldLabelEnableBookmarksPane: string;
  FieldLabelUseFabricURL:string;

  // Filter web part
  UserFilterWebPartLabel: string;
  UserFilterWebPartText: string;
  filterWebpartGroupName: string;
}

declare module "AthenaPowerbiWebPartStrings" {
  const strings: IAthenaPowerbiWebPartStrings;
  export = strings;
}
