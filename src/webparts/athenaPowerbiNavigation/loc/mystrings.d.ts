/* istanbul ignore file */
declare interface IPBIAppNavWebPartStrings {
  FilterGroupName: string;
  DescriptionFieldLabel: string;
  FilterHeaderLabel: string;

  PanelHeaderLabel: string;
  PanelDescriptionLabel: string;
  FilterButton: string;
  PanelFilterTitle: string;
  PanelFilterValues: string;
  FilterRequiredMessage: string;
  FilterRequiredMessageNoTarget: string;
  FilterValueRequiredMessage: string;

  FilterOptionPanelHeaderLabel: string;
  FilterOptionPanelOptionLabel: string;
  FilterOptionPanelOptionFilterLabel: string;
  FilterOptionPanelOptionColumnLabel: string;
  FilterOptionPanelOptionFilterColumnLabel: string;
  FilterQueryRequiredMessage: string;

  DropDownSelectLabel: string;
  TextYes: string;
  TextNo: string;

  PlaceholderIconText: string;
  PlaceholderDescription: string;
  PlaceholderButton: string;
  PanelReportType: string;

  TypeReport: string;
  TypeSharedReport: string;
  TypeDashboard: string;
  TypeTile: string;
  TypeVisual: string;

  PanelIsDefault: string;
  PanelConfigurationValues: string;
  PanelElementTitle: string;
  PanelElementDescription:string;

  AppNavigationGroupName: string;
  NavigationButton: string;

  NavigationOptionPanelOptionReportIdColumnLabel: string;
  NavigationOptionPanelOptionSharedReportIdColumnLabel: string;
  NavigationOptionPanelOptionDashboardIdColumnLabel: string;
  NavigationOptionPanelOptionGroupIdColumnLabel: string;
  NavigationOptionPanelOptionWidthColumnLabel: string;
  NavigationOptionPanelOptionHeightColumnLabel: string;
  NavigationOptionPanelOptionTileIdhColumnLabel: string;
  NavigationOptionPanelOptionReportPageColumnLabel: string;
  NavigationOptionPanelOptionVisualNameColumnLabel: string;

  FieldLabelOrientationOfNavigation:string;
  // PropertiesPanelOptionReportIdLabel: string;
  // PropertiesPanelOptionGroupIdLabel: string;
  // PropertiesPanelOptionDashboardIdLabel: string;
  // PropertiesPanelOptionWidthLabel: string;
  // PropertiesPanelOptionHeightLabel: string;
  // PropertiesPanelOptionTileIdLabel: string;
  // PropertiesPanelOptionReportpageLabel: string;
  // PropertiesPanelOptionVisualNameLabel: string;

}

declare module 'AthenaPowerbiNavigationWebPartStrings' {
  const strings: IAthenaPowerbiNavigationWebPartStrings;
  export = strings;
}
