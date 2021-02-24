declare interface IAthenaPowerbiWebPartStrings {
  PropertyPaneDescription: string;
  ReportGroupName: string;
  MyReportGroupName: string;
  ReportPropGroupName: string;
  ReportSizeGroupName: string;
  ErrorGroupName: string;
  DescriptionFieldLabel: string;
  ReportIdFieldLabel: string;
  GroupIdFieldLabel: string;
  ReportFixedHeightLabel: string;
  ReportHeightOnMobileLabel: string;
  NoAccessLabel: string;
  ControlTowerSwitchLabel: string;
  ControlTowerLinkLabel: string;
}

declare module 'AthenaPowerbiWebPartStrings' {
  const strings: IAthenaPowerbiWebPartStrings;
  export = strings;
}