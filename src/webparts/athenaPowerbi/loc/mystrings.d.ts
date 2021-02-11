declare interface IAthenaPowerbiWebPartStrings {
  PropertyPaneDescription: string;
  ReportGroupName: string;
  MyReportGroupName: string;
  ReportPropGroupName: string;
  ReportSizeGroupName: string;
  DescriptionFieldLabel: string;
  ReportIdFieldLabel: string;
  WorkspaceIdFieldLabel: string;
  ReportFixedHeightLabel: string;
  ReportFixedHeightMobileLabel: string;
}

declare module 'AthenaPowerbiWebPartStrings' {
  const strings: IAthenaPowerbiWebPartStrings;
  export = strings;
}