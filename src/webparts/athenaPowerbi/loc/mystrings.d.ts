declare interface IAthenaPowerbiWebPartStrings {
  PropertyPaneDescription: string;
  ReportGroupName: string;
  MyReportGroupName: string;
  ReportPropGroupName: string;
  ReportSizeGroupName: string;
  DescriptionFieldLabel: string;
  ReportIdFieldLabel: string;
  GroupIdFieldLabel: string;
  ReportFixedHeightLabel: string;
  ReportHeightOnMobileLabel: string;
}

declare module 'AthenaPowerbiWebPartStrings' {
  const strings: IAthenaPowerbiWebPartStrings;
  export = strings;
}