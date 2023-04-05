/* istanbul ignore file */
declare interface IAthenaAlertsWebPartStrings {
  PropertyPaneDescription: string;
  BasicGroupName: string;
  redirectUrlLabel: string;
  listNameLabel: string;
  listItemsCountLabel: string;
  bgColorCriticalLabel: string;
  bgColorInformationLabel: string;
  incidentReportNotificationsGroupName:string;
  reportPageAlertLabel:string;
  alertPriorityLow:string;
  alertPriorityMedium:string;
  alertPriorityCritical:string;
}

declare module 'AthenaAlertsWebPartStrings' {
  const strings: IAthenaAlertsWebPartStrings;
  export = strings;
}
