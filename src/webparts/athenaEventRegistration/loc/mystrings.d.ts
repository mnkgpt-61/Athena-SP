declare interface IAthenaEventRegistrationWebPartStrings {
  PropertyPaneDescription: string;
  BasicGroupName: string;
  RedirectURLFieldLabel: string;
  AllDayDateFormat: string;
  LocalizedTimeFormat: string;
  SuccessTitle:string;
  SuccessSubTitle:string;
  listNameLabel: string;
  registerMessage:string;
  registerBtn:string;
  backBtn:string;
}

declare module 'AthenaEventRegistrationWebPartStrings' {
  const strings: IAthenaEventRegistrationWebPartStrings;
  export = strings;
}
