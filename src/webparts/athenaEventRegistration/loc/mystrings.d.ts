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
  SuccessWaiting:string;
  cancelBtn:string;
  EnrolledStatus:string;
  WaitingStatus:string;
  OnHoldStatus:string;
  SuccessOnHold:string;
  CancelStatus:string;
  CancelRegistrationSubTitle:string;
  CancelRegistrationTitle:string;
  registerCancelMessage:string;
  CancelConfirm:string;
  OK:string;
  Yes:string;
  LoadingText:string;
  CancelTitle:string;
  No:string;
}

declare module 'AthenaEventRegistrationWebPartStrings' {
  const strings: IAthenaEventRegistrationWebPartStrings;
  export = strings;
}
