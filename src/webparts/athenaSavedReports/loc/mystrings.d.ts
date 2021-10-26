/* istanbul ignore file */
declare interface IAthenaSavedReportsWebPartStrings {
  PropertyPaneDescription: string;
  BasicGroupName: string;
  LoadingMessage: string;
  ErrorLoadingListData: string;
  
  ddlSelectTemplateDefaultLabel: string;

  templateGroupName: string;
  templateNameFieldLabel: string;
}

declare module 'AthenaSavedReportsWebPartStrings' {
  const strings: IAthenaSavedReportsWebPartStrings;
  export = strings;
}
