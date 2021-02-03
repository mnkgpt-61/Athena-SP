declare interface IAthenaListRollupWebPartStrings {
  PropertyPaneDescription: string;
  listGroupName: string;
  templateGroupName: string;
  DescriptionFieldLabel: string;
  listNameFieldLabel: string;
  templateNameFieldLabel: string;
  ddlSelectListDefaultLabel: string;
  ddlSelectTemplateDefaultLabel: string;
  LoadingMessage: string;
}

declare module 'AthenaListRollupWebPartStrings' {
  const strings: IAthenaListRollupWebPartStrings;
  export = strings;
}
