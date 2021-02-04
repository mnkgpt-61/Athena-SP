declare interface IAthenaListRollupWebPartStrings {
  PropertyPaneDescription: string;
  listGroupName: string;
  itemCountLabel: string;

  templateGroupName: string;
  DescriptionFieldLabel: string;
  listNameFieldLabel: string;
  templateNameFieldLabel: string;
  ddlSelectListDefaultLabel: string;
  ddlSelectTemplateDefaultLabel: string;
  ddlSelectOrderByDefaultLabel: string;
  ddlSelectOrderDirectionDefaultLabel: string;
  OrderAscLabel: string;
  OrderDescLabel: string;
  OrderByFieldLabel: string;
  LoadingMessage: string;
  filterGroupName: string;

  FilterParameterButtonLabel: string;
  FieldManagedProperty: string;
  FieldCondition: string;
  FieldConditionEqual: string;
  FieldConditionNotEqual: string;
  FieldConditionBeginsWith: string;
  FieldConditionContains: string;
  FieldSearchValue: string;
  FieldOpeartor: string;
  FilterByFieldLabel: string;
}

declare module 'AthenaListRollupWebPartStrings' {
  const strings: IAthenaListRollupWebPartStrings;
  export = strings;
}
