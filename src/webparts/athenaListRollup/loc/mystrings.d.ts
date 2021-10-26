/* istanbul ignore file */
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
  filterWebpartGroupName: string;

  FilterParameterButtonLabel: string;
  FieldColumnNameLabel: string;
  FieldCondition: string;
  FieldConditionEQ: string;
  FieldConditionNE: string;
  FieldConditionGT: string;
  FieldConditionGE: string;
  FieldConditionLT: string;
  FieldConditionLE: string;
  FieldFilterValue: string;
  FieldOpeartor: string;
  FilterByFieldLabel: string;

  IncludeLikesLabel: string;
  FavoritesButton: string;

  ErrorLoadingListData: string;

  UserFilterWebPartLabel: string;
  UserFilterWebPartText: string;
  PlaceholderIconText: string;
  PlaceholderDescription: string;
  PlaceholderButton: string;
  EnableAudienceTargetFieldLabel:string;
}

declare module 'AthenaListRollupWebPartStrings' {
  const strings: IAthenaListRollupWebPartStrings;
  export = strings;
}
