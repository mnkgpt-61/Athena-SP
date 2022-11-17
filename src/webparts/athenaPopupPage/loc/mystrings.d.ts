declare interface IAthenaPopupPageWebPartStrings {
  PropertyPaneDescription: string;
  BasicGroupName: string;
  ButtonLabel: string;
  PopupUrlLabel: string;
  FilePickerLabel: string;
  FilePickerButtonLabel: string;
  CloseButtonLabel: string;

  ShowIconInCornerLabel: string;
  SetWidthLabel: string;
  SetHeightLabel: string;

  IconNameDescription: string;
  IconNameLabel: string;
  ShowIconLabel: string;
  ShowTextLabel: string;
  FlowLocationLabel: string;

  AppLocalEnvironmentSharePoint: string;
  AppLocalEnvironmentTeams: string;
  AppSharePointEnvironment: string;
  AppTeamsTabEnvironment: string;
}

declare module 'AthenaPopupPageWebPartStrings' {
  const strings: IAthenaPopupPageWebPartStrings;
  export = strings;
}
