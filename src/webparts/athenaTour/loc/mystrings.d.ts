declare interface IAthenaTourWebPartStrings {
  ButtonFieldLabel: string;
  PropertyPaneDescription: string;
  BasicGroupName: string;
  tourStepsLabel:string;
  panelHeaderLabel:string;
  buttonLabel:string;
  webPartColTitle:string;
  descriptionColTitle:string;
  placeholderIconText:string;
  placeholderDescription:string;
  placeholderButton:string;
}

declare module 'AthenaTourWebPartStrings' {
  const strings: IAthenaTourWebPartStrings;
  export = strings;
}
