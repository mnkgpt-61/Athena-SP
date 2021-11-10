/* istanbul ignore file */
declare interface IAthenaTextWebPartStrings {
  PropertyPaneDescription: string;
  BasicGroupName: string;
  DisplayesTextFieldLabel: string;
  StyleFieldLabel: string;
  LayoutFieldLabel: string;
}

declare module 'AthenaTextWebPartStrings' {
  const strings: IAthenaTextWebPartStrings;
  export = strings;
}
