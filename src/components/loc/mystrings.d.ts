declare interface IShowConfigureStrings {
  PlaceholderIconText: string;
  PlaceholderDescription: string;
  PlaceholderButton: string;
}

declare module 'ShowConfigureStrings' {
  const strings: ShowConfigureStrings;
  export = strings;
}
