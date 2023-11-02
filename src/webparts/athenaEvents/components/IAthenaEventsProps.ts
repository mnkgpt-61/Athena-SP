import { WebPartContext } from "@microsoft/sp-webpart-base";
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { DisplayMode } from "@microsoft/sp-core-library";
import { ICalendarService } from "../../../models/ICalendarService";

export interface IAthenaEventsProps {

  context : WebPartContext;
  listName : string;
  WPTitle: string;
  displayMode: DisplayMode;
  provider: ICalendarService;
  updateProperty: (value: string) => void;
  themeVariant: IReadonlyTheme;
  clientWidth: number;
  isConfigured: boolean;
  category:string;
  template:string;
  listfielddata:any;
}