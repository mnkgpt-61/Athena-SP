import { ApplicationInsights } from "@microsoft/applicationinsights-web";
import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IAthenaEventRegistrationProps {
  context:WebPartContext;
  UserMail:string;
  UserId:number;
  EventId:number;
  RedirectUrl:string;
  listName : string;
  eventSourceList:string;
  appInsightsProperty:ApplicationInsights;
}
