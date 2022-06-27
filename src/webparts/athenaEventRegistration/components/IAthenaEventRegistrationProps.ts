import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IAthenaEventRegistrationProps {
  context: WebPartContext;
  UserMail: string;
  UserId: number;
  EventId: number;
  RedirectUrl: string;
  listName: string;
  eventSourceList: string;
}
