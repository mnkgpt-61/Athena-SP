import { WebPartContext } from "@microsoft/sp-webpart-base";
export interface IAthenaPopUpNotificationProps {
  context: WebPartContext;
  listName:string;
  catcheDuration:any;
  displayMode:boolean;
  selectedID:number;
}
