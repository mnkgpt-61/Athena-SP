import { WebPartContext } from "@microsoft/sp-webpart-base";
export interface IAthenaHidePageTitleProps {
  description: string;
  hidePageTitle: string;
  pageNavigation:boolean;
  currentPageId:number;
  context: WebPartContext;
  hidepageNavigationInMobile:boolean;
}
