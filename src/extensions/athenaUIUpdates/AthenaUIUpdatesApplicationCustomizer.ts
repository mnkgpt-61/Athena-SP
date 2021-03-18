import { override } from '@microsoft/decorators';
import {
  BaseApplicationCustomizer
} from '@microsoft/sp-application-base';
import { SPPermission } from '@microsoft/sp-page-context';
import * as strings from 'AthenaUIUpdatesApplicationCustomizerStrings';

export interface IAthenaUIUpdatesApplicationCustomizerProperties {

}

export default class AthenaUIUpdatesApplicationCustomizer
  extends BaseApplicationCustomizer<IAthenaUIUpdatesApplicationCustomizerProperties> {

  @override
  public onInit(): Promise<void> {
    const admin = this.context.pageContext.web.permissions.hasAllPermissions(SPPermission.fullMask);
    const canEdit = this.context.pageContext.web.permissions.hasAnyPermissions(SPPermission.manageWeb);
    const canView = this.context.pageContext.web.permissions.hasPermission(SPPermission.viewPages);
    if(!admin && !canEdit && canView){
      if(( document.querySelector("[id=spCommandBar]") !== null && document.querySelector("[id=spCommandBar]") !== undefined)){
        (document.querySelector("[id=spCommandBar]") as any).style.height = "0px";
      }
    }

    return Promise.resolve();
  }
}
