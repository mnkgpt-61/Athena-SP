import * as React from 'react';
import styles from './AthenaPopUpNotification.module.scss';
import { IAthenaPopUpNotificationProps } from './IAthenaPopUpNotificationProps';
import { IAthenaPopUpNotificationState } from './IAthenaPopUpNotificationState';
//import { Dialog} from 'office-ui-fabric-react';
import DOMPurify from 'dompurify';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { LocalStorageCache } from '../../../framework/cache/LocalStorageCache';
//import Dialog from 'office-ui-fabric-react/lib/Dialog';
const DialogControl = React.lazy(() => import('office-ui-fabric-react/lib/Dialog').then(({ Dialog }) => ({ default: Dialog })));

/**
 * Joins CSS classes together
 * @param args CSS classes
 */
function css(...args: string[]) {
  return args.join(' ');
}
export default class AthenaPopUpNotification extends React.Component<IAthenaPopUpNotificationProps, IAthenaPopUpNotificationState> {
  constructor(props: IAthenaPopUpNotificationProps,) {
    super(props);
    this.state = {
      dialogItems: [],
      title: "",
      openDialog: false,
    };
  }
  public dialogStyles = { main: { maxWidth: 800 } };
  public componentDidMount() {
    if (this.props.catcheDuration != "0") {
      const localCache = new LocalStorageCache();
      let expirySurveyPopup="expirySurveyPopup_"+this.props.selectedID;
      let expiryDate = localCache.get(expirySurveyPopup);
      if (expiryDate == null) {
        var expiryTime = new Date();
        expiryTime.setHours(24 * this.props.catcheDuration, 0, 0);
        let hideMessage="Hide Message_"+this.props.selectedID;
        localCache.add(expirySurveyPopup, hideMessage, expiryTime);
        this.getDialogItems();
      }
    }
    else {
      this.getDialogItems();
    }
  }
  public handleClose = () => () => {
    this.setState({ openDialog: false });
  }

  public async getDialogItems() {
    try {
      let today: string = (new Date()).toISOString();
      today = `${today.substring(0, today.indexOf('T'))}T00:00:00Z`;
      const responseListData: any = await this.getAllListData(today);
      if (responseListData.value.length > 0) {
        responseListData.value.forEach(element => {
          this.setState({ title: element.Title });
        });
        debugger;
        this.setState({ dialogItems: responseListData.value });
        this.setState({ openDialog: true });
      }
      else {
        this.setState({ openDialog: false });
      }
    }
    catch (err) {
      console.error("Athena PopUp Notification: [ERROR] Error getting dialog items from List: [" + err + "]");
      return null;
    }
  }

  private async getAllListData(today): Promise<any> {
    try {
      return this.props.context.spHttpClient.get(
        this.props.context.pageContext.web.absoluteUrl +
        "/_api/web/lists/GetByTitle('" + this.props.listName + "')/Items?$filter=(ID eq'" + this.props.selectedID + "') and (AthenaStartDate le datetime'" + today + "') and (AthenaEndDate ge datetime'" + today + "') and AthenaNotificationEnabled eq 1')&$top=2000",
        SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          return response.json();
        });
    }
    catch (err) {
      console.error("Athena PopUp Notification: [ERROR] Error getting Data from List: [" + err + "]");
      return null;
    }
  }


  public render(): React.ReactElement<IAthenaPopUpNotificationProps> {
    const isEditMode = this.props.displayMode;
    return (
      <div>
        <React.Suspense fallback={<div>LOADING...</div>}>
        {isEditMode ? <div className={styles.athenaPopUpTitle}>Web part for the Popup Notification. Open Configuration panel.</div> :
          <DialogControl
            hidden={!this.state.openDialog}
            isBlocking={this.state.openDialog}
            onDismiss={this.handleClose()}
            title={DOMPurify.sanitize(this.state.title)}
            styles={this.dialogStyles}>
            {this.state.dialogItems.map(item => (
              <div>
                <div dangerouslySetInnerHTML={{ __html: DOMPurify.sanitize(item.AthenaMessage) }} />
              </div>
            ))}
          </DialogControl>
        }
        </React.Suspense>
      </div>
    );
  }
}
