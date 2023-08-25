import * as React from 'react';
import styles from './AthenaEventRegistration.module.scss';
import { IAthenaEventRegistrationProps } from './IAthenaEventRegistrationProps';
import { IAthenaEventRegistrationState } from "./IAthenaEventRegistrationState";
//import { Spinner, SpinnerSize, PrimaryButton, Stack, IStackTokens, Icon, css,mergeStyles,DialogFooter, DialogType } from 'office-ui-fabric-react';
import DOMPurify from "dompurify";
import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions, MSGraphClient } from '@microsoft/sp-http';
import * as strings from 'AthenaEventRegistrationWebPartStrings';
import * as moment from "moment-timezone";
//import { Dialog } from 'office-ui-fabric-react';
import { ApplicationInsights, SeverityLevel } from '@microsoft/applicationinsights-web';
import { LocalStorageCache } from '../../../framework/cache/LocalStorageCache';
import { Constants } from '../../../framework/Constants';
import * as ListService from '../../../services/ListService';
import Dialog, { DialogFooter, DialogType } from 'office-ui-fabric-react/lib/Dialog';
import { IStackTokens, Stack } from 'office-ui-fabric-react/lib/Stack';
import { mergeStyles } from 'office-ui-fabric-react/lib/Styling';
import { SpinnerSize } from 'office-ui-fabric-react/lib/Spinner';
const PrimaryButtonControl = React.lazy(() => import('office-ui-fabric-react/lib/Button').then(({ PrimaryButton }) => ({ default: PrimaryButton })));
const IconControl = React.lazy(() => import('office-ui-fabric-react/lib/Icon').then(({ Icon }) => ({ default: Icon })));
const SpinnerControl = React.lazy(() => import('office-ui-fabric-react/lib/Spinner').then(({ Spinner }) => ({ default: Spinner })));
//const SpinnerSizeControl = React.lazy(() => import('office-ui-fabric-react/lib/Spinner').then(({ SpinnerSize }) => ({ default: SpinnerSize })));
import { css } from 'office-ui-fabric-react/lib/Utilities';
const blockOverlayClick = {
  isBlocking: true,
};
let dialogContentinfo = {
  type: DialogType.largeHeader,
  title: strings.SuccessTitle,
  subText: strings.SuccessSubTitle
};
const stackTokens: IStackTokens = { childrenGap: 20 };
const DetailsIconClass = mergeStyles({
  fontSize: 20,
  paddingRight: '2rem',
  flexshrink: 0,
});

var UserTimeZone = moment.tz.guess();
var userTZName = moment.tz(UserTimeZone).zoneAbbr();
export default class AthenaEventRegistration extends React.Component<IAthenaEventRegistrationProps, IAthenaEventRegistrationState> {
  public _appInsightsErrorLog: ApplicationInsights;
  constructor(props: IAthenaEventRegistrationProps, state: IAthenaEventRegistrationState) {
    super(props);
    if (this.props.listName != null)
      this.checkRegisteredUser();
    this.state = {
      Event: {
        title: "",
        start: null,
        end: null,
        allDay: false,
        category: "",
        location: "",
        description: "",
        url: "",
        athenaEventOrganizerId: 0,
        maximunCapacity: 0,
        isApprovalRequired: false
      },
      disabled: false,
      disabledRegistration: true,
      isLoading: false,
      isShow: false,
      registerMsg: null,
      isProceed: true,
      noofPersonsEnrolled: 0,
      nextWaitingNumber: 0,
      RegistrationStatus: null,
      UserWaitingNumber: 0,
      EventRegisterItemId: 0,
      NextUserRegisterItemId: 0,
      NextUserRegisterUserId: 0,
      UpdateNoofPersonsEnrolled: 0,
      hideConfirmDialog: true
    };
    if (this.props.EventId.toString() != 'NaN')
      this.getEventDetails();
    this.InitiateApplicationInsight();
  }

  public InitiateApplicationInsight = async (): Promise<void> => {
    const localCache = new LocalStorageCache();
    let aiErrorLogConnectionstring = localCache.get(Constants.workspaceAIErrorLogConnectionstring + this.props.context.pageContext.web.absoluteUrl.split("sites/")[1]);
    if (aiErrorLogConnectionstring == null) {
      let dataService = new ListService.ListService(this.props.context, this.props.context.serviceScope);
      await dataService.getConfigFilesFromFolder(this.props.context.pageContext.web.absoluteUrl, this.props.context.pageContext.web.serverRelativeUrl + Constants.configUrl, Constants.workspaceAIErrorLogConnectionstring)
        .then((keyFetched: string) => {
          aiErrorLogConnectionstring = keyFetched;
          this._appInsightsErrorLog = new ApplicationInsights({ config: { connectionString: aiErrorLogConnectionstring } });
          this._appInsightsErrorLog.loadAppInsights();
        })
        .catch((err) => {
          console.error("ERROR Getting Config json: " + JSON.stringify(err));
        });
    }
    else {
      this._appInsightsErrorLog = new ApplicationInsights({ config: { connectionString: aiErrorLogConnectionstring } });
      this._appInsightsErrorLog.loadAppInsights();
    }
  }
  public dialogStyles = { main: { maxWidth: 800 } };
  public render(): React.ReactElement<IAthenaEventRegistrationProps> {
    let offset = moment().utcOffset();
    let start: any = this.state.Event.start;
    let end: any = this.state.Event.end;
    const startDate: moment.Moment = moment.utc(start).utcOffset(offset);
    const startstring: string = this.state.Event.allDay ? startDate.format(strings.AllDayDateFormat) : startDate.format(strings.LocalizedTimeFormat);
    const endDate: moment.Moment = moment.utc(end).utcOffset(offset);
    const endstring: string = this.state.Event.allDay ? startDate.format(strings.AllDayDateFormat) : endDate.format(strings.LocalizedTimeFormat);
    
    return (
      <React.Suspense fallback={<div>LOADING...</div>}>
      <div className={styles.athenaEventRegistration}>
        <div style={{ display: (this.state.isLoading ? 'block' : 'none') }}>
          <SpinnerControl label={strings.LoadingText} size={SpinnerSize.large} />
        </div>
        <div>
          <Dialog
            hidden={!this.state.isShow}
            isBlocking={this.state.isShow}
            dialogContentProps={dialogContentinfo}
            styles={this.dialogStyles}
            modalProps={blockOverlayClick}>
            <DialogFooter>
              <PrimaryButtonControl onClick={this._navigatePage} text={strings.OK} />
            </DialogFooter>
          </Dialog>
          <Dialog
            hidden={this.state.hideConfirmDialog}
            onDismiss={this.handleClose}
            dialogContentProps={{
              type: DialogType.close,
              subText: strings.CancelConfirm,
              title: strings.CancelTitle,

            }}
            modalProps={{
              isBlocking: false,
              styles: { main: { maxWidth: 300 } },
            }}
          >
            <DialogFooter>
              <PrimaryButtonControl onClick={this._closeDialog} text={strings.Yes} />
              <PrimaryButtonControl onClick={this.handleClose} text={strings.No} />
            </DialogFooter>
          </Dialog>
        </div>
        <div style={{ display: ((this.state.isShow || this.state.isLoading) ? 'none' : 'block') }} >
          <div className={styles.TitleMaindiv}>
            <div className={styles.TitleContainer}>
              <div className={styles.Titlediv}>
                <div style={{ display: 'flex', flexDirection: 'column', justifyContent: 'flex-end' }}>
                  <div className={styles.Title}>{this.state.Event.title}</div>
                </div>
              </div>
            </div>
          </div>
          <div className={styles.DetailsContainer}>
            <div className={styles.Details}>
              <div>
                <section className={styles.DetailsSection}>
                  <IconControl iconName='Calendar' className={DetailsIconClass} />
                  <div >
                    <p style={{ margin: 0 }}> {startstring} ( {userTZName} )</p>
                    <p style={{ margin: 0 }} > - {endstring} ( {userTZName} )</p>
                  </div>
                </section>
                <section className={styles.DetailsSection}>
                  <IconControl iconName='POI' className={DetailsIconClass} />
                  <div >
                    <p style={{ margin: 0 }}> {this.state.Event.location}</p>
                  </div>
                </section>
                <section className={styles.DetailsSection}>
                  <IconControl iconName='WebComponents' className={DetailsIconClass} />
                  <div >
                    <p style={{ margin: 0 }}> {this.state.Event.category}</p>
                  </div>
                </section>
                <section className={styles.DetailsSection}>
                  <IconControl iconName='PeopleAdd' className={DetailsIconClass} />
                  <div >
                    <p style={{ margin: 0 }}> {this.state.noofPersonsEnrolled}- Persons Enrolled</p>
                  </div>
                </section>
                <section className={styles.DetailsSection}>
                  <IconControl iconName='People' className={DetailsIconClass} />
                  <div >
                    <p style={{ margin: 0 }}> {this.state.Event.maximunCapacity}- Maximum Capacity of Event</p>
                  </div>
                </section>
              </div>
            </div>
            <section className={css(styles.Details, styles.DetailsSection)} >
              <IconControl iconName='BulletedList' className={DetailsIconClass} />
              <div>
                <div dangerouslySetInnerHTML={{ __html: DOMPurify.sanitize(this.state.Event.description) }} />
              </div>
            </section>
            <section>
              <div>
                <Stack horizontal tokens={stackTokens} >
                  <PrimaryButtonControl className={styles.RegFormButton} text={strings.registerBtn} onClick={this._OnRegister} disabled={this.state.disabled} />
                  <PrimaryButtonControl className={styles.RegFormButton} text={strings.cancelBtn} onClick={this._OnCancel} disabled={this.state.disabledRegistration} />
                  <PrimaryButtonControl className={styles.RegFormButton} text={strings.backBtn} onClick={this._OnBack} />
                </Stack>
                <div style={{ marginTop: "2em", color: "green" }}>
                  {this.state.registerMsg}
                </div>
              </div>
            </section>

          </div>
        </div>

      </div>
      </React.Suspense>
    );
  }
  public checkRegisteredUser = async (): Promise<void> => {
    return this.props.context.spHttpClient.get(
      this.props.context.pageContext.web.absoluteUrl +
      "/_api/web/lists/getbytitle('" + this.props.listName + "')/Items/?$expand=AthenaEventAttendees&$select=AthenaEventID,AthenaEventAttendees/EMail,AthenaEventAttendees/ID,AthenaAttendeesStatus,ID&$filter=AthenaEventID eq " + this.props.EventId + " and AthenaEventAttendees/ID eq '" + this.props.UserId + "'",
      SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        return response.json();
      })
      .then((jsonResponse: any) => {
        if (jsonResponse.value.length > 0 && jsonResponse.value) {
          let AttendeeMail = jsonResponse.value[0].AthenaEventAttendees['EMail'];
          if (AttendeeMail.toLowerCase() == this.props.UserMail.toLowerCase()) {
            if (jsonResponse.value[0].AthenaAttendeesStatus == strings.CancelStatus) {
              this.setState({
                disabled: true,
                disabledRegistration: true,
                registerMsg: strings.registerCancelMessage,
                isProceed: false,
                RegistrationStatus: jsonResponse.value[0].AthenaAttendeesStatus,
                EventRegisterItemId: jsonResponse.value[0].ID
              });
            }
            else
              this.setState({
                disabled: true,
                disabledRegistration: false,
                registerMsg: strings.registerMessage,
                isProceed: false,
                RegistrationStatus: jsonResponse.value[0].AthenaAttendeesStatus,
                EventRegisterItemId: jsonResponse.value[0].ID
              });
          }
          else {
            this.setState({
              disabled: false,
              disabledRegistration: true,
              registerMsg: "",
              isProceed: true,
              RegistrationStatus: jsonResponse.value[0].AthenaAttendeesStatus,
              EventRegisterItemId: jsonResponse.value[0].ID
            });
          }
        }

      })
      .catch(error => {
        console.log("Error while fetching data from list");
        this._appInsightsErrorLog.trackException({ exception: new Error(error), severityLevel: SeverityLevel.Error, properties: { email: this.props.context.pageContext.user.email, component: "Event Registration", method: "checkRegisteredUser", error, "Event ID": this.props.EventId } });
      });
  }
  public getEventDetails = async (): Promise<void> => {
    try {
      return this.props.context.spHttpClient.get(
        this.props.context.pageContext.web.absoluteUrl +
        "/_api/web/lists/GetByTitle('" + this.props.eventSourceList + "')/items?$filter=ID eq (" + this.props.EventId + ")",
        SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          return response.json();
        })
        .then((JsonResponse: any) => {
          let Data = JsonResponse.value[0];
          this.setState({
            Event: {
              url: null,
              title: Data.Title,
              start: Data.EventDate,
              end: Data.EndDate,
              description: Data.Description,
              allDay: Data.AllDay,
              location: Data.Location,
              category: Data.Category,
              athenaEventOrganizerId: Data.AthenaEventOrganizerId,
              maximunCapacity: Data.AthenaMaximumCapacity,
              isApprovalRequired: Data.AthenaIsApprovalrequired,
            },
            noofPersonsEnrolled: Data.AthenaNoofPersonsEnrolled,
            nextWaitingNumber: Data.AthenaCurrentWaitingNumber
          });
        });

    } catch (error) {
      if (this._appInsightsErrorLog != null)
        this._appInsightsErrorLog.trackException({ exception: new Error(error), severityLevel: SeverityLevel.Error, properties: { email: this.props.context.pageContext.user.email, component: "Event Registration", method: "getEventDetails", error, "Event ID": this.props.EventId } });
      console.error(error);
    }
  }

  private _graphClient: MSGraphClient;
  protected GetGraphClient(): Promise<MSGraphClient> {
    return this._graphClient ? Promise.resolve(this._graphClient) :
      this.props.context.msGraphClientFactory.getClient()
        .then(graphClient => {
          this._graphClient = graphClient;
          return graphClient;
        });
  }
  private _OnRegister = async (): Promise<void> => {
    this.setState({
      disabled: true
    });
    const a = await this.checkRegisteredUser();
    if (this.state.isProceed) {
      this.setState({
        isLoading: true
      });
      await this.getEventDetails();
      if (!this.state.Event.isApprovalRequired) {
        if (this.state.Event.maximunCapacity - this.state.noofPersonsEnrolled > 0) {
          let enrolledNumber = this.state.noofPersonsEnrolled + 1;
          this.setState({
            UpdateNoofPersonsEnrolled: enrolledNumber,
            RegistrationStatus: strings.EnrolledStatus
          });
          dialogContentinfo = {
            type: DialogType.largeHeader,
            title: strings.SuccessTitle,
            subText: strings.SuccessSubTitle
          };
        }
        else {
          let waitingNumber = this.state.nextWaitingNumber + 1;
          this.setState({
            nextWaitingNumber: waitingNumber,
            RegistrationStatus: strings.WaitingStatus
          });
          dialogContentinfo = {
            type: DialogType.largeHeader,
            title: strings.SuccessTitle,
            subText: strings.SuccessWaiting
          };
        }
      }
      else {
        this.setState({
          RegistrationStatus: strings.OnHoldStatus
        });
        dialogContentinfo = {
          type: DialogType.largeHeader,
          title: strings.SuccessTitle,
          subText: strings.SuccessOnHold
        };
      }
      this.GetGraphClient()
        .then(graph => {
          return graph.api('/sites/' + this.props.context.pageContext.site.id + '/lists/' + this.props.listName + '/items')
            .header('Content-Type', 'application/json')
            .version("v1.0")
            .post({
              "fields": {
                "Title": this.state.Event.title,
                "AthenaEventID": this.props.EventId,
                "AthenaEventStartTime": this.state.Event.start,
                "AthenaEventEndTime": this.state.Event.end,
                "AthenaEventAttendeesLookupId": this.props.UserId,
                "AthenaEventOrganizerLookupId": this.state.Event.athenaEventOrganizerId,
                "AthenaAttendeesStatus": this.state.RegistrationStatus,
                "AthenaWaitingNumber": this.state.nextWaitingNumber,
                "UpdateNoofPersonsEnrolled": this.state.UpdateNoofPersonsEnrolled
              }
            }, (error, response: any) => {
              if (error) {
                (console.log("Failed to create the item"));
                if (this._appInsightsErrorLog != null)
                  this._appInsightsErrorLog.trackException({ exception: new Error("Failed to create the item in AthenaEventAttendees list"), severityLevel: SeverityLevel.Error, properties: { email: this.props.context.pageContext.user.email, component: "Event Registration", method: "Error loading Event list data", error: error, "Event ID": this.props.EventId } });
                this.setState({ isLoading: false });
              }
              if (response) {
                this.setState({ isLoading: false });
                this.setState({ isShow: true });
              }
            });
        });

    }
  }

  private _OnCancel = async (): Promise<void> => {
    this.setState({
      hideConfirmDialog: false,
      disabledRegistration: true
    });
  }
  private _closeDialog = async (): Promise<void> => {
    this.setState({
      isLoading: true
    });
    this.setState({
      hideConfirmDialog: true
    });
    await this.getEventDetails();
    switch (this.state.RegistrationStatus) {
      case strings.EnrolledStatus:
        if (this.state.Event.maximunCapacity - this.state.noofPersonsEnrolled > 0) {
          let enrolledNumber = this.state.noofPersonsEnrolled - 1;
          const itemFieldsEnrolledCase: any = {
            "AthenaAttendeesStatus": strings.CancelStatus,
            "AthenaWaitingNumber": null,
            "UpdateNoofPersonsEnrolled": enrolledNumber
          };
          dialogContentinfo = {
            type: DialogType.largeHeader,
            title: strings.CancelRegistrationTitle,
            subText: strings.CancelRegistrationSubTitle
          };
          await this._updateEventAttendeesItem(itemFieldsEnrolledCase, true);
        }
        //Assign Next waiting member
        else {
          await this.getNextWaitingUser();
        }
        break;
      case strings.WaitingStatus:
        const itemDefinition: any = {
          "AthenaAttendeesStatus": strings.CancelStatus,
          "AthenaWaitingNumber": null,
          "UpdateNoofPersonsEnrolled": this.state.noofPersonsEnrolled
        };
        dialogContentinfo = {
          type: DialogType.largeHeader,
          title: strings.CancelRegistrationTitle,
          subText: strings.CancelRegistrationSubTitle
        };
        await this._updateEventAttendeesItem(itemDefinition, true);
        break;

      case strings.OnHoldStatus:
        const itemDefinitionOnHold: any = {
          "AthenaAttendeesStatus": strings.OnHoldStatus,
          "AthenaWaitingNumber": null
        };
        dialogContentinfo = {
          type: DialogType.largeHeader,
          title: strings.CancelRegistrationTitle,
          subText: strings.CancelRegistrationSubTitle
        };
        await this._updateEventAttendeesItem(itemDefinitionOnHold, true);
        break;
      default:
        break;
    }
  }

  private async _updateEventAttendeesItem(itemDefinition, isLoadingtobeStop): Promise<any> {
    try {
      let itemId = this.state.EventRegisterItemId;
      const fullUrl = this.props.context.pageContext.web.absoluteUrl +
        `/_api/web/lists/getByTitle('` + this.props.listName + `')/Items(${itemId})`;
      const headers: any = {
        'X-HTTP-Method': 'MERGE',
        'IF-Match': '*'
      };
      const spHttpClientOption: ISPHttpClientOptions = {
        'body': JSON.stringify(itemDefinition),
        'headers': headers
      };
      this.props.context.spHttpClient.post(fullUrl, SPHttpClient.configurations.v1, spHttpClientOption)
        .then((response: SPHttpClientResponse) => {
          if (response.status === 204) {
            if (isLoadingtobeStop) {
              this.setState({ isLoading: false });
              this.setState({ isShow: true });
            }
            return true;
          }
          else {
            if (this._appInsightsErrorLog != null)
              this._appInsightsErrorLog.trackException({ exception: new Error("Failed to update the item in AthenaEventAttendees list"), severityLevel: SeverityLevel.Error, properties: { email: this.props.context.pageContext.user.email, component: "Event Registration", method: "Failed to update the item in AthenaEventAttendees list", errorcode: response.status, "Event ID": this.props.EventId } });
            this.setState({ isLoading: false });
            return false;
          }
        });
    }
    catch (error) {
      console.log("Failed to update the item in AthenaEventAttendees list");
      if (this._appInsightsErrorLog != null)
        this._appInsightsErrorLog.trackException({ exception: new Error(error), severityLevel: SeverityLevel.Error, properties: { email: this.props.context.pageContext.user.email, component: "Event Registration", method: "update the item in AthenaEventAttendees list", error, "Event ID": this.props.EventId } });
    }
  }

  public getNextWaitingUser = async (): Promise<void> => {
    return this.props.context.spHttpClient.get(
      this.props.context.pageContext.web.absoluteUrl +
      "/_api/web/lists/getbytitle('" + this.props.listName + "')/Items/?$top=1&$orderby=AthenaWaitingNumber asc&$filter=AthenaEventID eq " + this.props.EventId + " and AthenaAttendeesStatus eq '" + strings.WaitingStatus + "'",
      SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        return response.json();
      })
      .then(async (jsonResponse: any) => {
        if (jsonResponse.value.length > 0 && jsonResponse.value) {
          let Data = jsonResponse.value[0];
          const itemCancelCase: any = {
            "AthenaAttendeesStatus": strings.CancelStatus,
            "AthenaWaitingNumber": null,
            "UpdateNoofPersonsEnrolled": this.state.noofPersonsEnrolled,
            "IsNextWaitingUserAvailble": "Yes",
            "NextUserRegisterItemId": Data.ID
          };
          dialogContentinfo = {
            type: DialogType.largeHeader,
            title: strings.CancelRegistrationTitle,
            subText: strings.CancelRegistrationSubTitle
          };
          await this._updateEventAttendeesItem(itemCancelCase, true);
        }
        else {
          let enrolledNumber = this.state.noofPersonsEnrolled - 1;
          const itemNextWaitingCancelCase: any = {
            "AthenaAttendeesStatus": strings.CancelStatus,
            "AthenaWaitingNumber": null,
            "UpdateNoofPersonsEnrolled": enrolledNumber
          };
          dialogContentinfo = {
            type: DialogType.largeHeader,
            title: strings.CancelRegistrationTitle,
            subText: strings.CancelRegistrationSubTitle
          };
          await this._updateEventAttendeesItem(itemNextWaitingCancelCase, true);
        }
      })
      .catch(error => {
        console.log("Error while fetching data from list");
        if (this._appInsightsErrorLog != null)
          this._appInsightsErrorLog.trackException({ exception: new Error(error), severityLevel: SeverityLevel.Error, properties: { email: this.props.context.pageContext.user.email, component: "Event Registration", method: "checkRegisteredUser", error, "Event ID": this.props.EventId } });
      });
  }
  private _navigatePage = () => {
    window.location.href = this.props.RedirectUrl;
  }
  private _OnBack = () => {
    window.location.href = this.props.RedirectUrl;
  }
  private handleClose = () => {
    this.setState({
      hideConfirmDialog: true,
      disabledRegistration: false
    });
  }
}
