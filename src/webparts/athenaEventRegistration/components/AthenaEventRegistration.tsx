import * as React from 'react';
import styles from './AthenaEventRegistration.module.scss';
import { IAthenaEventRegistrationProps } from './IAthenaEventRegistrationProps';
import { IAthenaEventRegistrationState } from "./IAthenaEventRegistrationState";
import { Spinner, SpinnerSize, PrimaryButton, Stack, IStackTokens, Icon, css, mergeStyleSets, IIconProps, FontIcon, mergeStyles, DialogContent, DialogFooter, DialogType } from 'office-ui-fabric-react';
import DOMPurify from "dompurify";
import { SPHttpClient, SPHttpClientResponse, ISPHttpClientOptions, MSGraphClient } from '@microsoft/sp-http';
import * as strings from 'AthenaEventRegistrationWebPartStrings';
import * as moment from "moment-timezone";
import { Dialog } from 'office-ui-fabric-react';
import { ApplicationInsights, SeverityLevel } from '@microsoft/applicationinsights-web';
import { LocalStorageCache } from '../../../framework/cache/LocalStorageCache';
import { Constants } from '../../../framework/Constants';

const blockOverlayClick = {
  isBlocking: true,
};
const dialogContentinfo = {
  type: DialogType.largeHeader,
  title: strings.SuccessTitle,
  subText: strings.SuccessSubTitle
};
const stackTokens: IStackTokens = { childrenGap: 40 };
const IconClass = mergeStyles({
  fontSize: 20,
  paddingRight: '2rem',
  marginblockstart: '0.83em',
  marginblockend: '0.83em',
  margininlinestart: 0,
  margininlineend: 0,
  flexshrink: 0,
  width: 100
});
const DetailsIconClass = mergeStyles({
  fontSize: 20,
  paddingRight: '2rem',
  flexshrink: 0,
});

var UserTimeZone = moment.tz.guess();
var userTZName = moment.tz(UserTimeZone).zoneAbbr();
export default class AthenaEventRegistration extends React.Component<IAthenaEventRegistrationProps, IAthenaEventRegistrationState> {
  private _appInsights: ApplicationInsights;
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
        athenaEventOrganizerId: 0
      },
      disabled: false,
      isLoading: false,
      isShow: false,
      registerMsg: null,
      isProceed: true
    };
    if (this.props.EventId.toString() != 'NaN')
      this.getEventDetails();
    this.InitiateApplicationInsight();
  }

  public InitiateApplicationInsight = async (): Promise<void> => {
    const localCache = new LocalStorageCache();
    let appInstrumentkey = localCache.get(Constants.athenaInstrumentKey + this.props.context.pageContext.web.absoluteUrl.split("sites/")[1]);
    this._appInsights = new ApplicationInsights({ config: { instrumentationKey: appInstrumentkey } });
    this._appInsights.loadAppInsights();
  }
  public dialogStyles = { main: { maxWidth: 800 } };
  public render(): React.ReactElement<IAthenaEventRegistrationProps> {
    this._appInsights.trackEvent({ name: 'Athena Event Registration', properties: { email: this.props.context.pageContext.user.email, component: "Event Registration", message: "Called From " } });
    let offset = moment().utcOffset();
    let start: any = this.state.Event.start;
    let end: any = this.state.Event.end;
    const startDate: moment.Moment = moment.utc(start).utcOffset(offset);
    const startstring: string = this.state.Event.allDay ? startDate.format(strings.AllDayDateFormat) : startDate.format(strings.LocalizedTimeFormat);
    const endDate: moment.Moment = moment.utc(end).utcOffset(offset);
    const endstring: string = this.state.Event.allDay ? startDate.format(strings.AllDayDateFormat) : endDate.format(strings.LocalizedTimeFormat);


    return (
      <div className={styles.athenaEventRegistration}>
        <div style={{ display: (this.state.isLoading ? 'block' : 'none') }}>
          <Spinner label="In Progress..." size={SpinnerSize.large} />
        </div>
        <div>
          <Dialog
            hidden={!this.state.isShow}
            isBlocking={this.state.isShow}
            dialogContentProps={dialogContentinfo}
            styles={this.dialogStyles}
            modalProps={blockOverlayClick}>
            <DialogFooter>
              <PrimaryButton onClick={this._navigatePage} text="OK" />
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
                  <Icon iconName='Calendar' className={DetailsIconClass} />
                  <div >
                    <p style={{ margin: 0 }}> {startstring} ( {userTZName} )</p>
                    <p style={{ margin: 0 }} > - {endstring} ( {userTZName} )</p>
                  </div>
                </section>
                <section className={styles.DetailsSection}>
                  <Icon iconName='POI' className={DetailsIconClass} />
                  <div >
                    <p style={{ margin: 0 }}> {this.state.Event.location}</p>
                  </div>
                </section>
                <section className={styles.DetailsSection}>
                  <Icon iconName='WebComponents' className={DetailsIconClass} />
                  <div >
                    <p style={{ margin: 0 }}> {this.state.Event.category}</p>
                  </div>
                </section>
              </div>
            </div>
            <section className={css(styles.Details, styles.DetailsSection)} >
              <Icon iconName='BulletedList' className={DetailsIconClass} />
              <div>
                <div dangerouslySetInnerHTML={{ __html: DOMPurify.sanitize(this.state.Event.description) }} />
              </div>
            </section>
            <section>
              <div>
                <Stack horizontal tokens={stackTokens}>
                  <PrimaryButton text={strings.registerBtn} onClick={this._OnRegister} disabled={this.state.disabled} />
                  <PrimaryButton text={strings.backBtn} onClick={this._OnCancel} />
                </Stack>
                <div style={{ marginTop: "2em", color: "green" }}>
                  {this.state.registerMsg}
                </div>
              </div>
            </section>

          </div>
        </div>

      </div>
    );
  }
  public checkRegisteredUser = async (): Promise<void> => {
    return this.props.context.spHttpClient.get(
      this.props.context.pageContext.web.absoluteUrl +
      "/_api/web/lists/getbytitle('" + this.props.listName + "')/Items/?$expand=AthenaEventAttendees&$select=AthenaEventID,AthenaEventAttendees/EMail,AthenaEventAttendees/ID&$filter=AthenaEventID eq " + this.props.EventId + " and AthenaEventAttendees/ID eq '" + this.props.UserId + "'",
      SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        return response.json();
      })
      .then((jsonResponse: any) => {
        if (jsonResponse.value.length > 0 && jsonResponse.value) {
          let AttendeeMail = jsonResponse.value[0].AthenaEventAttendees['EMail'];
          if (AttendeeMail.toLowerCase() == this.props.UserMail.toLowerCase()) {
            this.setState({
              disabled: true,
              registerMsg: strings.registerMessage,
              isProceed: false
            });
          }
          else {
            this.setState({
              disabled: false,
              registerMsg: "",
              isProceed: true
            });
          }
        }
      })
      .catch(error => {
        console.log("Error while fetching data from list");
        this._appInsights.trackException({ exception: new Error(error), severityLevel: SeverityLevel.Error, properties: { email: this.props.context.pageContext.user.email, component: "Event Registration", method: "checkRegisteredUser", error, "Event ID": this.props.EventId } });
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
              athenaEventOrganizerId: Data.AthenaEventOrganizerId
            }
          });
        });

    } catch (error) {
      this._appInsights.trackException({ exception: new Error(error), severityLevel: SeverityLevel.Error, properties: { email: this.props.context.pageContext.user.email, component: "Event Registration", method: "getEventDetails", error, "Event ID": this.props.EventId } });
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
                "AthenaEventOrganizerLookupId": this.state.Event.athenaEventOrganizerId
              }
            }, (error, response: any) => {
              if (error) {
                (console.log("Failed to create the item"));
                this._appInsights.trackException({ exception: new Error("Failed to create the item in AthenaEventAttendees list"), severityLevel: SeverityLevel.Error, properties: { email: this.props.context.pageContext.user.email, component: "Event Registration", method: "Error loading Event list data", error, "Event ID": this.props.EventId } });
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
  private _navigatePage = () => {
    window.location.href = this.props.RedirectUrl;
  }
  private _OnCancel = () => {
    window.location.href = this.props.RedirectUrl;
  }
}
