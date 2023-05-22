import * as React from 'react';
import * as strings from 'AthenaDataTableWebPartStrings';
import { ChoiceGroup, Dialog, DialogFooter, DialogType, PrimaryButton, Spinner, SpinnerSize, TextField } from 'office-ui-fabric-react';
import * as EventService from '../../../services/Eventservice';
import { SPService } from '../../../services/SPService';
import { RenderImageOrLink } from '../../../components/RenderImageOrLink/RenderImageOrLink';
import { RenderProfilePicture } from '../../../components/RenderProfilePicture/RenderProfilePicture';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IChoiceGroupOption } from '@fluentui/react';
const options: IChoiceGroupOption[] = [
  { key: 'FutureEvents', text: 'Future Events' },
  { key: 'PastEvents', text: 'Past Events', styles: { field: { marginLeft: "15px" } } },
];
const optionsStatus: IChoiceGroupOption[] = [
  { key: 'Completed', text: 'Completed' },
  { key: 'No Show', text: 'No Show', styles: { field: { marginLeft: "15px" } } },
  { key: 'Partial', text: 'Partial', styles: { field: { marginLeft: "15px" } } },
];
export interface IOrganizerViewProps {
  listName: string;
  webUrl: any;
  selectedItem: any;
  context: WebPartContext;
  callback: (value) => void;
}
export interface IOrganizerViewState {
  isCancelButtonDisabled: boolean;
  yesBtnIsDisabled: boolean;
  isShow: boolean;
  selectedItem: any;
  hideConfirmDialog: boolean;
  comments: string;
  noofPersonsEnrolled: number;
  maximumCapacity: number;
  isLoading: boolean;
  selectedStatus: string;
}

let dialogContentinfo = {
  type: DialogType.largeHeader,
  title: "strings.SuccessTitle",
  subText: "strings.SuccessSubTitle"
};
let dialogTitleinfo = {
  type: DialogType.largeHeader,
  title: "strings.SuccessTitle",
  subText: "strings.SuccessSubTitle"
};

var result;
const dialogStyles = { main: { maxWidth: '800px !important' } };

const blockOverlayClick = {
  isBlocking: true,
};
export default class OrganizerView extends React.Component<IOrganizerViewProps, IOrganizerViewState> {
  constructor(props, state) {
    super(props);
    this.state = {
      isCancelButtonDisabled: false,
      yesBtnIsDisabled: true,
      isShow: false,
      selectedItem: {},
      hideConfirmDialog: true,
      comments: null,
      noofPersonsEnrolled: 0,
      maximumCapacity: 0,
      isLoading: false,
      selectedStatus: null
    };
    this._services = new SPService(this.props.context);
  }
  private _dataService: EventService.Eventservice;
  private _services: SPService = null;
  private getUserProfileUrl = (loginName: string) => {
    return this._services.getUserProfileUrl(loginName);
  }
  public formatColumnValue(value: any, type: string, fromcolumnfilter?: boolean) {
    if (!value) {
      return value;
    }
    switch (type) {
      case 'SP.FieldDateTime':
        value = new Date(value).toLocaleString("en-IN", { timeZone: "UTC" });
        break;
      case 'SP.FieldMultiChoice':
        value = (value instanceof Array) ? value.join() : value;
        break;
      case 'SP.Taxonomy.TaxonomyField':
        value = value['Label'];
        break;
      case 'SP.FieldLookup':
        value = value['Title'];
        break;
      case 'SP.FieldUser':
        if (fromcolumnfilter) {
          value = value.props.displayName;
        }
        else {
          let loginName = value['Name'];
          let userName = value['Title'];
          value = <RenderProfilePicture loginName={loginName} displayName={userName} getUserProfileUrl={() => this.getUserProfileUrl(loginName)}  ></RenderProfilePicture>;
        }
        break;
      case 'SP.FieldMultiLineText':
        value = <div dangerouslySetInnerHTML={{ __html: value }}></div>;
        break;
      case 'SP.FieldText':
        value = value;
        break;
      case 'SP.FieldComputed':
        value = value;
        break;
      case 'FileLeafRef':
        let docName = value.split('/')[value.split('/').length - 1];
        value = <RenderImageOrLink url={value} description={docName} ></RenderImageOrLink>;
        break;
      case 'SP.FieldUrl':
        let url = value['Url'];
        let description = value['Description'];
        value = <RenderImageOrLink url={url} description={description}></RenderImageOrLink>;
        break;
      case 'SP.FieldLocation':
        value = JSON.parse(value).DisplayName;
        break;
      default:
        break;
    }
    return value;
  }
  public handleClose = () => {
    this.setState({ hideConfirmDialog: true });
  }
  public handleComments = (event: React.ChangeEvent<HTMLInputElement>) => {
    if (event.target.value !== "" && event.target.value !== null)
      this.setState({ comments: event.target.value, yesBtnIsDisabled: false });
    else
      this.setState({ yesBtnIsDisabled: true });
  }
  public onStatusOpinionChange(ev: React.FormEvent<HTMLInputElement>, option: any): void {
    this.setState({ selectedStatus: option.key, yesBtnIsDisabled: false });
  }


  private _closeDialog = async () => {
    this.setState({ isLoading: true, hideConfirmDialog: true });
    let itemId = (this.props.selectedItem).id;
    let eventID = this.state.selectedItem['Event ID'];
    if (this.state.selectedStatus == null) {
      this._dataService = new EventService.Eventservice(this.props.context);
      let eventDetails = await this._dataService.getEventDetails(eventID);
      if (eventDetails.value && eventDetails.value.length > 0) {
        this.setState({ maximumCapacity: eventDetails.value[0].AthenaMaximumCapacity, noofPersonsEnrolled: eventDetails.value[0].AthenaNoofPersonsEnrolled });
      }
      switch (this.state.selectedItem['Status']) {
        case strings.EnrolledStatus:
          if (this.state.maximumCapacity - this.state.noofPersonsEnrolled > 0) {
            let enrolledNumber = this.state.noofPersonsEnrolled - 1;
            const itemFieldsEnrolledCase: any = {
              "AthenaAttendeesStatus": strings.CancelStatus,
              "AthenaWaitingNumber": null,
              "UpdateNoofPersonsEnrolled": enrolledNumber,
              "AthenaOrganizerComments": this.state.comments
            };
            let noWLresult = await this._dataService.updateEventAttendeesItem(itemId, itemFieldsEnrolledCase);
            if (noWLresult == true) {
              dialogContentinfo = {
                type: DialogType.largeHeader,
                title: strings.CancelRegistrationTitle,
                subText: strings.CancelRegistrationSubTitle
              };
              this.setState({ isShow: true, isLoading: false });
            }
          }
          else {
            let nextWaitingUser = await this._dataService.getNextWaitingUser(eventID);
            if (nextWaitingUser.value && nextWaitingUser.value.length > 0) {
              let data = nextWaitingUser.value[0];
              const itemCancelCase: any = {
                "AthenaAttendeesStatus": strings.CancelStatus,
                "AthenaWaitingNumber": null,
                "UpdateNoofPersonsEnrolled": this.state.noofPersonsEnrolled,
                "IsNextWaitingUserAvailble": "Yes",
                "NextUserRegisterItemId": data.ID,
                "AthenaOrganizerComments": this.state.comments
              };
              result = await this._dataService.updateEventAttendeesItem(itemId, itemCancelCase);
              if (result == true) {
                dialogContentinfo = {
                  type: DialogType.largeHeader,
                  title: strings.CancelRegistrationTitle,
                  subText: strings.CancelRegistrationSubTitle
                };
                this.setState({ isShow: true, isLoading: false });
              }

            }
            else {
              let enrolledNumber = this.state.noofPersonsEnrolled - 1;
              const itemNextWaitingCancelCase: any = {
                "AthenaAttendeesStatus": strings.CancelStatus,
                "AthenaWaitingNumber": null,
                "UpdateNoofPersonsEnrolled": enrolledNumber,
                "AthenaOrganizerComments": this.state.comments
              };
              result = await this._dataService.updateEventAttendeesItem(itemId, itemNextWaitingCancelCase);
              if (result == true) {
                dialogContentinfo = {
                  type: DialogType.largeHeader,
                  title: strings.CancelRegistrationTitle,
                  subText: strings.CancelRegistrationSubTitle
                };
                this.setState({ isShow: true, isLoading: false });
              }
            }
          }
          break;

        case strings.WaitingStatus:
          const itemDefinition: any = {
            "AthenaAttendeesStatus": strings.CancelStatus,
            "AthenaWaitingNumber": null,
            "UpdateNoofPersonsEnrolled": this.state.noofPersonsEnrolled,
            "AthenaOrganizerComments": this.state.comments
          };
          dialogContentinfo = {
            type: DialogType.largeHeader,
            title: strings.CancelRegistrationTitle,
            subText: strings.CancelRegistrationSubTitle
          };
          this._dataService = new EventService.Eventservice(this.props.context);
          result = await this._dataService.updateEventAttendeesItem(itemId, itemDefinition);
          if (result == true) {
            this.setState({ isShow: true, isLoading: false });
          }
          break;

        default: break;
      }
    }
    else {
      const itemDefinition: any = {
        "AthenaAttendeesStatus": this.state.selectedStatus
      };
      dialogContentinfo = {
        type: DialogType.largeHeader,
        title: strings.StatusChangeTitle,
        subText: strings.StatusChangeSubTitle
      };
      this._dataService = new EventService.Eventservice(this.props.context);
      result = await this._dataService.updateEventAttendeesItem(itemId, itemDefinition);
      if (result == true) {
        this.setState({ isShow: true, isLoading: false });
      }
    }
  }
  private _onCancelUserRegistrationByOrganizer = async () => {
    let selectedItemID = (this.props.selectedItem).id;
    let confirmDialogFields = [
      { key: 'LinkTitle', text: 'Event Title', fieldType: 'SP.FieldComputed' },
      { key: 'AthenaEventAttendees', text: 'Attendees', fieldType: 'SP.FieldUser' },
      { key: 'AthenaAttendeesStatus', text: 'Status', fieldType: 'SP.FieldChoice' },
      { key: 'AthenaEventID', text: 'Event ID', fieldType: 'SP.FieldNumber' },
    ];

    let Fields = confirmDialogFields || [];
    if (Fields && Fields.length) {
      let items = await this._services.getListItemForModal(this.props.listName, Fields, this.props.webUrl, selectedItemID);
      let data = Fields.reduce((ob, f) => {
        if (f.key == "FileLeafRef") {
          ob[f.text] = this.formatColumnValue(items['FileRef'], "FileLeafRef");
        }
        else
          ob[f.text] = items[f.key] ? this.formatColumnValue(items[f.key], f.fieldType) : '-';
        return ob;
      }, {});


      if (data['Status'] == strings.CancelStatus) {
        dialogContentinfo = {
          type: DialogType.largeHeader,
          title: strings.CancelStatusTitle,
          subText: strings.CancelStatusSubTitle
        };
        this.setState({ isShow: true });
      }

      else if (data['Status'] == strings.StatusOnWaiting) {
        dialogContentinfo = {
          type: DialogType.largeHeader,
          title: strings.StatusOnWaitingitle,
          subText: strings.StatusOnWaitingSubTitle
        };
        this.setState({ isShow: true });
      }
      else {
        if (this.state.isCancelButtonDisabled) {
          dialogTitleinfo = {
            type: DialogType.largeHeader,
            title: strings.StatusChangeTitle,
            subText: strings.ItemDetailsChangeStatusText
          };
        }
        else {
          dialogTitleinfo = {
            type: DialogType.close,
            title: strings.CancelConfirm,
            subText: strings.ItemDetailsText
          };
        }
        this.setState({ selectedItem: data, hideConfirmDialog: false, comments: null });
      }
    }
  }
  public ok = () => {
    this.props.callback("CancelledRegistration");
    this.setState({ isShow: false });
  }
  public onOpinionChange(ev: React.FormEvent<HTMLInputElement>, option: any): void {
    if (option.key == 'FutureEvents') {
      this.props.callback("FutureEventsRegistration");
      this.setState({
        isCancelButtonDisabled: false
      });
    }
    else {
      this.props.callback("PastEventsRegistration");
      this.setState({
        isCancelButtonDisabled: true
      });
    }
  }
  public render(): React.ReactElement<IOrganizerViewProps> {
    return (
      <>
        <div style={{ display: (this.state.isLoading ? 'block' : 'none') }}>
          <Spinner label={strings.spinnerText} size={SpinnerSize.large} labelPosition='right' />
        </div>
        <div style={{ display: 'flex', flexDirection: 'row' }}>
          <ChoiceGroup
            name="opinionOptions"
            defaultSelectedKey={strings.defaultSelectedKey}
            options={options}
            onChange={this.onOpinionChange.bind(this)}
            required={true}
            styles={{ flexContainer: { display: 'flex', flexDirection: 'row', flexWrap: 'wrap' } }}
          />
          <PrimaryButton
            text={strings.CancelUserRegBtnText}
            title={strings.CancelUserRegBtnTootltip}
            iconProps={{ iconName: "UserRemove" }}
            onClick={this._onCancelUserRegistrationByOrganizer}
            disabled={this.state.isCancelButtonDisabled}
            style={{ marginLeft: '15px', marginTop: '5px' }} />


          <PrimaryButton
            text={strings.ChangeStatus}
            title={strings.ChangeStatusUBtnTooltip}
            iconProps={{ iconName: "SyncStatusSolid" }}
            onClick={this._onCancelUserRegistrationByOrganizer}
            disabled={!this.state.isCancelButtonDisabled}
            style={{ marginLeft: '15px', marginTop: '5px' }}
          />
        </div>

        <Dialog
          hidden={this.state.hideConfirmDialog}
          onDismiss={this.handleClose}
          styles={dialogStyles}
          dialogContentProps={dialogTitleinfo}
          modalProps={blockOverlayClick}
        >
          <div>
            {
              Object.keys(this.state.selectedItem).map((key, i) =>
                <>
                  <div key={i} style={{ margin: '15px 0 0 0', display: 'grid', gridTemplateColumns: '50% 70%' }}>
                    <div style={{ paddingLeft: '20px' }}>
                      <strong>{key} :</strong>
                    </div>
                    <div style={{ marginLeft: '-10px' }}>{this.state.selectedItem[key]}</div>
                  </div>
                </>
              )
            }
          </div>
          <div style={{ marginTop: "20px", display: (this.state.isCancelButtonDisabled ? 'none' : 'block') }}>
            <TextField
              onChange={this.handleComments.bind(this)}
              placeholder={strings.CommentsFieldPlaceholder}
              multiline
              label={strings.CommentsFieldLabel}
              required
            />
          </div>
          <div style={{ marginTop: "20px", display: (!this.state.isCancelButtonDisabled ? 'none' : 'block') }}>
            <ChoiceGroup
              name="opinionOptions"
              options={optionsStatus}
              onChange={this.onStatusOpinionChange.bind(this)}
              styles={{ flexContainer: { display: 'flex', flexDirection: 'row', flexWrap: 'wrap' } }}
            />
          </div>
          <DialogFooter>
            <PrimaryButton onClick={this._closeDialog.bind(this)} text={strings.Yes} disabled={this.state.yesBtnIsDisabled} />
            <PrimaryButton onClick={this.handleClose} text={strings.No} />
          </DialogFooter>
        </Dialog>
        <Dialog
          hidden={!this.state.isShow}
          dialogContentProps={dialogContentinfo}
          styles={dialogStyles}
          modalProps={blockOverlayClick}>
          <DialogFooter>
            <PrimaryButton onClick={this.ok} text={strings.Ok} />
          </DialogFooter>
        </Dialog>

      </>


    );
  }
}