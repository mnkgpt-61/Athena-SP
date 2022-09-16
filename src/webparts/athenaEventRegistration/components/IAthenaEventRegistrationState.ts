import { ICalendarEvent } from "../../../models/ICalendarEvent";

export interface IAthenaEventRegistrationState{
    Event:ICalendarEvent;
    disabled:boolean;
    disabledRegistration:boolean;
    isLoading:boolean;
    isShow:boolean;
    registerMsg:string;
    isProceed:boolean;
    noofPersonsEnrolled:number;
    nextWaitingNumber:number;
    UserWaitingNumber:number;
    RegistrationStatus:string;
    EventRegisterItemId:number;
    NextUserRegisterItemId:number;
    NextUserRegisterUserId:number;
    UpdateNoofPersonsEnrolled:number;
    hideConfirmDialog:boolean;
}