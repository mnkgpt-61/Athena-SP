import { ICalendarEvent } from "../../../models/ICalendarEvent";

export interface IAthenaEventRegistrationState{
    Event:ICalendarEvent;
    disabled:boolean;
    isLoading:boolean;
    isShow:boolean;
    registerMsg:string;
    isProceed:boolean;
}