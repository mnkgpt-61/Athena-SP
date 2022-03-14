import { ICalendarEvent } from "../../../models/ICalendarEvent";

export interface IAthenaEventRegistrationState{
    Event:ICalendarEvent;
    disabled:boolean;
    IsLoading:boolean;
    IsShow:boolean;
}