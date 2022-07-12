import { WebPartContext } from "@microsoft/sp-webpart-base";
import { CalendarEventRange } from "../services/CalendarEventRange";
import { ICalendarEvent } from "./ICalendarEvent";

export interface ICalendarService {
    Context: WebPartContext;
    EventRange: CalendarEventRange;
    MaxTotal: number;
    Name: string;
    getEvents: () => Promise<ICalendarEvent[]>;
    listTitle:string;
    categorySelected:string;
}
