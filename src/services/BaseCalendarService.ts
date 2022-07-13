import * as moment from "moment";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { CalendarEventRange } from "./CalendarEventRange";
import { ICalendarEvent } from "../models/ICalendarEvent";
import { ICalendarService } from "../models/ICalendarService";

export abstract class BaseCalendarService implements ICalendarService {
    public Context: WebPartContext;
    public EventRange: CalendarEventRange;
    public Name: string;
    public MaxTotal: number;
    public getEvents: () => Promise<ICalendarEvent[]>;
    public listTitle: string;
    public categorySelected:string;

    protected fixAllDayEvents(events: ICalendarEvent[]): ICalendarEvent[] {
        events.forEach((event: ICalendarEvent) => {
          if (event.allDay) {
            const startMoment: moment.Moment = moment(event.start);
            const endMoment: moment.Moment = moment(event.end).add(-1, "minute");
    
            if (startMoment.isSame(endMoment, "day")) {
              event.end = event.start;
            }
          }
          return event;
        });
        return events;
      }

      protected filterEventRange(events: ICalendarEvent[]): ICalendarEvent[] {
        const {
          Start,
          End } = this.EventRange;
    
        events = events.filter(e => e.start >= Start && e.end <= End);
    
        events.sort((leftSide: ICalendarEvent, rightSide: ICalendarEvent): number => {
          if (leftSide.start < rightSide.start) {
            return -1;
          }
    
          if (leftSide.start > rightSide.start) {
            return 1;
          }
          return 0;
        });
    
        return events;
      }
      
}