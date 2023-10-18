export interface ICalendarEvent {
    title: string;
    start: Date;
    end: Date;
    allDay: boolean;
    category: string|undefined;
    description: string|undefined;
    location: string|undefined;
    url:string;
    athenaEventOrganizerId:number;
    maximunCapacity:number;
    isApprovalRequired:boolean;
    color?: string;
    fAllDayEvent?: boolean;
    attendes?: number[];
    Category?: string;
   }
