import { ICalendarEvent } from "../../models/ICalendarEvent";
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { BaseCalendarService } from "../BaseCalendarService";
import { ICalendarService } from "../../models/ICalendarService";


export class SharePointCalendarService extends BaseCalendarService
    implements ICalendarService {

    constructor() {
        super();
        this.Name = "SharePoint";
    }

    public getEvents = async (): Promise<any> => {
        let filterQuery: string = "EventDate ge datetime'" + this.EventRange.Start.toISOString() + "' and EndDate lt datetime'" + this.EventRange.End.toISOString() + "'";
        let events: ICalendarEvent[];
        if (this.categorySelected != undefined && this.categorySelected != "All" ) {
            filterQuery = filterQuery + "and Category eq '" + this.categorySelected + "'";
        }
        try {
         return this.Context.spHttpClient.get(this.Context.pageContext.web.absoluteUrl +
                "/_api/web/lists/GetByTitle('" + this.listTitle + "')/Items? $select=AthenaEventColor,ID,Title,Description,EventDate,EndDate,fAllDayEvent,Category,Location&$filter=(" + filterQuery + ") and AthenaEventEnabled eq 1&$orderBy=EventDate asc",
                SPHttpClient.configurations.v1)
                .then((response: SPHttpClientResponse) => {
                    return response.json();
                })
                .then((result: any) => {
                    events = result.value.map((item: any) => {
                        let eventurl = this.Context.pageContext.web.absoluteUrl + "/SitePages/RegistrationForm.aspx?EventID=" + item.Id + "&EventSourceList=" + this.listTitle;
                        const eventItem: ICalendarEvent = {
                            title: item.Title,
                            start: item.EventDate,
                            end: item.EndDate,
                            allDay: item.fAllDayEvent,
                            category: item.Category,
                            description: item.Description,
                            location: item.Location,
                            url: eventurl,
                            athenaEventOrganizerId: item.AthenaEventOrganizerId,
                            maximunCapacity:item.AthenaMaximumCapacity,
                            isApprovalRequired:item.AthenaIsApprovalrequired,
                            color:item.AthenaEventColor
                        };
                        return eventItem;
                    });
                    return events;
                });
        }
        catch (error) {
            console.error("Athena Events:Error while fetching Events from list " + error);
            return null;
        }

    }

}