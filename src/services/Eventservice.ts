import { WebPartContext } from "@microsoft/sp-webpart-base";

import { ISPHttpClientOptions, SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';


export interface IEventService {
  updateEventAttendeesItem(itemId, itemDefinition);
  getAttendeeDetails(itemId);
  getEventDetails(eventId);
  getNextWaitingUser(eventId);
}

export class Eventservice {
  constructor(
    private context: WebPartContext,

  ) { }

  public async updateEventAttendeesItem(itemId, itemDefinition): Promise<any> {
    try {
      return new Promise<any>((resolve, reject) => {
        const fullUrl = this.context.pageContext.web.absoluteUrl +
          `/_api/web/lists/getByTitle('AthenaEventAttendees')/Items(${itemId})`;
        const headers: any = {
          'X-HTTP-Method': 'MERGE',
          'IF-Match': '*'
        };
        const spHttpClientOption: ISPHttpClientOptions = {
          'body': JSON.stringify(itemDefinition),
          'headers': headers
        };
        this.context.spHttpClient.post(fullUrl, SPHttpClient.configurations.v1, spHttpClientOption)
          .then((response: SPHttpClientResponse) => {
            if (response.status == 204) {
              resolve(true);
            }
            else {
              reject(false);
            }

          });
      });

    }
    catch (error) {
      console.log("Failed to update the item in AthenaEventAttendees list");
    }
  }

  public getAttendeeDetails = async (itemId): Promise<void> => {
    try {
      return this.context.spHttpClient.get(
        this.context.pageContext.web.absoluteUrl +
        "/_api/web/lists/getbytitle('AthenaEventAttendees')/Items?$filter=ID eq " + itemId,
        SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          return response.json();
        })
        .then((JsonResponse: any) => {
          return JsonResponse.value;
        });
    } catch (error) {
      console.error(error);
    }
  }

  public getEventDetails = async (eventId): Promise<any> => {
    try {
      return this.context.spHttpClient.get(
        this.context.pageContext.web.absoluteUrl +
        "/_api/web/lists/GetByTitle('AthenaEvents')/items?$filter=ID eq (" + eventId + ")",
        SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          return response.json();
        })
        .then((JsonResponse: any) => {
          return JsonResponse;
        });

    } catch (error) {
      console.error(error);
    }
  }


  public getNextWaitingUser = async (eventId): Promise<any> => {
    return this.context.spHttpClient.get(
      this.context.pageContext.web.absoluteUrl +
      "/_api/web/lists/getbytitle('AthenaEventAttendees')/Items/?$top=1&$orderby=AthenaWaitingNumber asc&$filter=AthenaEventID eq " + eventId + " and AthenaAttendeesStatus eq 'On Waiting List'",
      SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        return response.json();
      })
      .then(async (jsonResponse: any) => {
        return jsonResponse;
      })
      .catch(error => {
        console.error("Error while fetching data from list");
      });
  }

}