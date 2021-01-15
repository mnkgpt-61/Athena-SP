import {
    PowerBiReport,
  }
    from "./../models/PowerBiModels";
  
  import { AadHttpClient, HttpClientResponse } from '@microsoft/sp-http';
  import { ServiceKey, ServiceScope } from '@microsoft/sp-core-library';
  
  export class PowerBiService {
  
    private static powerbiApiResourceId = "https://analysis.windows.net/powerbi/api";
  
    private static workspacesUrl = "https://api.powerbi.com/v1.0/myorg/groups/";
  
  
    private static adalAccessTokenStorageKey: string = "adal.access.token.keyhttps://analysis.windows.net/powerbi/api";

  
  
    public static GetReport = (serviceScope: ServiceScope, workspaceId: string, reportId: string): Promise<PowerBiReport> => {
      let reportUrl = PowerBiService.workspacesUrl + workspaceId + "/reports/" + reportId + "/";
      let pbiClient: AadHttpClient = new AadHttpClient(serviceScope, PowerBiService.powerbiApiResourceId);
      var reqHeaders: HeadersInit = new Headers();
      reqHeaders.append("Accept", "*");
      return pbiClient.get(reportUrl, AadHttpClient.configurations.v1, { headers: reqHeaders })
        .then((response: HttpClientResponse): Promise<any> => {
          return response.json();
        })
        .then((reportsOdataResult: any): PowerBiReport => {
          return {
            id: reportsOdataResult.id,
            embedUrl: reportsOdataResult.embedUrl,
            name: reportsOdataResult.name,
            webUrl: reportsOdataResult.webUrl,
            datasetId: reportsOdataResult.datasetId,
            accessToken: window.sessionStorage[PowerBiService.adalAccessTokenStorageKey]
          };
        });
    }

  
  }