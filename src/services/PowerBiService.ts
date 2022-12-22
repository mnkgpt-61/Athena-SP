import { PowerBiWorkspace, PowerBiDashboard, PowerBiReport, PowerBiDataset, PowerBiDashboardTile, PowerBiPage, PowerBiReportVisual} from "./../models/PowerBiModels";

import { AadHttpClient, HttpClientResponse, AadTokenProvider } from '@microsoft/sp-http';
import { ServiceScope } from '@microsoft/sp-core-library';
import { Utilities } from "../framework/Utilities";

require('powerbi-models');
require('powerbi-client');

export class PowerBiService {
  private static powerbiApiResourceId = "https://analysis.windows.net/powerbi/api";
  private static restAPIBaseUrlGroups = "https://api.powerbi.com/v1.0/myorg/groups/";
  private static restAPIBaseUrlReports = "https://api.powerbi.com/v1.0/myorg/reports/";
  private static restAPIBaseUrlDashboards = "https://api.powerbi.com/v1.0/myorg/dashboards/";

  public static GetWorkspaces = (serviceScope: ServiceScope): Promise<PowerBiWorkspace[]> => {
    let pbiClient: AadHttpClient = new AadHttpClient(serviceScope, PowerBiService.powerbiApiResourceId);

    var reqHeaders: HeadersInit = new Headers();
    reqHeaders.append("Accept", "*");
    return pbiClient.get(PowerBiService.restAPIBaseUrlGroups, AadHttpClient.configurations.v1, { headers: reqHeaders })
      .then((response: HttpClientResponse): Promise<any> => {
        return response.json();
      })
      .then((workspacesOdataResult: any): PowerBiWorkspace[] => {
        return workspacesOdataResult.value;
      });
  }

  public static GetReports = (serviceScope: ServiceScope, groupId: string, accessToken: string): Promise<PowerBiReport[]> => {
    console.log("PBISVC: GetReports()");
    let reportsUrl = PowerBiService.restAPIBaseUrlGroups + groupId + "/reports/";
    let pbiClient: AadHttpClient = new AadHttpClient(serviceScope, PowerBiService.powerbiApiResourceId);
    var reqHeaders: HeadersInit = new Headers();
    reqHeaders.append("Accept", "*");
    return pbiClient.get(reportsUrl, AadHttpClient.configurations.v1, { headers: reqHeaders })
      .then((response: HttpClientResponse): Promise<any> => {
        return response.json();
      })
      .then((reportsOdataResult: any): PowerBiReport[] => {
        return reportsOdataResult.value.map((report: PowerBiReport) => {
          return {
            id: report.id,
            embedUrl: report.embedUrl,
            name: report.name,
            webUrl: report.webUrl,
            datasetId: report.datasetId,
            accessToken: accessToken
          };
        });
      });
  }

  public static GetScorecard = (serviceScope: ServiceScope, groupId: string, ScorecardId: string, accessToken: string): Promise<PowerBiReport> => {   
    let reportUrl = PowerBiService.restAPIBaseUrlGroups + groupId + "/scorecards(" + ScorecardId + ")";
    let pbiClient: AadHttpClient = new AadHttpClient(serviceScope, PowerBiService.powerbiApiResourceId);
    var reqHeaders: HeadersInit = new Headers();
    reqHeaders.append("Accept", "*");
    return pbiClient.get(reportUrl, AadHttpClient.configurations.v1, { headers: reqHeaders })
      .then((response: HttpClientResponse): Promise<any> => {
        if (response.status !== 200) {
          console.error("Error loading report [" + response.status + "]");
          throw "Error loading report [" + response.status + "]";
        }
        return response.json();
      })
      .then((scOdataResult: any): PowerBiReport => {
        return {
          id: scOdataResult.id,
          embedUrl: scOdataResult.embedUrl,
          name: scOdataResult.name,
          webUrl: scOdataResult.webUrl,
          datasetId: scOdataResult.datasetId,
          accessToken: accessToken
        };
      });
  }

  public static GetReport = (serviceScope: ServiceScope, groupId: string, reportId: string, accessToken: string): Promise<PowerBiReport> => {
    console.log("PBISVC: GetReport()");
    if (Utilities.IsNullOrEmpty(groupId)) {
      console.warn("PBISVC: GetSharedReport() - GroupId not provided");
      throw "PBISVC: Error: GroupId not provided";
    }

    if (Utilities.IsNullOrEmpty(reportId)) {
      console.warn("PBISVC: GetSharedReport() - ReportId not provided");
      throw "PBISVC: Error: ReportId not provided";
    }

    let reportUrl = PowerBiService.restAPIBaseUrlGroups + groupId + "/reports/" + reportId + "/";
    let pbiClient: AadHttpClient = new AadHttpClient(serviceScope, PowerBiService.powerbiApiResourceId);
    var reqHeaders: HeadersInit = new Headers();
    reqHeaders.append("Accept", "*");
    return pbiClient.get(reportUrl, AadHttpClient.configurations.v1, { headers: reqHeaders })
      .then((response: HttpClientResponse): Promise<any> => {
        if (response.status !== 200) {
          console.error("Error loading report [" + response.status + "]");
          throw "Error loading report [" + response.status + "]";
        }
        return response.json();
      })
      .then((reportsOdataResult: any): PowerBiReport => {
        return {
          id: reportsOdataResult.id,
          embedUrl: reportsOdataResult.embedUrl,
          name: reportsOdataResult.name,
          webUrl: reportsOdataResult.webUrl,
          datasetId: reportsOdataResult.datasetId,
          accessToken: accessToken
        };
      });
  }

  public static GetSharedReport = (serviceScope: ServiceScope, reportId: string, accessToken: string): Promise<PowerBiReport> => {
    console.log("PBISVC: GetSharedReport()");

    if (Utilities.IsNullOrEmpty(reportId)) {
      console.warn("PBISVC: GetSharedReport() - No report id");
      throw "PBISVC: Error: ReportId not provided";
    }
    let reportUrl = PowerBiService.restAPIBaseUrlReports + reportId + "/";
    let pbiClient: AadHttpClient = new AadHttpClient(serviceScope, PowerBiService.powerbiApiResourceId);
    var reqHeaders: HeadersInit = new Headers();
    reqHeaders.append("Accept", "*");
    return pbiClient.get(reportUrl, AadHttpClient.configurations.v1, { headers: reqHeaders })
      .then((response: HttpClientResponse): Promise<any> => {
        if (response.status !== 200) {
          console.error("PBISVC: Error loading report [" + response.status + "]");
          throw "PBISVC: Error loading report [" + response.status + "]";
        }
        return response.json();
      })
      .then((reportsOdataResult: any): PowerBiReport => {
        return {
          id: reportsOdataResult.id,
          embedUrl: reportsOdataResult.embedUrl,
          name: reportsOdataResult.name,
          webUrl: reportsOdataResult.webUrl,
          datasetId: reportsOdataResult.datasetId,
          accessToken: accessToken
        };
      });
  }

  public static GetDashboards = (serviceScope: ServiceScope, groupId: string, accessToken: string): Promise<PowerBiDashboard[]> => {
    let dashboardsUrl = PowerBiService.restAPIBaseUrlGroups + groupId + "/dashboards/";
    let pbiClient: AadHttpClient = new AadHttpClient(serviceScope, PowerBiService.powerbiApiResourceId);
    var reqHeaders: HeadersInit = new Headers();
    reqHeaders.append("Accept", "*");
    return pbiClient.get(dashboardsUrl, AadHttpClient.configurations.v1, { headers: reqHeaders })
      .then((response: HttpClientResponse): Promise<any> => {
        return response.json();
      })
      .then((dashboardsOdataResult: any): PowerBiDashboard[] => {
        return dashboardsOdataResult.value.map((dashboard: PowerBiDashboard) => {
          return {
            id: dashboard.id,
            embedUrl: dashboard.embedUrl,
            displayName: dashboard.displayName,
            accessToken: accessToken
          };
        });
      });
  }

  public static GetDashboard = (serviceScope: ServiceScope, groupId: string, dashboardId: string, accessToken: string): Promise<PowerBiDashboard> => {
    let dashboardUrl = PowerBiService.restAPIBaseUrlGroups + groupId + "/dashboards/" + dashboardId + "/";
    let pbiClient: AadHttpClient = new AadHttpClient(serviceScope, PowerBiService.powerbiApiResourceId);
    var reqHeaders: HeadersInit = new Headers();
    reqHeaders.append("Accept", "*");
    return pbiClient.get(dashboardUrl, AadHttpClient.configurations.v1, { headers: reqHeaders })
      .then((response: HttpClientResponse): Promise<any> => {
        return response.json();
      })
      .then((dashboardOdataResult: any): PowerBiDashboard => {
        return {
          id: dashboardOdataResult.id,
          embedUrl: dashboardOdataResult.embedUrl,
          displayName: dashboardOdataResult.displayName,
          name: dashboardOdataResult.name,
          webUrl: dashboardOdataResult.webUrl,
          datasetId: dashboardOdataResult.datasetId,
          accessToken: accessToken
        };
      });
  }

    public static GetTile = (serviceScope: ServiceScope, tileId: string, dashboardId: string, accessToken: string): Promise<PowerBiDashboardTile> => {
    let dashboardUrl = PowerBiService.restAPIBaseUrlDashboards + dashboardId + "/tiles/" + tileId + "/";
    let pbiClient: AadHttpClient = new AadHttpClient(serviceScope, PowerBiService.powerbiApiResourceId);
    var reqHeaders: HeadersInit = new Headers();
    reqHeaders.append("Accept", "*");
    return pbiClient.get(dashboardUrl, AadHttpClient.configurations.v1, { headers: reqHeaders })
      .then((response: HttpClientResponse): Promise<any> => {
        return response.json();
      })
      .then((tileOdataResult: any): PowerBiDashboardTile => {
        return {
          dashboardId: dashboardId,
          embedUrl: tileOdataResult.embedUrl,
          title: tileOdataResult.title,
          tileId: tileOdataResult.tileId,
          accessToken: accessToken,
          id: tileOdataResult.id
        };
      });
  }

  public static GetTiles = (serviceScope: ServiceScope, dashboardId: string, accessToken: string): Promise<PowerBiDashboardTile[]> => {
    let dashboardUrl = PowerBiService.restAPIBaseUrlDashboards + dashboardId + "/tiles/";
    let pbiClient: AadHttpClient = new AadHttpClient(serviceScope, PowerBiService.powerbiApiResourceId);
    var reqHeaders: HeadersInit = new Headers();
    reqHeaders.append("Accept", "*");
    return pbiClient.get(dashboardUrl, AadHttpClient.configurations.v1, { headers: reqHeaders })
      .then((response: HttpClientResponse): Promise<any> => {
        return response.json();
      })
      .then((tilesOdataResult: any): PowerBiDashboardTile[] => {
        return tilesOdataResult.value.map((tile: PowerBiDashboardTile) => {
          return {
            dashboardId: tile.dashboardId,
            embedUrl: tile.embedUrl,
            title: tile.title,
            tileId: tile.tileId,
            accessToken: accessToken,
            id: tile.id
          };
        });
      });
  }

  public static GetPages = (serviceScope: ServiceScope, reportId: string, accessToken: string): Promise<PowerBiPage[]> => {
    let reportUrl = PowerBiService.restAPIBaseUrlReports + reportId + "/pages";
    let pbiClient: AadHttpClient = new AadHttpClient(serviceScope, PowerBiService.powerbiApiResourceId);
    var reqHeaders: HeadersInit = new Headers();
    reqHeaders.append("Accept", "*");
    return pbiClient.get(reportUrl, AadHttpClient.configurations.v1, { headers: reqHeaders })
      .then((response: HttpClientResponse): Promise<any> => {
        return response.json();
      })
      .then((pagesOdataResult: any): PowerBiPage[] => {
        return pagesOdataResult.value.map((page: PowerBiPage) => {
          return {
            displayName: page.displayName,
            Name: page.Name,
            order: page.order,
          };
        });
      });
  }

  public static GetPagesInGroup = (serviceScope: ServiceScope, reportId: string,groupId: string, accessToken: string): Promise<PowerBiPage[]> => {
    let reportUrl = PowerBiService.restAPIBaseUrlGroups + groupId + "/reports/"+ reportId + "/pages";
    let pbiClient: AadHttpClient = new AadHttpClient(serviceScope, PowerBiService.powerbiApiResourceId);
    var reqHeaders: HeadersInit = new Headers();
    reqHeaders.append("Accept", "*");
    return pbiClient.get(reportUrl, AadHttpClient.configurations.v1, { headers: reqHeaders })
      .then((response: HttpClientResponse): Promise<any> => {
        return response.json();
      })
      .then((pagesOdataResult: any): PowerBiPage[] => {
        return pagesOdataResult.value.map((page: PowerBiPage) => {
          return {
            displayName: page.displayName,
            Name: page.Name,
            order: page.order,
          };
        });
      });
  }



  public static async GetAccessToken(tokenProvider: AadTokenProvider): Promise<string> {
    console.log("PBISVC: Attempting to retrieve Access token from SPFx Token Factory");

    if (tokenProvider !== undefined && tokenProvider !== null) {
      try {
        let token: string = await tokenProvider.getToken(PowerBiService.powerbiApiResourceId);
        if (Utilities.IsNotNullOrEmpty(token)) {
          console.log("PBISVC: AccessToken Retrieved");
          return token;
        }
        else {
          console.error("PBISVC: [ERROR] No token received");
          return null;
        }
      }
      catch (error) {
        console.error("PBISVC: [ERROR] Error getting access token: [" + error + "]");
        return null;
      }
    }
    else {
      console.error("PBISVC: [ERROR] Token provider is null or undefined");
      return null;
    }
  }
}