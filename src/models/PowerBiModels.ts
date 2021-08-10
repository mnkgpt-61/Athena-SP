export interface PowerBiWorkspace {
  id: string;
  name: string;
}


export interface PowerBiDashboardTile {
  dashboardId: string;
  tileId: string;
  title: string;
  embedUrl: string;
  accessToken: string;
  id: string;
}

export interface PowerBiPage {
  displayName: string;
  name: string;
  order: number;
}

export interface PowerBiReportVisual {
  embedUrl: string;
  accessToken: string;
  visualName: string;
  pageName: string;
  reportId: string;
}

export interface PowerBiDashboard {
  displayName: string;
  embedUrl: string;
  id: string;
  accessToken: string;
  datasetId: string;
  name: string;
  webUrl: string;
}

export interface PowerBiReport {
  id: string;
  embedUrl: string;
  name: string;
  webUrl: string;
  datasetId: string;
  accessToken: string;
  pageName?: string;
}


export interface PowerBiDataset {
  id: string;  
  name: string;
  embedUrl: string;
  accessToken: string;
  workspaceId: string;
}

export interface EmbedResources {
  dashboards: PowerBiDashboard[];
  reports: PowerBiReport[];
  datasets: PowerBiDataset[];
}