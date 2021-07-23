
export interface IPropertiesReturnMulti {
    options: string[];
}

export interface IPropertiesReturn {
    DropDownSingle : string[];
    DropDownMulti: IPropertiesReturnMulti[]; 
    ReportId: string;
    DashboardId: string;
    GroupId: string;
    Height: number;
    Width: number;
    TileId: string;
    ReportPage: string;
    ReportVisualName: string;
    ReportType: string;
}