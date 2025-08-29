
export interface ISitePageRecord {

    id: number;
    image: string;
    AthenaTeaserText: string;
    Title: string;
    AthenaReportType: string;
    IsMobileFriendly: boolean;
    IsRetailDocument: boolean;
    IsSustainabilityDocument: boolean;
    TemplateColor:string;
}

export interface IWebPageRecord {

    id: number;
    webUrl: string;
    ServerUrl: string;

}

export interface IFileInfoRecord  {

    id: number;
    name: string;
    uniqueId: string;
    
}

export interface ILikeCountRecord {

    id: number;
    likeCount: number;

}

export interface ILikeViewCountRecord {

    id: number;
    likeCount: number;
    viewCount: number;

}

export interface IExternalAPIData {

    url: string;
    token: string;

}

export interface IPageAdapter extends ISitePageRecord, IWebPageRecord, IFileInfoRecord, ILikeCountRecord {

}


export interface IPageData extends IPageAdapter {

    viewCount: number;

}
