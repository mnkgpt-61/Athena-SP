
import { MSGraphClient } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { IPageData, IExternalAPIData, ILikeCountRecord, ISitePageRecord, IFileInfoRecord, IWebPageRecord, IPageAdapter } from '../models/IPageData';

export class SharepointPageDataService {

    constructor(
        protected webPartContext: WebPartContext,
        protected filterValue?: string //"AthenaPageType+eq+%27Report%27"
    ) { }

    protected get siteId() { return this.webPartContext.pageContext.site.id; } 
    protected get userId() { return this.webPartContext.pageContext.user.loginName;}
    protected get webId() { return this.webPartContext.pageContext.web.id; } 
    protected get listId() { return this.webPartContext.pageContext.list.id; } 
    protected get absoluteUrl() { return this.webPartContext.pageContext.web.absoluteUrl; } 
    

    public GetAllPages(): Promise<Array<IPageData>> {
        console.log("Getting AllPages");
        return Promise.all([
            this.GetAllPageAdapters(),
            this.GetExternalAPIData()
        ]).then(([pageAdapters, externalAPIData]) => {
            return Promise.all(pageAdapters.map(pageAdapter => 
                fetch(externalAPIData.url +
                    `/api/v1/document/metadata?siteId=${this.siteId}&webId=${this.webId}&listId=${this.listId}&uniqueId=${pageAdapter.uniqueId}&url=${pageAdapter.webUrl}`,
                    {
                        method: "GET",
                        headers: new Headers({
                            "Authorization": "Bearer " + externalAPIData.token,
                            "Content-Type": "application/json"
                        })
                    })
                    .then(externalResponse => externalResponse.json())
                    .then(viewCountData => {

                        let pageData = pageAdapter as IPageData;
                        pageData.viewCount = viewCountData.ViewCount;
                        pageData.ServerUrl = pageData.webUrl.split(".com")[1];                        
                        return pageData;
                    })
            ));
        });
    }

    // public GetAllReportSitePages(): Promise

    public GetFavoritePages(): Promise<Array<IPageData>> {
        return Promise.all([
            this.GetFavoriteEntries(),
            this.GetAllPages()
        ]).then(([favoriteUrls, allPages]) => {
            return allPages.filter(p => favoriteUrls.some(f => p.webUrl.toLowerCase().includes(f.toLowerCase())));
        });
    }

    public GetFavoriteEntries(): Promise<Array<string>> {
        console.log("Getting Favorite Entries");
        return this.GetGrafClient()
        .then(graphClient => {
            return graphClient.api('/sites/' + this.siteId + '/lists/'+ "MyFavorites" +'/items?expand=fields')
            .header('Content-Type','application/json')
            .version("v1.0")
            .get()
            .then(favoritePages => {
                let filteredPages = favoritePages.value
                .filter(page => page.fields.AthenaUser == this.userId.toLocaleLowerCase())
                .map(page => page.fields.AthenaPageUrl);
                return filteredPages;
            });
    });
    }

    public GetSavedForLaterPages(): Promise<Array<IPageData>> {
        return Promise.all([
            this.GetSavedForLaterWebUrls(),
            this.GetAllPages()
        ]).then(([savedWebUrls, allPages]) => {
            return allPages.filter(p => savedWebUrls.some(s => s == p.webUrl));
        });
    }
    
    public GetSavedForLaterWebUrls(): Promise<Array<string>> {
        return this.GetGrafClient()
            .then(graphClient => {
                return graphClient.api('https://graph.microsoft.com/v1.0/me/drive/following').get()
                    .then(savedForLaterPages => {
                        return savedForLaterPages.value.map(s => s.webUrl);
                });
        });
    }

    // Singleton
    private _graphClient: MSGraphClient;
    protected GetGrafClient(): Promise<MSGraphClient> {
        return this._graphClient? Promise.resolve(this._graphClient) :
            this.webPartContext.msGraphClientFactory.getClient()
            .then(graphClient => {
                this._graphClient = graphClient;
                return graphClient;
            });
    }

    protected GetAllSitePageRecords(): Promise<Array<ISitePageRecord>> {
        const apiUrl = this.absoluteUrl + `/_api/web/Lists('${this.listId}')/items` +
                (this.filterValue ? "?$filter=" + this.filterValue : "");
        return this.webPartContext.spHttpClient.get(apiUrl, SPHttpClient.configurations.v1)
            .then(response => response.json())
            .then(sitePagesInformation => {
                return sitePagesInformation.value.map(s => ({
                    id: s.Id,
                    image: s.AthenaTeaserImage != null ? JSON.parse(s.AthenaTeaserImage).serverRelativeUrl : "",
                    AthenaTeaserText: s.AthenaTeaserText,
                    Title: s.Title,
                    AthenaReportType: s.AthenaReportType,
                    IsMobileFriendly: s.IsMobileFriendly
                }));
            });
    }

    protected GetAllPageAdapters(): Promise<Array<IPageAdapter>> {
        return this.GetAllSitePageRecords()
            .then(sitePageRecords => {
                const ids = sitePageRecords.map(s => s.id);
                return Promise.all([
                    this.GetWebPageRecords(ids),
                    this.GetFileInfoRecords(ids),
                    this.GetLikeCountRecords(ids)
                ]).then(([webPageRecords, fileInfoRecords, likeCountRecords]) => {
                    let pageAdapters = new Array<IPageAdapter>();
                    sitePageRecords.forEach(sitePageRecord => {
                        const webPageRecord = webPageRecords.find(w => w.id == sitePageRecord.id);
                        const fileInfoRecord = fileInfoRecords.find(f => f.id == sitePageRecord.id);
                        const likeCountRecord = likeCountRecords.find(l => l.id == sitePageRecord.id);

                        if (webPageRecord && fileInfoRecord && likeCountRecord) {
                            let pageAdapter = sitePageRecord as IPageAdapter;
                            pageAdapter.webUrl = webPageRecord.webUrl;
                            pageAdapter.name = fileInfoRecord.name;
                            pageAdapter.uniqueId = fileInfoRecord.uniqueId;
                            pageAdapter.likeCount = likeCountRecord.likeCount;
                            pageAdapters.push(pageAdapter);
                        }
                    });
                    return pageAdapters;
                });
            });
    }

    protected GetWebPageRecords(ids: Array<number>): Promise<Array<IWebPageRecord>> {
        return this.GetGrafClient()
            .then(graphClient => {
                return graphClient.api(`https://graph.microsoft.com/v1.0/sites('${this.siteId}')/lists('${this.listId}')/items`).get()
                    .then(allWebPages => {
                        return allWebPages.value
                            .filter(a => ids.some(i => i == a.id ))
                            .map(a => ({ id: a.id, webUrl: a.webUrl }));
                });
        });
    }
    protected GetFileInfoRecords(ids: Array<number>): Promise<Array<IFileInfoRecord>> {
        return Promise.all(ids.map(id => {
            return this.webPartContext.spHttpClient.get(this.absoluteUrl +
                `/_api/web/Lists('${this.listId}')/items('${id}')/File`,
                SPHttpClient.configurations.v1)
                .then(response => response.json())
                .then(fileInfo => {
                    return {
                        id: id,
                        name: fileInfo.Name,
                        uniqueId: fileInfo.UniqueId
                    };
            });
        }));
    }
    protected GetLikeCountRecords(ids: Array<number>): Promise<Array<ILikeCountRecord>> {
        return Promise.all(ids.map(id => {
            return this.webPartContext.spHttpClient.get(this.absoluteUrl +
                `/_api/web/Lists('${this.listId}')/items('${id}')/likedByInformation`,
                SPHttpClient.configurations.v1)
                .then(response => response.json())
                .then(likeCountInfo => {
                    return {
                        id: id,
                        likeCount: likeCountInfo.likeCount
                    };
            });
        }));
    }

    protected GetExternalAPIData(): Promise<IExternalAPIData> {
        return this.webPartContext.spHttpClient.get(this.absoluteUrl +
            "/_api/sphomeservice/context?$expand=Token,Payload", SPHttpClient.configurations.v1)
            .then(response => response.json())
            .then(externalAPIData => {
                return { url: externalAPIData.Token.resource, token: externalAPIData.Token.access_token };
            });
    }
    
}