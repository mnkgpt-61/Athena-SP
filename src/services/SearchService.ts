import { SPHttpClient, SPHttpClientResponse, ODataVersion } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface ISearchService {
    getLikesAndViews(listId: string): Promise<any>;
}

export class SearchService implements ISearchService {
    public constructor(private context: WebPartContext) {
    }

    public async getLikesAndViews(listId: string): Promise<any> {
        return this.context.spHttpClient.get(
            this.context.pageContext.web.absoluteUrl +
            "/_api/search/query?querytext=%27ListId:" + listId + " AND Path:" + this.context.pageContext.web.absoluteUrl + "/*%27&selectproperties=%27ViewCount,LikesCount,ListItemId,Path%27&trimDuplicates=false&sortlist=%27Created:descending%27&rowlimit=2500", SPHttpClient.configurations.v1.overrideWith({ defaultODataVersion: ODataVersion.v3 }))
            .then((response: SPHttpClientResponse) => {
                return response.json();
            }).catch(err => {
                console.error("getLikesAndViews(): " + err);
                return null;
            });
    }
}
