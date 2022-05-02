import { ServiceScope } from '@microsoft/sp-core-library';
import { IPropertyPaneDropdownOption } from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { ArrayHelper } from '../framework/ArrayHelper';
import { IColumnModel } from '../models/IColumnModel';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { LocalStorageCache } from '../framework/cache/LocalStorageCache';
import { Constants } from '../framework/Constants';
import { ApplicationInsights } from '@microsoft/applicationinsights-web';
import {  Web} from '@pnp/sp/webs';

export interface IListService {
  getListNames(defaultKeyText: string, defaultKey: string, listTemplate: string): Promise<IPropertyPaneDropdownOption[]>;
  getListColumnNames(listId: string, filterQuery?: string): Promise<IColumnModel>;
  getFilesFromFolder(defaultKeyText: string, defaultKey: string, siteAbsoluteUrl: string, folderServerRelativeUrl: string): Promise<IPropertyPaneDropdownOption[]>;
  checkIfListExist(listName: string): Promise<boolean>;
  getListData(listName: string, filter: string): Promise<any>;
  getExternalSitelistNames(defaultKeyText: string, defaultKey: string, listTemplate: string,siteUrl:any): Promise<IPropertyPaneDropdownOption[]>;
  getExternalListColumnNames(siteUrl:any,listId: string, filterQuery?: string): Promise<IColumnModel>;
}

export interface IListItem {
  Title: string;
  Description: string;
  Id: number;
}

/**
 * Class that has all list related methods
 */
export class ListService implements IListService {
  public columnObject: IColumnModel = {
    columnInternalNames: []
  };

  private _arrayHelper: ArrayHelper = new ArrayHelper();
  public constructor(private context: WebPartContext, private serviceScope: ServiceScope) {
  }

  public getExternalSitelistNames(defaultKeyText: string, defaultKey: string,listTemplate: string,siteUrl:any): Promise<IPropertyPaneDropdownOption[]> {
    let filterQuery = "";
    try {
      if (listTemplate != "") {
        filterQuery = "$filter=(BaseTemplate eq " + listTemplate + ")and(Hidden ne true)";
      }
      else {
        filterQuery = "$filter=Hidden ne true";
      }
      const web =  Web(siteUrl);
      console.log(web);
      debugger;
    return this.context.spHttpClient.get(siteUrl + `/_api/Lists/?$select=Id,Title&${filterQuery}&$orderby Title`, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          var options: Array<IPropertyPaneDropdownOption> = new Array<IPropertyPaneDropdownOption>();
          if (defaultKey && defaultKey.length > 0) {
            options.push({ key: defaultKey, text: defaultKeyText });
          }

          return response.json().then((data) => {
            data.value.forEach(list => {
              options.push({ key: list.Id, text: list.Title });
            });
            return options;
          });
        });
        
    }
  
      catch (err) {
       
        throw err;
      }
    }
  /**
   * Get lists from the web of any specific template or get all by passing empty string as listTemplate
   * @param defaultKey 
   * @param listTemplate List or library template
   */
  public getListNames(defaultKeyText: string, defaultKey: string, listTemplate: string): Promise<IPropertyPaneDropdownOption[]> {
    let filterQuery = "";
    try {
      if (listTemplate != "") {
        filterQuery = "$filter=(BaseTemplate eq " + listTemplate + ")and(Hidden ne true)";
      }
      else {
        filterQuery = "$filter=Hidden ne true";
      }
      return this.context.spHttpClient.get(this.context.pageContext.web.absoluteUrl + `/_api/Lists/?$select=Id,Title&${filterQuery}&$orderby Title`, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          var options: Array<IPropertyPaneDropdownOption> = new Array<IPropertyPaneDropdownOption>();
          if (defaultKey && defaultKey.length > 0) {
            options.push({ key: defaultKey, text: defaultKeyText });
          }

          return response.json().then((data) => {
            data.value.forEach(list => {
              options.push({ key: list.Id, text: list.Title });
            });
            return options;
          });
        });
    }
    catch (err) {
      // AppInsightsService.trackException(this.serviceScope, err);
      throw err;
    }
  }
  public getExternalListColumnNames(siteUrl:any,listId: string, filterQuery: string = ""): Promise<IColumnModel> {
    try {
      this.columnObject.columnInternalNames = [];
      let filter = "";
      if (filterQuery && filterQuery.length > 0) {
        filter = "&$filter=" + filterQuery;
      }

      return this.context.spHttpClient.get(siteUrl + `/_api/web/lists(guid'` + escape(listId) + `')/fields?$select=Title,EntityPropertyName,TypeAsString,LookupField&$filter=${filterQuery}`, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          return response.json().then((data) => {
            data.value = this._arrayHelper.sortByKey(data.value, 'Title');
            data.value.forEach(column => {
              this.columnObject.columnInternalNames.push({ key: column.Title, value: column.EntityPropertyName, istype: column.TypeAsString, lookupField: column.LookupField });
            });
            return this.columnObject;
          });
        });
    }
    catch (err) {
      // AppInsightsService.trackException(this.serviceScope, err);
      throw err;
    }
  }

  /**
   * Get columns from the selected list
   * @param listId Id of the list from which the columns need to be fetched
   * @param filterQuery Filter query for GET request e.g, "Hidden eq false and ReadOnlyField eq false"
   */
  public getListColumnNames(listId: string, filterQuery: string = ""): Promise<IColumnModel> {
    try {
      this.columnObject.columnInternalNames = [];
      let filter = "";
      if (filterQuery && filterQuery.length > 0) {
        filter = "&$filter=" + filterQuery;
      }

      return this.context.spHttpClient.get(this.context.pageContext.web.absoluteUrl + `/_api/web/lists(guid'` + escape(listId) + `')/fields?$select=Title,EntityPropertyName,TypeAsString,LookupField&$filter=${filterQuery}`, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          return response.json().then((data) => {
            data.value = this._arrayHelper.sortByKey(data.value, 'Title');
            data.value.forEach(column => {
              this.columnObject.columnInternalNames.push({ key: column.Title, value: column.EntityPropertyName, istype: column.TypeAsString, lookupField: column.LookupField });
            });
            return this.columnObject;
          });
        });
    }
    catch (err) {
      // AppInsightsService.trackException(this.serviceScope, err);
      throw err;
    }
  }

  /**
   * Get files from a folder whose server relative url is passed
   * @param siteAbsoluteUrl Site url from which the files need to be fetched
   * @param folderServerRelativeUrl Folder server relative url from which the files need to be fetched
   * @param defaultKey
   */
  public getFilesFromFolder(defaultKeyText: string, defaultKey: string, siteAbsoluteUrl: string, folderServerRelativeUrl: string): Promise<IPropertyPaneDropdownOption[]> {
    try {
      return this.context.spHttpClient.get(`${siteAbsoluteUrl}/_api/web/GetFolderByServerRelativeUrl('${folderServerRelativeUrl}')/Files`, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          var options: Array<IPropertyPaneDropdownOption> = new Array<IPropertyPaneDropdownOption>();
          return response.json().then((data) => {
            if (defaultKey != null) {
              options.push({ key: defaultKey, text: defaultKeyText });
            }
            data.value.forEach(template => {
              options.push({ key: template.Name, text: template.Name });
            });
            return options;
          });
        });
    }
    catch (err) {
      // AppInsightsService.trackException(this.serviceScope, err);
      throw err;
    }
  }

  /**
   * Method to check if list passed as parameter exists in the current site
   * @param listName Name of the list
   */
  public checkIfListExist(listName: string): Promise<boolean> {
    try {
      return this.context.spHttpClient.get(this.context.pageContext.web.absoluteUrl + `/_api/web/lists/GetByTitle('${listName}')`, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          if (response.status == 404)
            return false;
          else
            return true;
        });
    }
    catch (err) {
      // AppInsightsService.trackException(this.serviceScope, err);
      throw err;
    }
  }

  /**
 * Get Data From Sharepoint List
 * @param listName name of the list
 * @param filter filter to be passed to query
 */
  public getListData(listName: string, filter: string): Promise<any> {
    return new Promise<any>((resolve, reject) => {
      this.context.spHttpClient.get(this.context.pageContext.web.absoluteUrl + "/_api/web/lists/GetByTitle('" + listName + "')/Items" + filter, SPHttpClient.configurations.v1).then(listData => {
        return listData.json().then((listDataJson) => {
          resolve(listDataJson);
        });
      }).catch(err => {
        reject(err);
        // AppInsightsService.trackException(this.serviceScope, err);
      });
    });
  }
   /**
   * Get files from a folder whose server relative url is passed
   * @param siteAbsoluteUrl Site url from which the files need to be fetched
   * @param folderServerRelativeUrl Folder server relative url from which the files need to be fetched
   * @param defaultKey
   */
    public getConfigFilesFromFolder(siteAbsoluteUrl: string, folderServerRelativeUrl: string,keyvalue:string): Promise<string> {
      try {
        return this.context.spHttpClient.get(`${siteAbsoluteUrl}/_api/web/GetFileByServerRelativeUrl('${folderServerRelativeUrl}')/$value`, SPHttpClient.configurations.v1)
          .then((response: SPHttpClientResponse) => {
            return response.json().then((data) => {
              const localCache = new LocalStorageCache();
              var expiryTime = new Date();
              expiryTime.setHours(data.parameters[Constants.athenaInstrumentKeyExpire].value, 0, 0);
              localCache.add(Constants.athenaInstrumentKey+siteAbsoluteUrl.split("sites/")[1], data.parameters[keyvalue].value, expiryTime);
                 return data.parameters[keyvalue].value;
            });
          });
      }
      catch (err) {
        return null;
      }
    }
}