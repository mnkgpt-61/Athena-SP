//  Microsoft Imports
import { Version } from '@microsoft/sp-core-library';
import { SPHttpClient, SPHttpClientResponse, ODataVersion } from '@microsoft/sp-http';
import { IPropertyPaneConfiguration, PropertyPaneDropdown, IPropertyPaneDropdownOption, PropertyPaneSlider, PropertyPaneToggle, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { MSGraphClient } from '@microsoft/sp-http';

// Dynamic WebPart Connections
import { DynamicProperty } from '@microsoft/sp-component-base';
import { IWebPartPropertiesMetadata } from '@microsoft/sp-webpart-base';
import { PropertyPaneDynamicFieldSet, PropertyPaneDynamicField } from '@microsoft/sp-property-pane';

//  Project Imports
import styles from './AthenaListRollupWebPart.module.scss';
import * as strings from 'AthenaListRollupWebPartStrings';
import * as ListService from '../../services/ListService';
import * as SearchService from '../../services/SearchService';
import { Utilities } from '../../framework/Utilities';
import { AthenaBaseHandlebarWebPart, IAthenaBaseHandlebarProperties } from '../../framework/athenaBaseHandlebarWebPart';
import { IFilterReturn } from '../../models/IFilterReturn';
import ShowConfigure from '../../components/ShowConfigure';
import { IShowConfigureProps } from '../../components/IShowConfigureProps';

// PNP Imports
import { PropertyFieldMultiSelect } from '@pnp/spfx-property-controls/lib/PropertyFieldMultiSelect';
import { PropertyFieldCollectionData, CustomCollectionFieldType } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';


// Generic Imports
import * as React from 'react';
import * as ReactDom from 'react-dom';
import { ApplicationInsights, SeverityLevel } from '@microsoft/applicationinsights-web';
import { LocalStorageCache } from '../../framework/cache/LocalStorageCache';
import { Constants } from '../../framework/Constants';

export interface IAthenaListRollupWebPartProps extends IAthenaBaseHandlebarProperties {
  listName: string;
  listId: string;
  columnNames: string[];
  orderByToggle: boolean;
  orderByColumn: string;
  orderByDirection: string;
  filterByToggle: boolean;
  filterByCollectionData: any[];
  itemCount: string;
  userFilter: DynamicProperty<string>;
  includeLikesAndViews: boolean;
  updateViewLikes: boolean;
  updateViewLinkInfo: any;
  favoritesButton: boolean;
  enableAudienceTarget: boolean;
  siteUrl:any;
  siteSelection:string;
}

export interface ILikesViewsInfo {
  id: string;
  likes: string;
  views: string;
}

export default class AthenaListRollupWebPart extends AthenaBaseHandlebarWebPart<IAthenaListRollupWebPartProps> {
  private _listOptions: IPropertyPaneDropdownOption[];
  private _listOptionsDisabled: boolean = true;
  private _columnOptions: IPropertyPaneDropdownOption[] = [];
  private _columnOptionsDisabled: boolean = true;
  private dataService: ListService.ListService;
  private searchService: SearchService.SearchService;

  private _externalSiteFieldEnabled: boolean = true;
  //private _externalListOptions: IPropertyPaneDropdownOption[];

  private _templateOptions: IPropertyPaneDropdownOption[];
  private _templateOptionsDisabled: boolean = true;
  private defaultListKeyValue: string = "KEY_HEADERTEXT_LIST";
  private defaultTemplateKeyValue: string = "KEY_HEADERTEXT_TEMPLATE";
  private _orderByDirectionOptions: IPropertyPaneDropdownOption[] = [{ key: "asc", text: strings.OrderAscLabel }, { key: "desc", text: strings.OrderDescLabel }];
  public readonly query = { selectQuery: "", expandQuery: "", filterQuery: "", orderQuery: "" };
  public readonly queryColNames = { Array: [] as string[] };
  private _templateFolder: string = "SiteAssets/templates/ListTemplates";
  private webpartName="AthenaListRollupWebpart";
  private favoritesList;
  private _appInsights: ApplicationInsights;
  
  protected async onInit(): Promise<void> {
    this.properties.updateViewLikes = true;
    this.properties.updateViewLinkInfo = null;
    const localCache = new LocalStorageCache();
    let appInstrumentkey = localCache.get(Constants.athenaInstrumentKey + this.context.pageContext.web.absoluteUrl.split("sites/")[1]);
    if (appInstrumentkey == null) {
        let dataService = new ListService.ListService(this.context, this.context.serviceScope);
        await dataService.getConfigFilesFromFolder(this.context.pageContext.web.absoluteUrl, this.context.pageContext.web.serverRelativeUrl + Constants.configUrl, Constants.athenaInstrumentKey)
            .then((keyFetched: string) => {appInstrumentkey = keyFetched;})
            .catch((err) => {
                console.error("ERROR Getting Config json: " + JSON.stringify(err));
            });
    }
    this._appInsights = new ApplicationInsights({config: {instrumentationKey: appInstrumentkey}});
    this._appInsights.loadAppInsights();
    return super.onInit();
  }

  private _onConfigure = (): void => {
    this.context.propertyPane.open();
  }

  // @ts-ignore
  protected get propertiesMetadata(): IWebPartPropertiesMetadata {
    return {
      "userFilter": { dynamicPropertyType: "object" }
    };
  }

  public async render(): Promise<void> {
    if (this.properties.listName === undefined || this.properties.listName.length === 0 || this.properties.templateName === undefined || this.properties.templateName.length === 0 || this.properties.templateName === this.defaultTemplateKeyValue) {
      if (window.location.search.indexOf("Mode=Edit") >= 0) {
        const element: React.ReactElement<IShowConfigureProps> = React.createElement(ShowConfigure, { onConfigure: this._onConfigure });
        ReactDom.render(element, this.domElement);
      }
      else {
        this.domElement.innerHTML = "";
      }
    }
    else {
      this.context.statusRenderer.displayLoadingIndicator(this.domElement, "");
      if (this.properties.updateViewLikes !== undefined && this.properties.updateViewLikes !== null && this.properties.updateViewLikes === true) {
        this.searchService = new SearchService.SearchService(this.context);
        this.properties.updateViewLinkInfo = await this.searchService.getLikesAndViews(this.properties.listId);
        this.properties.updateViewLikes = false;
      }
      const data = this.getListData()
        .then(async (listdata: any) => {
          let listValues = listdata.value;
          
         //Removed below column from data obtained through REST API call      
             for(var i=0;i<listValues.length;i++){
           delete listValues[i]['@odata.editLink'];
           delete listValues[i]['@odata.etag'];
           delete listValues[i]['@odata.id'];
           delete listValues[i]['@odata.type'];
          }
          
          
          let allCells: ILikesViewsInfo[] = [];
          if (this.properties.includeLikesAndViews !== undefined && this.properties.includeLikesAndViews === true) {
            if (this.properties.updateViewLinkInfo !== undefined && this.properties.updateViewLinkInfo !== null && this.properties.updateViewLinkInfo !== undefined && this.properties.updateViewLinkInfo.PrimaryQueryResult !== undefined && this.properties.updateViewLinkInfo.PrimaryQueryResult !== null && this.properties.updateViewLinkInfo.PrimaryQueryResult.RelevantResults !== undefined && this.properties.updateViewLinkInfo.PrimaryQueryResult.RelevantResults !== null) {
              this.properties.updateViewLinkInfo.PrimaryQueryResult.RelevantResults.Table.Rows.forEach(row => {
                const cellListItemId = row.Cells.find(c => c.Key === "ListItemId");
                if (cellListItemId !== undefined && cellListItemId !== null && cellListItemId.Value !== null && cellListItemId.Value !== undefined) {
                  const cellViewsCount = row.Cells.find(c => c.Key === "ViewCount");
                  const cellLikesCount = row.Cells.find(c => c.Key === "LikesCount");
                  allCells.push({ id: cellListItemId.Value, likes: cellLikesCount.Value !== null && cellLikesCount.Value !== undefined ? cellLikesCount.Value : "0", views: cellViewsCount.Value !== null && cellViewsCount.Value !== undefined ? cellViewsCount.Value : "0" });
                }
              });
            }

            listValues.forEach(listValue => {
              const cell = allCells.find(p => p.id == listValue.ID);
              listValue.likeCount = cell !== undefined && cell !== null ? cell.likes : "0";
              listValue.viewCount = cell !== undefined && cell !== null ? cell.views : "0";
            });
          }

          this.transformTemplate(listValues, this.context.pageContext.web.absoluteUrl + "/" + this._templateFolder + "/" + this.properties.templateName)
            .then((value: string) => {
              this.context.statusRenderer.clearLoadingIndicator(this.domElement);
              this.domElement.innerHTML = '<div class="${ styles.athenaListRollup }">' + value + '</div>';
            })
            .then(() => {
              if (this.properties.favoritesButton) {
                let favoritesArray;
                this.getSavedInsights()
                  .then(saved => {
                    favoritesArray = saved.value.filter(p => p.fields.AthenaUser == this.context.pageContext.user.loginName.toLowerCase());
                    this.favoritesList = favoritesArray;
                  }).then(() => {
                    let buttons = this.domElement.getElementsByClassName('favorite-button');
                    for (let index = 0; index < buttons.length; index++) {
                      let dataUrl = buttons[index].getAttribute("data-url");
                      if (!!favoritesArray && favoritesArray.length > 0) {
                        let isFavoriteButton = favoritesArray.filter(p => p.fields.AthenaPageUrl == dataUrl);
                        if (!!isFavoriteButton && isFavoriteButton.length > 0) {
                          let buttonChildren = buttons[index].children;
                          buttonChildren[0].setAttribute("src", this.context.pageContext.web.serverRelativeUrl + "/SiteAssets/Icons/HeartFilled.svg");
                        }
                      }
                      buttons[index].addEventListener('click', () => { this.onclickHeartIconBtn(buttons[index]); });
                    }
                  });
              }
            })
            .catch((err) => {
              console.error("ERROR Transforming handlebar template: " + err);
              this.context.statusRenderer.clearLoadingIndicator(this.domElement);
              this.domElement.innerHTML = '<div class="${ styles.athenaListRollup }">' + strings.ErrorLoadingListData + '</div>';
            });
        })
        .catch((err) => {
          console.error("ERROR loading list data: " + err);
          this.context.statusRenderer.clearLoadingIndicator(this.domElement);
          this.domElement.innerHTML = '<div class="${ styles.athenaListRollup }">' + strings.ErrorLoadingListData + '</div>';
        });
    }
  }

  private _graphClient: MSGraphClient;
  protected GetGraphClient(): Promise<MSGraphClient> {
    return this._graphClient ? Promise.resolve(this._graphClient) :
      this.context.msGraphClientFactory.getClient()
        .then(graphClient => {
          this._graphClient = graphClient;
          return graphClient;
        });
  }

  private onclickHeartIconBtn(e) {
    console.log("clicked on heart");
    this.getSavedInsights()
      .then(saved => {
        let favorites = saved.value.filter(p => p.fields.AthenaUser == this.context.pageContext.user.loginName.toLowerCase());
        let dataUrl = e.getAttribute("data-url");
        let isAlreadyFavorite = favorites.filter(p => p.fields.AthenaPageUrl == dataUrl);
        if (isAlreadyFavorite.length > 0) {
          this.deleteSavedInsight(dataUrl);
          e.children[0].setAttribute("src", this.context.pageContext.web.serverRelativeUrl + "/SiteAssets/Icons/HeartBorder.svg");
        }
        else {
          this.postNewItem(dataUrl);
          e.children[0].setAttribute("src", this.context.pageContext.web.serverRelativeUrl + "/SiteAssets/Icons/HeartFilled.svg");
        }
      });
  }

  private postNewItem(pageUrl = this.context.pageContext.site.serverRequestPath) {
    this.getPageDetails().then(pageDetails => {
      if (!!pageDetails) {
        this.GetGraphClient()
          .then(graph => {
            return graph.api('/sites/' + this.context.pageContext.site.id + '/lists/' + "MyFavorites" + '/items')
              .header('Content-Type', 'application/json')
              .version("v1.0")
              .post({
                "fields": {
                  'AthenaPageUrl': pageUrl,
                  'AthenaUser': this.context.pageContext.user.loginName.toLowerCase()
                }
              });
          });
      }
    });
  }

  private getSavedInsights(): Promise<any> {
    return new Promise((resolve, reject) => {
      this.GetGraphClient()
        .then(graphClient => {
          graphClient.api('/sites/' + this.context.pageContext.site.id + '/lists/' + "MyFavorites" + '/items?expand=fields')
            .header('Content-Type', 'application/json')
            .version("v1.0")
            .get((error, result, success) => {
              if (error) {
                reject(console.log("Failed to get the item"));
              }
              if (success) {
                resolve(result);
              }
            });
        });
    });
  }
  private getPageDetails(): Promise<any> {
    return new Promise((resolve, reject) => {
      this.GetGraphClient()
        .then(graphClient => {
          return graphClient.api('/sites/' + this.context.pageContext.site.id + '/lists/' + 'Site%20Pages' + '/items/' + this.context.pageContext.listItem.id)
            .header('Content-Type', 'application/json')
            .version("v1.0")
            .get((error, result, success) => {
              if (error) {
                reject(console.log("Failed to get the page item"));
              }
              if (success) {
                resolve(result);
              }
            });
        });
    });
  }

  private deleteSavedInsight(pageUrl = this.context.pageContext.site.serverRequestPath) {
    this.getSavedInsights().then(insights => {
      console.log(insights);
      if (!!insights && insights.value.length > 0) {
        const filteredItem = insights.value.filter(item => item.fields.AthenaPageUrl == pageUrl);
        if (!!filteredItem) {
          this.GetGraphClient()
            .then(graph => {
              return graph.api('/sites/' + this.context.pageContext.site.id + '/lists/' + "MyFavorites" + '/items/' + filteredItem[0].fields.id)
                .header('Content-Type', 'application/json')
                .version("v1.0")
                .delete();
            });
        }
      }
    });
  }

  private async getListData(): Promise<any> {
    // Get column for orderby
    this.query.orderQuery = (this.properties.orderByToggle && this.properties.orderByToggle.toString() === "true") ? "&$orderby=" + this.properties.orderByColumn + (this.properties.orderByDirection == "asc" ? "" : " desc") : "";

    // Get columns to expand
    this.query.expandQuery = '&$expand=';
    let expandColumns: any[] = [];
    this.properties.columnNames.forEach((columnName) => {
      if (columnName.indexOf("/") > 0) {
        expandColumns.push({ "n": columnName.split("/")[0] });
      }
    });
    const expandColumnsDestinct = expandColumns.filter((column1, i, arr) => {
      return arr.indexOf(arr.find(column2 => column2.n === column1.n)) === i;
    });
    expandColumnsDestinct.forEach((column) => {
      this.query.expandQuery = this.query.expandQuery + column.n + ",";
    });
    this.query.expandQuery = this.query.expandQuery.slice(0, -1);
    this.query.expandQuery = this.query.expandQuery !== "&$expand" ? this.query.expandQuery : "";

    // Get columns to query
    this.query.selectQuery = '?$select=';
    this.properties.columnNames.forEach((columnName) => {
      columnName = columnName == "Attachments" ? "AttachmentFiles" : columnName;
      this.query.selectQuery += `${columnName},`;
    });
    this.query.selectQuery = this.query.selectQuery.slice(0, -1);

    // Get filter statement
    this.query.filterQuery = "";
    let wpFilter: string = "";
    if (this.properties.filterByToggle && this.properties.filterByToggle.toString() === "true") {

      let lastOperator = null;
      let operator = null;
      if (this.properties.filterByCollectionData !== undefined && this.properties.filterByCollectionData.length > 0) {
        for (let i = 0; i < this.properties.filterByCollectionData.length; i++) {
          operator = (this.properties.filterByCollectionData[i].operator === undefined || this.properties.filterByCollectionData[i].operator === null) ? " or " : this.properties.filterByCollectionData[i].operator;
          lastOperator = (lastOperator === undefined || lastOperator === null) ? "" : lastOperator;
          wpFilter = wpFilter + lastOperator + this.properties.filterByCollectionData[i].columnNameProperty + this.properties.filterByCollectionData[i].condition + this.properties.filterByCollectionData[i].valueFilterCondition;
          lastOperator = operator;
        }
      }
    }

    let userFilter: string = "";
    let userFilterString: string = this.properties.userFilter.tryGetValue();
    if (userFilterString !== undefined && userFilterString != null && userFilterString.length > 0) {
      let userFilterArray: IFilterReturn = JSON.parse(userFilterString);
      if (userFilterArray != undefined && userFilterArray != null && (userFilterArray.DropDownMulti.length > 0 || userFilterArray.DropDownSingle.length > 0)) {
        userFilterArray.DropDownSingle.map((filter) => {
          userFilter = userFilter.length > 0 ? userFilter + " and " + filter : filter;
        });

        userFilterArray.DropDownMulti.map((filter) => {
          let mfilter: string = "";
          filter.options.map((multioption) => {
            mfilter = mfilter.length > 0 ? mfilter + " or " + multioption : multioption;
          });
          if (mfilter.length > 0 && userFilter.length > 0) {
            userFilter = userFilter + " and (" + mfilter + ")";
          }
          else if (mfilter.length > 0 && userFilter.length === 0) {
            userFilter = "(" + mfilter + ")";
          }
        });
      }
    }
    if (this.properties.enableAudienceTarget && this.properties.enableAudienceTarget.toString() === "true") {
      let targetAudienceFilter: string = "";
      let groupIDArray: any = [];
      let groupIDArrayDistinct: any = [];
      let groupListID = [];
      let userAzureGroups: any = await this.getUserGroups();
      const responseListData: any = await this.getAllListData();
      if(responseListData !=null) {
      const getGroupIDs = async (items = []) => {
        return await Promise.all(
            items.map(async item => {
            if (item.OData__ModernAudienceTargetUserFieldId != null) {
              item.OData__ModernAudienceTargetUserFieldId.forEach((element, index) => {
                groupListID.push(element);
              });
            }
          })
        );
      };
      const expandColumns1: any = await getGroupIDs(responseListData.value);
      console.log(groupListID);
      let getDistinctElements = async () => {
        return groupListID.filter((item, index)=> {
          return groupListID.indexOf(item) == index;
        });
      };
      groupIDArrayDistinct = await getDistinctElements();
    }
      groupIDArray = await this.checkUserBelongGroups(groupIDArrayDistinct, userAzureGroups);
      targetAudienceFilter = "(OData__ModernAudienceTargetUserFieldId eq null";
      if (groupIDArray.length > 0) {
        groupIDArray.forEach(group => {
          targetAudienceFilter = targetAudienceFilter + " or OData__ModernAudienceTargetUserFieldId eq '" + group + "'";
        });
      }
      targetAudienceFilter =  targetAudienceFilter + ")";
      if (wpFilter.length > 0) {
        wpFilter = wpFilter + " and "+ targetAudienceFilter;
      }
      else {
        wpFilter = targetAudienceFilter;
      }
      if (userFilter.length > 0 && wpFilter.length > 0) {
        this.query.filterQuery = "&$filter=(" + userFilter + ") and (" + wpFilter + ")";
      }
      else if (userFilter.length > 0) {
        this.query.filterQuery = "&$filter=" + userFilter;
      }
      else if (wpFilter.length > 0) {
        this.query.filterQuery = "&$filter=" + wpFilter;
      }
      let url = this.properties.siteUrl + '/_api/web/lists/GetByTitle(\'' + this.properties.listName + '\')/Items/' + this.query.selectQuery + this.query.expandQuery + this.query.filterQuery + "&$top=" + this.properties.itemCount + this.query.orderQuery;
      //let url = this.context.pageContext.web.absoluteUrl + '/_api/web/lists/GetByTitle(\'' + this.properties.listName + '\')/Items/' + this.query.selectQuery + this.query.expandQuery + this.query.filterQuery + "&$top=" + this.properties.itemCount + this.query.orderQuery;
      console.log("ROLLUP URL: " + url);
      return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          if (response.status !== 200) {
            this._appInsights.trackException({exception: new Error(response.status.toString()), severityLevel:SeverityLevel.Error, properties:{email :this.context.pageContext.user.email,component:this.webpartName, method:"Error while fetching data from list"}});
            throw "Error loading list data [" + response.status + "]";
          }
          return response.json();
        })
        .catch((err) => {
          this._appInsights.trackException({exception: new Error(err), severityLevel:SeverityLevel.Error, properties:{email :this.context.pageContext.user.email,component:this.webpartName, method:"Error loading list data", err}});
          throw "Error loading list data [" + err + "]";
        });
    }
    else {
      if (userFilter.length > 0 && wpFilter.length > 0) {
        this.query.filterQuery = "&$filter=(" + userFilter + ") and (" + wpFilter + ")";
      }
      else if (userFilter.length > 0) {
        this.query.filterQuery = "&$filter=" + userFilter;
      }
      else if (wpFilter.length > 0) {
        this.query.filterQuery = "&$filter=" + wpFilter;
      }
      let url = this.properties.siteUrl+ '/_api/web/lists/GetByTitle(\'' + this.properties.listName + '\')/Items/' + this.query.selectQuery + this.query.expandQuery + this.query.filterQuery + "&$top=" + this.properties.itemCount + this.query.orderQuery;
      //let url = this.context.pageContext.web.absoluteUrl + '/_api/web/lists/GetByTitle(\'' + this.properties.listName + '\')/Items/' + this.query.selectQuery + this.query.expandQuery + this.query.filterQuery + "&$top=" + this.properties.itemCount + this.query.orderQuery;
      console.log("ROLLUP URL: " + url);
      return this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
        .then((response: SPHttpClientResponse) => {
          if (response.status !== 200) {
            throw "Error loading list data [" + response.status + "]";
          }
          return response.json();
        })
        .catch((err) => {
          throw "Error loading list data [" + err + "]";
        });
    }

  }
  private async getUserGroups(): Promise<any> {
    const endpoint: string = `https://graph.microsoft.com/v1.0/me/getMemberGroups`;
    const response: any = await this.GetGraphClient()
      .then(graph => {
        return graph.api(endpoint)
          .header('Content-Type', 'application/json')
          .version("v1.0")
          .post({
            "securityEnabledOnly": false,
          });
      });

    let graphResponse: [] = response.value;
    return graphResponse;
  }
  public async checkUserBelongGroups(data, graphResponse) {
    let generatedResponse = [];
    await Promise.all(data.map(async (elem) => {
      try {
        let groupID = await this.getGroupName(elem);
        const groupName = groupID.split('|');
        if (this.isInArray(groupName[2], graphResponse)) {
          generatedResponse.push(elem);
        }
      } catch (error) {
        this._appInsights.trackException({exception: new Error(error), severityLevel:SeverityLevel.Error, properties:{email :this.context.pageContext.user.email,component:this.webpartName, method:"Error loading checkUserBelongGroups", error}});
        console.log('error' + error);
      }
    }));
    return generatedResponse;
  }
  private isInArray(value, array) {
    return array.indexOf(value) > -1;
  }
  private getGroupName = (userId) => {
    let url = this.context.pageContext.web.absoluteUrl + `/_api/Web/GetUserById('${userId}')`;
    return new Promise<string>((resolve: (LoginName: string) => void, reject: (error: any) => void): void => {
      this.context.spHttpClient.get(url,
        SPHttpClient.configurations.v1,
        {
          headers: new Headers()
        })
        .then((response: SPHttpClientResponse) => {
          return response.json();
        }, (error: any): void => {
          reject(error);
        })
        .then((response): void => {
          resolve(response.LoginName);
        });
    });
  }
  private async getAllListData(): Promise<any> {
    return this.context.spHttpClient.get(
      this.context.pageContext.web.absoluteUrl +
      "/_api/web/lists/GetByTitle('" +
      escape(this.properties.listName) +
      "')/Items?&$top=2000",
      SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        return response.json();
      });
  }
  public getTargetFilterQuery(): Promise<string> {
    return new Promise<string>((resolve: (targetAudienceFilter: string) => void, reject: (error: any) => void): void => {
      const res = this.context.spHttpClient.get(this.context.pageContext.site.absoluteUrl + "/_api/web/CurrentUser/Groups",
        SPHttpClient.configurations.v1)
        .then(async (groupResponse: SPHttpClientResponse) => {
          groupResponse.json().then((groupsData: any) => {
            let targetAudienceFilter = "(OData__ModernAudienceTargetUserFieldId eq null)";
            var groups = groupsData.value;
            groups.forEach(group => {
              targetAudienceFilter = targetAudienceFilter + " or (OData__ModernAudienceTargetUserFieldId eq '" + group.Id + "')";
            });
            resolve(targetAudienceFilter);
          });
        });
    });
  }

  // https://dreamsof.dev/2020-09-21-typescript-upgrade-breaking-dataversion-get-override-spfx11/
  // @ts-ignore
  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  //Triggered when the property pane is first opened
  protected onPropertyPaneConfigurationStart(): void {
    let siteurl: string = Utilities.getCurrentSiteCollectionUrl();
    let siterelativeurl: string = Utilities.getCurrentSiteRelativeCollectionUrl();
    this._listOptionsDisabled = true;
    this._columnOptionsDisabled = true;
    this._templateOptionsDisabled = true;
    if (this.properties.itemCount === undefined) {
      this.properties.itemCount = "5";
    }
    this.context.statusRenderer.displayLoadingIndicator(this.domElement, "");
    this.dataService = new ListService.ListService(this.context, this.context.serviceScope);
    if(this.properties.siteSelection=="Other"){
      this._externalSiteFieldEnabled=false;
        this.dataService.getExternalSitelistNames(strings.ddlSelectListDefaultLabel, this.defaultListKeyValue, "",this.properties.siteUrl)
        .then ((externalLists: IPropertyPaneDropdownOption[])=>{
          this._listOptions=externalLists;
          this._listOptionsDisabled = false;
          this.context.propertyPane.refresh();
        });
      }
    if(this.properties.siteSelection=="Current"){
        this._externalSiteFieldEnabled=true;
    this.dataService.getListNames(strings.ddlSelectListDefaultLabel, this.defaultListKeyValue, "")
      .then((lists: IPropertyPaneDropdownOption[]) => {
       this._listOptions = lists;
        this._listOptionsDisabled = false;
        this._columnOptions = [];
        this.context.propertyPane.refresh();


        if (this.properties.listName) {
          if (this.properties.listName !== this.defaultListKeyValue) {
            this.dataService.getListColumnNames(this.properties.listId, "Hidden eq false or EntityPropertyName eq 'PageLayoutType' or EntityPropertyName eq 'File_x0020_Type'")
              .then((columns) => {
                columns.columnInternalNames.push(
                  { key: "ServerUrl", value: "ServerUrl", istype: "Text", lookupField: null }
                );
                columns.columnInternalNames.push(
                  { key: "Content Type", value: "ContentType", istype: "Text", lookupField: null }
                );
                columns.columnInternalNames = columns.columnInternalNames.sort((a, b) => (a.key > b.key) ? 1 : -1);
                columns.columnInternalNames.map((column: any) => {
                  if (column.istype && (column.istype === "UserMulti" || column.istype === "User")) {
                    this._columnOptions.push({ key: column.value + "/Title", text: column.key + " (Title)" });
                    this._columnOptions.push({ key: column.value + "/Name", text: column.key + " (Name)" });
                  }
                  else if (column.istype && (column.istype === "LookupMulti" || column.istype === "Lookup")) {
                    if (column.LookupList !== undefined && column.LookupList !== null && column.LookupList != "") {
                      this._columnOptions.push({ key: column.value + "/" + column.LookupField, text: column.key + " (" + column.LookupField + ")" });
                    }
                  }
                  else if (column.istype !== "Computed") {
                    this._columnOptions.push({ key: column.value, text: column.key });
                  }
                });

                this._columnOptionsDisabled = false;
                this.context.statusRenderer.clearLoadingIndicator(this.domElement);
                this.context.propertyPane.refresh();
                this.render();
              })
              .catch((err) => {
                console.error("ERROR loading list columns: " + JSON.stringify(err));
                this.properties.columnNames = ["Title"];
                this._columnOptionsDisabled = true;
                this.context.statusRenderer.clearLoadingIndicator(this.domElement);
                this.context.propertyPane.refresh();
                this.render();
              });
          }
          else {
            this.properties.columnNames = ["Title"];
            this._columnOptionsDisabled = true;
            this.context.statusRenderer.clearLoadingIndicator(this.domElement);
            this.context.propertyPane.refresh();
            this.render();
          }
        }
      })
      .catch((err) => {
        console.error("ERROR loading listnames: " + JSON.stringify(err));
        this.properties.columnNames = ["Title"];
        this._columnOptionsDisabled = true;
        this._listOptionsDisabled = true;
        this.context.statusRenderer.clearLoadingIndicator(this.domElement);
        this.context.propertyPane.refresh();
        this.render();
      });
    }
    this.dataService.getFilesFromFolder(strings.ddlSelectTemplateDefaultLabel, this.defaultTemplateKeyValue, this.context.pageContext.web.absoluteUrl, this.context.pageContext.web.serverRelativeUrl + "/" + this._templateFolder)
      .then((templates: IPropertyPaneDropdownOption[]) => {
        this._templateOptions = templates;
        this._templateOptionsDisabled = false;
        this.context.propertyPane.refresh();
        this.render();
      })
      .catch((err) => {
        console.error("ERROR loading templates: " + JSON.stringify(err));
        this._templateOptionsDisabled = true;
      });
  }

  

  //Triggered when a field is changed in the property pane
  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    if (propertyPath === 'siteSelection') {
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
      
        if (this.properties.siteSelection == newValue) {
          this.properties.siteSelection = this.properties.siteSelection;
          if(newValue=="Current"){this._externalSiteFieldEnabled=true;}

        }
    if(this.properties.siteSelection=="Other"){
      this._externalSiteFieldEnabled=false;
        this.dataService.getExternalSitelistNames(strings.ddlSelectListDefaultLabel, this.defaultListKeyValue, "",this.properties.siteUrl)
        .then ((externalLists: IPropertyPaneDropdownOption[])=>{
          this._listOptions=externalLists;
          this._listOptionsDisabled = false;
          this.context.propertyPane.refresh();
        });
      }
    }  
    if(this.properties.siteSelection=="Current"){
      this._externalSiteFieldEnabled=true;
  this.dataService.getListNames(strings.ddlSelectListDefaultLabel, this.defaultListKeyValue, "")
    .then((lists: IPropertyPaneDropdownOption[]) => {
     this._listOptions = lists;
      this._listOptionsDisabled = false;
      this._columnOptions = [];
      this.context.propertyPane.refresh();
    });
    }
    if (propertyPath === 'listId') {
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
      this.properties.updateViewLikes = true;
      this.properties.listName = "";
      (this._listOptions).forEach(list => {
        if (list.key == newValue) {
          this.properties.listName = list.text;
          this._columnOptions = [];
          return true;
        }
      });
      if(this.properties.siteSelection=="Other" ){
        let dataService = new ListService.ListService(this.context, this.context.serviceScope);
        dataService.getExternalListColumnNames(this.properties.siteUrl,this.properties.listId, "Hidden eq false")
          .then((columns) => {
            columns.columnInternalNames.push(
              { key: "ServerUrl", value: "ServerUrl", istype: "Text", lookupField: null }
            );
            columns.columnInternalNames.push(
              { key: "Content Type", value: "ContentType", istype: "Text", lookupField: null }
            );

            columns.columnInternalNames = columns.columnInternalNames.sort((a, b) => (a.key > b.key) ? 1 : -1);
            columns.columnInternalNames.map((column: any) => {
              if (column.istype && (column.istype === "UserMulti" || column.istype === "User")) {
                this._columnOptions.push({ key: column.value + "/Title", text: column.key + " (Title)" });
                this._columnOptions.push({ key: column.value + "/Name", text: column.key + " (Name)" });
              }
              else if (column.istype && (column.istype === "LookupMulti" || column.istype === "Lookup")) {
                if (column.LookupList !== undefined && column.LookupList !== null && column.LookupList != "") {
                  this._columnOptions.push({ key: column.value + "/" + column.LookupField, text: column.key + " (" + column.LookupField + ")" });
                }
              }
              else if (column.istype !== "Computed") {
                this._columnOptions.push({ key: column.value, text: column.key });
              }
            });

            this.properties.columnNames = ["Title"];
            this._columnOptionsDisabled = false;
            this.context.propertyPane.refresh();
          })
          .catch((err) => {
            console.error("ERROR loading list columns: " + JSON.stringify(err));
            this.properties.columnNames = ["Title"];
            this._columnOptionsDisabled = true;
            this.context.propertyPane.refresh();
          });
      }
      else {
        this._columnOptions = [];
        this._columnOptionsDisabled = true;
        this.properties.columnNames = ["Title"];
        this.context.propertyPane.refresh();
        this.render();
      }
    
      
      if (newValue !== this.defaultListKeyValue) {
        this.properties.columnNames = [];
        this.properties.orderByToggle = false;
        this.properties.orderByColumn = undefined;
        this.properties.orderByDirection = "asc";
        this.properties.filterByToggle = false;
        this.properties.enableAudienceTarget = false;
        this.properties.filterByCollectionData = undefined;
        this._columnOptions = [];

        let dataService = new ListService.ListService(this.context, this.context.serviceScope);
        dataService.getListColumnNames(this.properties.listId, "Hidden eq false")
          .then((columns) => {
            columns.columnInternalNames.push(
              { key: "ServerUrl", value: "ServerUrl", istype: "Text", lookupField: null }
            );
            columns.columnInternalNames.push(
              { key: "Content Type", value: "ContentType", istype: "Text", lookupField: null }
            );

            columns.columnInternalNames = columns.columnInternalNames.sort((a, b) => (a.key > b.key) ? 1 : -1);
            columns.columnInternalNames.map((column: any) => {
              if (column.istype && (column.istype === "UserMulti" || column.istype === "User")) {
                this._columnOptions.push({ key: column.value + "/Title", text: column.key + " (Title)" });
                this._columnOptions.push({ key: column.value + "/Name", text: column.key + " (Name)" });
              }
              else if (column.istype && (column.istype === "LookupMulti" || column.istype === "Lookup")) {
                if (column.LookupList !== undefined && column.LookupList !== null && column.LookupList != "") {
                  this._columnOptions.push({ key: column.value + "/" + column.LookupField, text: column.key + " (" + column.LookupField + ")" });
                }
              }
              else if (column.istype !== "Computed") {
                this._columnOptions.push({ key: column.value, text: column.key });
              }
            });

            this.properties.columnNames = ["Title"];
            this._columnOptionsDisabled = false;
            this.context.propertyPane.refresh();
          })
          .catch((err) => {
            console.error("ERROR loading list columns: " + JSON.stringify(err));
            this.properties.columnNames = ["Title"];
            this._columnOptionsDisabled = true;
            this.context.propertyPane.refresh();
          });
      }
      else {
        this._columnOptions = [];
        this._columnOptionsDisabled = true;
        this.properties.columnNames = ["Title"];
        this.context.propertyPane.refresh();
        this.render();
      }
    }
    else if (propertyPath === 'orderByToggle') {
      if (newValue === true) {
        this.properties.orderByColumn = "ID";
        this.properties.orderByDirection = "asc";
      }
      this.context.propertyPane.refresh();
      this.render();
    }
    else if (propertyPath === 'filterByToggle') {
      if (newValue === true) {
        this.properties.filterByCollectionData = undefined;
      }
      this.context.propertyPane.refresh();
      this.render();
    }
    else if (propertyPath === 'enableAudienceTarget') {
     /* if (newValue === true) {
        this.properties.filterByCollectionData = undefined;
      }*/
      this.context.propertyPane.refresh();
      this.render();
    }
    
    else {
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    }
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.listGroupName,
              groupFields: [
                PropertyPaneDropdown('siteSelection',{
                  label:"Select site",
                  options: [
                    {
                      key: "Current",
                      text:" Current ATHENA Site"
                    },
                    {
                      key: "Other",
                      text: "Other Site"
                    }
                  ],
                  selectedKey:this.properties.siteSelection
                }),
                
                PropertyPaneTextField('siteUrl', {
                  label: "Enter SiteUrl",
                  disabled: this._externalSiteFieldEnabled
                }),
                PropertyPaneDropdown('listId', {
                  label: strings.listNameFieldLabel,
                  options: this._listOptions,
                  disabled: this._listOptionsDisabled,
                  selectedKey: (this.properties.listId && this.properties.listId.length > 0 ? this.properties.listId : this.defaultListKeyValue)
                }),
                PropertyPaneSlider('itemCount', {
                  min: 0,
                  max: 100,
                  step: 1,
                  label: strings.itemCountLabel
                }),
                PropertyFieldMultiSelect('columnNames', {
                  key: 'columnNames',
                  label: "Select Columns",
                  options: this._columnOptions,
                  selectedKeys: this.properties.columnNames,
                  disabled: this._columnOptionsDisabled
                }),
                PropertyPaneToggle('orderByToggle', {
                  label: strings.OrderByFieldLabel,
                  disabled: this._columnOptionsDisabled
                }),
                PropertyPaneDropdown('orderByColumn', {
                  label: strings.ddlSelectOrderByDefaultLabel,
                  options: this._columnOptions,
                  disabled: this._columnOptionsDisabled || !((this.properties.orderByToggle !== undefined && this.properties.orderByToggle === true)),
                  selectedKey: this.properties.orderByColumn
                }),
                PropertyPaneDropdown('orderByDirection', {
                  label: strings.ddlSelectOrderDirectionDefaultLabel,
                  options: this._orderByDirectionOptions,
                  disabled: this._columnOptionsDisabled || !((this.properties.orderByToggle !== undefined && this.properties.orderByToggle === true)),
                  selectedKey: this.properties.orderByDirection !== undefined ? this.properties.orderByDirection : "asc"
                }),
                PropertyPaneToggle('filterByToggle', {
                  label: strings.FilterByFieldLabel,
                  disabled: this._columnOptionsDisabled
                }),
                PropertyFieldCollectionData("filterByCollectionData", {
                  key: "filterByQuery",
                  label: "",
                  panelHeader: strings.FilterParameterButtonLabel,
                  manageBtnLabel: strings.FilterParameterButtonLabel,
                  value: this.properties.filterByCollectionData,
                  disabled: this._columnOptionsDisabled || !((this.properties.filterByToggle !== undefined && this.properties.filterByToggle === true)),
                  fields: [
                    {
                      id: "columnNameProperty",
                      title: strings.FieldColumnNameLabel,
                      type: CustomCollectionFieldType.custom,
                      onCustomRender: (field, value, onUpdate, item, itemId, onError) => {
                        return (
                          React.createElement("div", { className: styles.fieldCollectionDiv },
                            React.createElement("input", {
                              id: "custom", type: "text", className: styles.fieldCollectionInput, list: "optionList", name: "custom", key: itemId, value: value, onChange: (event: React.FormEvent<HTMLInputElement>) => {
                                if (event.currentTarget.value === "error") {
                                  onError(field.id, "Value shouldn't be equal to error");
                                } else {
                                  onError(field.id, "");
                                }
                                onUpdate(field.id, event.currentTarget.value);
                              }
                            }),
                            React.createElement("datalist", { id: "optionList" },
                              this._columnOptions.sort((a, b) => (a.key > b.key) ? 1 : -1).map((element) => {
                                return React.createElement("option", { key: element.key, value: element.key });
                              })
                            )
                          )
                        );
                      },
                      required: true
                    },
                    {
                      id: "condition",
                      title: strings.FieldCondition,
                      type: CustomCollectionFieldType.dropdown,
                      options: [
                        {
                          key: " eq ",
                          text: strings.FieldConditionEQ
                        },
                        {
                          key: " ne ",
                          text: strings.FieldConditionNE
                        },
                        {
                          key: " gt ",
                          text: strings.FieldConditionGT
                        },
                        {
                          key: " ge ",
                          text: strings.FieldConditionGE
                        },
                        {
                          key: " lt ",
                          text: strings.FieldConditionLT
                        },
                        {
                          key: " le ",
                          text: strings.FieldConditionLE
                        }
                      ],
                      required: true
                    },
                    {
                      id: "valueFilterCondition",
                      title: strings.FieldFilterValue,
                      type: CustomCollectionFieldType.string,
                      required: true
                    },
                    {
                      id: "operator",
                      title: strings.FieldOpeartor,
                      type: CustomCollectionFieldType.dropdown,
                      options: [
                        {
                          key: "",
                          text: ""
                        },
                        {
                          key: " and ",
                          text: "AND"
                        },
                        {
                          key: " or ",
                          text: "OR"
                        },
                        {
                          key: " not ",
                          text: "NOT"
                        }
                      ],
                    },
                  ]
                }),
                PropertyPaneToggle('includeLikesAndViews', {
                  label: strings.IncludeLikesLabel,
                  disabled: this._columnOptionsDisabled
                }),
                PropertyPaneToggle('favoritesButton', {
                  label: strings.FavoritesButton,
                  disabled: this._columnOptionsDisabled
                }),
                PropertyPaneToggle('enableAudienceTarget', {
                  label: strings.EnableAudienceTargetFieldLabel,
                  disabled: this._columnOptionsDisabled
                }),
              ]
            },
            {
              groupName: strings.filterWebpartGroupName,
              groupFields: [
                PropertyPaneDynamicFieldSet({
                  label: strings.UserFilterWebPartLabel,
                  fields: [
                    PropertyPaneDynamicField('userFilter', {
                      label: strings.UserFilterWebPartText
                    })
                  ]
                })
              ]
            },
            {
              groupName: strings.templateGroupName,
              groupFields: [
                PropertyPaneDropdown('templateName', {
                  label: strings.templateNameFieldLabel,
                  options: this._templateOptions,
                  disabled: this._templateOptionsDisabled,
                  selectedKey: (this.properties.templateName && this.properties.templateName.length > 0 ? this.properties.templateName : this.defaultTemplateKeyValue)
                })
              ]
            }]
        }
      ]
    };
  }
}
