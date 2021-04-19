import * as React from 'react';
import { Version } from '@microsoft/sp-core-library';
import { MSGraphClient } from '@microsoft/sp-http';
import * as MicrosoftGraph from '@microsoft/microsoft-graph-types';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneDropdown, IPropertyPaneDropdownOption, PropertyPaneSlider, PropertyPaneToggle } from '@microsoft/sp-property-pane';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { Utilities } from '../../framework/Utilities';
import { AthenaBaseHandlebarWebPart, IAthenaBaseHandlebarProperties } from '../../framework/athenaBaseHandlebarWebPart';

import styles from './components/AthenaSavedReports.module.scss';
import * as ListService from '../../services/ListService';
import * as strings from 'AthenaSavedReportsWebPartStrings';
import { IAthenaSavedReportsProps } from './components/IAthenaSavedReportsProps';
import { SharepointPageDataService } from '../../services/SharepointPageDataService';

export interface IAthenaSavedReportsWebPartProps extends IAthenaBaseHandlebarProperties{
  itemCount: string;
}

export default class AthenaSavedReportsWebPart extends AthenaBaseHandlebarWebPart<IAthenaSavedReportsWebPartProps> {
  private _templateOptions: IPropertyPaneDropdownOption[];
  private _templateOptionsDisabled: boolean = true;
  private dataService: ListService.ListService;
  private defaultTemplateKeyValue: string = "KEY_HEADERTEXT_TEMPLATE";
  private _templateFolder: string = "SiteAssets/templates/ListTemplates";


  public async render(): Promise<void> {
    if (this.properties.templateName && this.properties.templateName.length > 0 && this.properties.templateName !== this.defaultTemplateKeyValue) {
      this.context.statusRenderer.displayLoadingIndicator(this.domElement, "Loading");

      const dataService = new SharepointPageDataService(this.context, "AthenaPageType+eq+%27Report%27");

      dataService.GetFavoritePages()
      .then((resultdata: any) => {
        console.log(resultdata);
          this.transformTemplate(resultdata, this.context.pageContext.web.absoluteUrl + "/" + this._templateFolder + "/" + this.properties.templateName)
            .then((value: string) => {
              this.context.statusRenderer.clearLoadingIndicator(this.domElement);
              this.domElement.innerHTML = '<div class="${ styles.AthenaSavedReports }">' + value + '</div>';
            })
            .then(() => {
              let favoritesArray;
                    this.getSavedInsights()
                    .then(saved => {
                      favoritesArray = saved.value.filter(p => p.fields.AthenaUser == this.context.pageContext.user.loginName.toLowerCase());  
                      console.log(favoritesArray);            
                    })
                    .then(() => {
                      let buttons = this.domElement.getElementsByClassName('favorite-button');
                      for (let index = 0; index < buttons.length; index++) {                  
                        let dataUrl = buttons[index].getAttribute("data-url");
                        if(!!favoritesArray && favoritesArray.length > 0){
                          let isFavoriteButton = favoritesArray.filter(p => p.fields.AthenaPageUrl == dataUrl);
                          if(!!isFavoriteButton && isFavoriteButton.length > 0){
                            let buttonChildren = buttons[index].children;  
                            buttonChildren[0].setAttribute("src", this.context.pageContext.web.serverRelativeUrl +"/SiteAssets/Icons/HeartFilled.png");                     
                          }
                        }
                        console.log(buttons[index]);
                        buttons[index].addEventListener('click',() => {this.onclickHeartIconBtn(buttons[index]);});  
                      } 
                    });
            })
            .catch((err) => {
              console.error("ERROR Transforming handlebar template: " + err);
              this.context.statusRenderer.clearLoadingIndicator(this.domElement);
              this.domElement.innerHTML = '<div class="${ styles.AthenaSavedReports }">' + strings.ErrorLoadingListData + '</div>';
            });
        })
        .catch((err) => {
          console.error("ERROR loading list data: " + err);
          this.context.statusRenderer.clearLoadingIndicator(this.domElement);
          this.domElement.innerHTML = '<div class="${ styles.AthenaSavedReports }">' + strings.ErrorLoadingListData + '</div>';
        });
    }
    else {
      this.transformString({}, "<div>Select template</div>")
        .then((value: string) => {
          this.context.statusRenderer.clearLoadingIndicator(this.domElement);
          this.domElement.innerHTML = '<div class="${ styles.AthenaSavedReports }">' + value + '</div>';
        })
        .catch((err) => {
          console.error("ERROR Transforming handlebar template: " + err);
          this.context.statusRenderer.clearLoadingIndicator(this.domElement);
          this.domElement.innerHTML = '<div class="${ styles.AthenaSavedReports }">' + strings.ErrorLoadingListData + '</div>';
        });
    }
  }

  // @ts-ignore
  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected onPropertyPaneConfigurationStart(): void {
    let siteurl: string = Utilities.getCurrentSiteCollectionUrl();
    let siterelativeurl: string = Utilities.getCurrentSiteRelativeCollectionUrl();
    this._templateOptionsDisabled = true;
    if (this.properties.itemCount === undefined) {
      this.properties.itemCount = "5";
    }
    this.context.statusRenderer.displayLoadingIndicator(this.domElement, strings.LoadingMessage);
    this.dataService = new ListService.ListService(this.context, this.context.serviceScope);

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
        this.context.propertyPane.refresh();
        this.render();
      });
  }

  private onclickHeartIconBtn(e) {
    console.log("clicked on heart");
    this.getSavedInsights()
    .then(saved => {
      let favorites = saved.value.filter(p => p.fields.AthenaUser == this.context.pageContext.user.loginName.toLowerCase());     
      let dataUrl = e.getAttribute("data-url");
      let isAlreadyFavorite = favorites.filter(p => p.fields.AthenaPageUrl == dataUrl);
      if(isAlreadyFavorite.length > 0){
        this.deleteSavedInsight(dataUrl);
        e.children[0].setAttribute("src", this.context.pageContext.web.serverRelativeUrl +"/SiteAssets/Icons/Heart.png"); 
      }
      else{
        this.postNewItem(dataUrl);
        e.children[0].setAttribute("src", this.context.pageContext.web.serverRelativeUrl +"/SiteAssets/Icons/HeartFilled.png");
      }                             
    });
    }

    private postNewItem(pageUrl = this.context.pageContext.site.serverRequestPath){
      this.getPageDetails().then(pageDetails => {
        if(!!pageDetails){
          this.GetGraphClient()
          .then(graph => {
          return graph.api('/sites/' + this.context.pageContext.site.id + '/lists/'+ "MyFavorites" +'/items')
          .header('Content-Type','application/json')
          .version("v1.0")
          .post({
            "fields":{
              'AthenaPageUrl': pageUrl,
              'AthenaUser': this.context.pageContext.user.loginName.toLowerCase()
            }
          });});
      }});
    }

    private getPageDetails(): Promise<any> {
      return new Promise((resolve,reject) => {    
        this.GetGraphClient()
        .then(graphClient => {
          return graphClient.api('/sites/' + this.context.pageContext.site.id + '/lists/'+ 'Site%20Pages' +'/items/'+this.context.pageContext.listItem.id)
            .header('Content-Type','application/json')
            .version("v1.0")
            .get((error,result,success) => {          
              if(error){
                reject(console.log("Failed to get the page item"));
              }
              if(success){
                resolve(result);
              }
            });
          });
      });
    }
    
      private deleteSavedInsight(pageUrl = this.context.pageContext.site.serverRequestPath){
        this.getSavedInsights().then(insights => {
          console.log(insights);
          if(!!insights && insights.value.length > 0){       
            const filteredItem = insights.value.filter(item => item.fields.AthenaPageUrl == pageUrl);
            if(!!filteredItem){
            this.GetGraphClient()
            .then(graph => {
            return graph.api('/sites/' + this.context.pageContext.site.id + '/lists/'+ "MyFavorites" +'/items/'+filteredItem[0].fields.id)
            .header('Content-Type','application/json')
            .version("v1.0")
            .delete();});
          }
        }});
      }

  private _graphClient: MSGraphClient;
  protected GetGraphClient(): Promise<MSGraphClient> {
      return this._graphClient? Promise.resolve(this._graphClient) :
          this.context.msGraphClientFactory.getClient()
          .then(graphClient => {
              this._graphClient = graphClient;
              return graphClient;
          });
  }

  private getSavedInsights(): Promise<any> {
    return new Promise((resolve,reject) => {    
      this.GetGraphClient()
      .then(graphClient => {
        graphClient.api('/sites/' + this.context.pageContext.site.id + '/lists/'+ "MyFavorites" +'/items?expand=fields')
          .header('Content-Type','application/json')
          .version("v1.0")
          .get((error,result,success) => {          
            if(error){
              reject(console.log("Failed to get the item"));
            }
            if(success){
              resolve(result);
            }
          });
        });
    });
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
              groupName: strings.templateGroupName,
              groupFields: [
                PropertyPaneDropdown('templateName', {
                  label: strings.templateNameFieldLabel,
                  options: this._templateOptions,
                  disabled: this._templateOptionsDisabled,
                  selectedKey: (this.properties.templateName && this.properties.templateName.length > 0 ? this.properties.templateName : this.defaultTemplateKeyValue)
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
