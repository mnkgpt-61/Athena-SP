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
      const data = this.getSavedForLaterData()
      .then((resultdata: any) => {
          this.transformTemplate(resultdata, this.context.pageContext.web.absoluteUrl + "/" + this._templateFolder + "/" + this.properties.templateName)
            .then((value: string) => {
              this.context.statusRenderer.clearLoadingIndicator(this.domElement);
              this.domElement.innerHTML = '<div class="${ styles.AthenaSavedReports }">' + value + '</div>';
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

  private getSavedForLaterData(): Promise<any> {
      return new Promise((resolve) => {
        this.context.msGraphClientFactory
        .getClient()
        .then((c: MSGraphClient): void => {
          c.api('https://graph.microsoft.com/v1.0/me/drive/following').get().then(savedpages => {

            let favorites = savedpages.value.map(s => ({ name : s. name, webUrl: s.webUrl}) );
            
            this.getSitePagesProperties().then((pagesproperties: any) => {
              console.log("Pages properties: ", pagesproperties);
              let pages = pagesproperties.value
                .filter(p => p.AthenaPageType == "Report")
                .map(p => ({
                  id: p.Id,
                  image: p.ThumbnailImage != null ? JSON.parse(p.ThumbnailImage).serverRelativeUrl : "",
                  description: p.Description,
                  title: p.Title
                }) );

              Promise.all(pages.map(p => this.getFileNameById(p.id)))
              .then((pageNameObjects: any[]) => {

                let finalPages = pages.map(p => ({
                  id: p.id,
                  name: pageNameObjects.find(pno => pno.id == p.id).name,
                  image: p.image,
                  description: p.description,
                  title: p.title
                }));

                resolve(
                  finalPages.filter(f => favorites.some(fav => fav.name == f.name))
                    .map(f => ({
                      name: f.name,
                      webUrl: favorites.find(fav => fav.name == f.name).webUrl,
                      image: f.image,
                      description: f.description,
                      title: f.title
                    })
                ));
              });
            });
          });

        });
      }); 
  }

  private getFileNameById(id: string) : Promise<any>
  {
    return new Promise(resolve => {
      this.context.spHttpClient.get(this.context.pageContext.web.absoluteUrl +
        "/_api/web/Lists/GetByTitle('Site Pages')/items('" + id + "')/File",
        SPHttpClient.configurations.v1)
        .then((pageResonse: any) => {
          pageResonse.json()
            .then(pageFile => {
              resolve({ id: id, name: pageFile.Name });
            });
        });
    });
  }

  private getSitePagesProperties(): Promise<any> {
    return new Promise<any>((resolve, reject) => {
      const url = this.context.pageContext.web.absoluteUrl + "/_api/web/Lists/GetByTitle('Site Pages')/items?$filter=AthenaPageType+eq+%27Report%27";
      this.context.spHttpClient.get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        if (response.status !== 200) {
          resolve("Error loading list data [" + response.status + "]");
        }
        resolve(response.json()); 
      })
      .catch((err) => {
        reject("Error loading list data [" + err + "]");
      });
    });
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
