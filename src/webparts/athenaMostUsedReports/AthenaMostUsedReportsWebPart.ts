import * as React from 'react';
import * as ReactDom from 'react-dom';
import * as MicrosoftGraph from '@microsoft/microsoft-graph-types';
import { MSGraphClient } from '@microsoft/sp-http';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneDropdown, IPropertyPaneDropdownOption, PropertyPaneSlider, PropertyPaneToggle } from '@microsoft/sp-property-pane';
import * as strings from 'AthenaMostUsedReportsWebPartStrings';
import AthenaCustomizations from './components/AthenaMostUsedReports';
import { IAthenaMostUsedReportsProps } from './components/IAthenaMostUsedReportsProps';
import { IAthenaBaseProperties, AthenaBaseWebPart } from '../../framework/athenaBaseWebPart';
import { AthenaBaseHandlebarWebPart, IAthenaBaseHandlebarProperties } from '../../framework/athenaBaseHandlebarWebPart';
import HandlebarUtilities from '../../framework/HandlebarUtilities';
import * as ListService from '../../services/ListService';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { getOppositeEdge } from 'office-ui-fabric-react/lib/utilities/positioning';

export interface IAthenaMostUsedReportsWebPartProps extends IAthenaBaseHandlebarProperties {
  title: string;
  subTitle: string;
  description: string;
}

export default class AthenaMostUsedReportsWebPart extends AthenaBaseHandlebarWebPart<IAthenaMostUsedReportsWebPartProps> {

  private _templateOptions: IPropertyPaneDropdownOption[];
  private _templateOptionsDisabled: boolean = true;
  private dataService: ListService.ListService;
  private defaultTemplateKeyValue: string = "KEY_HEADERTEXT_TEMPLATE";
  private _templateFolder: string = "SiteAssets/templates/ListTemplates";

  public render(): void {
    let res;
    this.context.msGraphClientFactory
      .getClient()
      .then((client: MSGraphClient): void => {
       res = client.api('/sites/m365x430642.sharepoint.com,e079ae99-bb95-44cd-8dd3-8cdbb2d63aae,483db4f1-9975-4bc9-8f95-303c64bde4d8') // let res = client.api('/sites/'+ siteId + '/lists/'+ listId + '/items/'+ itemId + '/analytics')
      .get(); });
      console.log("Config" + JSON.stringify(res));
      

      
    const element: React.ReactElement<IAthenaMostUsedReportsProps> = React.createElement(
      AthenaCustomizations,
      {
        title: this.properties.title,
        subTitle: this.properties.subTitle,
        description: this.properties.description
      }
    );

    // ReactDom.render(element, this.domElement);

    this.domElement.innerHTML = '<img src="' + HandlebarUtilities.loaderImageHelper + '"></img>';
    this.transformString({ "name": "John Doe", "title": "Something" }, "<div>Name: {{name}} - Title: {{title}}</div>").then((value: string) => {
      this.domElement.innerHTML = value;
    });
  }

  private getItemViews( listId :string, siteId : string, itemId : string) : any{
      this.context.msGraphClientFactory
      .getClient()
      .then((client: MSGraphClient): void => {
       let res = client.api('/sites/483db4f1-9975-4bc9-8f95-303c64bde4d8') // let res = client.api('/sites/'+ siteId + '/lists/'+ listId + '/items/'+ itemId + '/analytics')
      .get();
    });
    
  }



  private getSavedForLaterData(): Promise<any> {
    return new Promise((resolve) => {
      this.context.msGraphClientFactory
      .getClient()
      .then((c: MSGraphClient): void => {
        c.api('https://graph.microsoft.com/v1.0/me/drive/following').get().then(savedpages => {

          let favorites = savedpages.value.map(s => ({ name : s. name, webUrl: s.webUrl}) );
          
          this.getSitePagesProperties().then((pagesproperties: any) => {

            let pages = pagesproperties.value
              .filter(p => p.Tag == "Report")
              .map(p => ({
                id: p.Id,
                image: p.BannerImageUrl.Url,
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
    const url = this.context.pageContext.web.absoluteUrl + "/_api/web/Lists/GetByTitle('Site Pages')/items?$filter=Tag+eq+%27Report%27";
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

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  // https://dreamsof.dev/2020-09-21-typescript-upgrade-breaking-dataversion-get-override-spfx11/
  // @ts-ignore
  protected get dataVersion(): Version {
    return Version.parse('1.0');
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
