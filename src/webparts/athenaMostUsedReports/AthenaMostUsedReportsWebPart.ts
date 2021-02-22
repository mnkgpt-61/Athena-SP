import * as React from 'react';
import * as ReactDom from 'react-dom';
import * as MicrosoftGraph from '@microsoft/microsoft-graph-types';
import { MSGraphClient } from '@microsoft/sp-http';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneDropdown, IPropertyPaneDropdownOption, PropertyPaneSlider, PropertyPaneToggle } from '@microsoft/sp-property-pane';
import * as strings from 'AthenaMostUsedReportsWebPartStrings';
import { IAthenaMostUsedReportsProps } from './components/IAthenaMostUsedReportsProps';
import { IAthenaBaseProperties, AthenaBaseWebPart } from '../../framework/athenaBaseWebPart';
import { AthenaBaseHandlebarWebPart, IAthenaBaseHandlebarProperties } from '../../framework/athenaBaseHandlebarWebPart';
import HandlebarUtilities from '../../framework/HandlebarUtilities';
import * as ListService from '../../services/ListService';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { getOppositeEdge } from 'office-ui-fabric-react/lib/utilities/positioning';
import { SharepointPageDataService } from '../../services/SharepointPageDataService';
import { Utilities } from '../../framework/Utilities';

export interface IAthenaMostUsedReportsWebPartProps extends IAthenaBaseHandlebarProperties {
  title: string;
  subTitle: string;
  description: string;
  itemCount: string;
}

export default class AthenaMostUsedReportsWebPart extends AthenaBaseHandlebarWebPart<IAthenaMostUsedReportsWebPartProps> {
  private _templateOptions: IPropertyPaneDropdownOption[];
  private _templateOptionsDisabled: boolean = true;
  private dataService: ListService.ListService;
  private defaultTemplateKeyValue: string = "KEY_HEADERTEXT_TEMPLATE";
  private _templateFolder: string = "SiteAssets/templates/ListTemplates";

  public render(): void {
    if (this.properties.templateName && this.properties.templateName.length > 0 && this.properties.templateName !== this.defaultTemplateKeyValue) {
      this.context.statusRenderer.displayLoadingIndicator(this.domElement, "Loading");


    const dataService = new SharepointPageDataService(this.context, "AthenaPageType+eq+%27Report%27");
    dataService.GetAllPages().then((pages) => {  

    var sortedPages =  pages.sort(function(a, b) {
        return a.viewCount - b.viewCount;
    });
    sortedPages = sortedPages.reverse();

      console.log("Loading pages :" + JSON.stringify(pages));
      console.log("Loading pages :" + JSON.stringify(sortedPages));


    // Sort and show pages
    this.transformTemplate(sortedPages, this.context.pageContext.web.absoluteUrl + "/" + this._templateFolder + "/" + this.properties.templateName)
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

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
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
