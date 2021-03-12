import * as ReactDom from 'react-dom';
import { IPropertyPaneConfiguration, PropertyPaneTextField,PropertyPaneDropdown, IPropertyPaneDropdownOption, PropertyPaneSlider, PropertyPaneToggle} from '@microsoft/sp-property-pane';
import { DisplayMode, Version } from '@microsoft/sp-core-library';
import {
  BaseClientSideWebPart,
} from '@microsoft/sp-webpart-base';
import PnPTelemetry from "@pnp/telemetry-js";
const telemetry = PnPTelemetry.getInstance();
telemetry.optOut();
import { PropertyFieldFilePicker, IPropertyFieldFilePickerProps, IFilePickerResult } from "@pnp/spfx-property-controls/lib/PropertyFieldFilePicker";
import { escape } from '@microsoft/sp-lodash-subset';
import { Layer } from 'office-ui-fabric-react/lib/Layer';
//import { LocalStorageCache } from './../../framework/cache/LocalStorageCache';

import styles from './AthenaWelcomeToAthenaWebPart.module.scss';
import * as strings from 'AthenaWelcomeToAthenaWebPartStrings';
import { LocalStorageCache } from '../../framework/cache/LocalStorageCache';

export interface IAthenaWelcomeToAthenaWebPartProps {
  title: string;
  linkUrl: string;
  visible: boolean;
  filePickerResult: IFilePickerResult;
  absUrl: string;
  imageHeight: number;
  toggleValue: boolean;
}
var pictureWidth: number;
var pictureHeight: number;
var instanceID: string;

export default class AthenaWelcomeToAthenaWebPart extends BaseClientSideWebPart<IAthenaWelcomeToAthenaWebPartProps> {

  public render(): void {
    instanceID = this.instanceId;

    let expirationDate = localStorage.getItem('expires');
    console.log("check date is not null " + (expirationDate != null));
    this.properties.visible = true;
    if(expirationDate != null){
      if(Date.now() > Date.parse(expirationDate)){
        console.log("catch has expired: " + Date.now() + " expriation date: " + Date.parse(expirationDate) );
        this.properties.visible = true;
      }
      else{
        console.log("catch has not expired: " + Date.now() + " expriation date: " + Date.parse(expirationDate) );
        this.properties.visible = false;  //set to false
      }
    }
    pictureWidth = this.domElement.offsetWidth + 16;
    pictureHeight = Number((( pictureWidth / 16) * 9).toFixed(0));

    if(this.properties.filePickerResult){
      this.properties.absUrl = this.properties.filePickerResult.fileAbsoluteUrl;
    }  
    else{
      this.properties.absUrl = "src.jpg";
    }

    if(this.properties.visible == false && this.displayMode != DisplayMode.Edit && this.displayMode == DisplayMode.Read && !this.properties.toggleValue ){
      (document.querySelector("[id='"+ instanceID + "']") as any).style.display = "none";
    }
    else{
      this.displayWelcomeMessage();
      const element = document.getElementById("myBtn");
      element.addEventListener("click", this.hideWebPart, false);
    }
  }
  private displayWelcomeMessage(){
    this.domElement.innerHTML = `
      <div class="${ styles.athenaWelcomeToAthena }">
      <div class="${ styles.container }">
      <div class="${ styles.row }">  
          <span class="${ styles.title }">${this.properties.title}</span>          
          <p class="${ styles.img }">
          <a href="${this.properties.linkUrl}">
          <img src="${this.properties.absUrl}" alt="  configure image in the property pane" width="${pictureWidth}" height="${this.properties.imageHeight}">
      </a>      
          </p>  
          <div align="right">
            <a href="${this.properties.linkUrl}" class="${ styles.button }">
              <span class="${ styles.label }">Learn more</span> 
            </a>
            <a>
              <button class="${ styles.button }" id="myBtn" >Dismiss</button>
            </a>
          </div>
      </div>
    </div>
  </div>`;
  }

  private hideWebPart(): void {
    var expires = new Date(Date.now() + 365 * 24 * 60 * 60 * 1000);
    localStorage.setItem('expires', expires.toUTCString());
    console.log("Hiding Welcome webpart");
    if(this.displayMode != DisplayMode.Edit  && this.displayMode == DisplayMode.Read && !this.properties.toggleValue ){
      (document.querySelector("[id='"+ instanceID + "']") as any).style.display = "none";
    }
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
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField("title", {
                  label: strings.Title,
                }),
                PropertyPaneTextField("linkUrl", {
                  label: strings.LinkUrl,
                }),
                PropertyFieldFilePicker('filePicker', {
                  context: this.context,
                  filePickerResult: this.properties.filePickerResult,
                  onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                  properties: this.properties,
                  onSave: (e: IFilePickerResult) => { console.log(e); this.properties.filePickerResult = e;  },
                  onChanged: (e: IFilePickerResult) => { console.log(e); this.properties.filePickerResult = e;  },
                  key: "filePickerId",
                  buttonLabel: "Image picker",
                  label: "Image picker",                  
                }),
                PropertyPaneSlider('imageHeight',{  
                  label: strings.ImageHeightLabel,  
                  min:5,  
                  max:1080,  
                  value:5,               
                }),
                PropertyPaneToggle('toggleValue', {
                  label: strings.ToggleValueLabel
                })    
              ]
            }
          ]
        }
      ]
    };
  }
}
