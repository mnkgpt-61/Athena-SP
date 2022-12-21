import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import * as strings from 'AthenaTourWebPartStrings';
import AthenaTour from './components/AthenaTour';
import { IAthenaTourProps } from './components/IAthenaTourProps';

//PnP imports
import { PropertyFieldCollectionData, CustomCollectionFieldType } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';
import { sp } from '@pnp/sp';
import { ClientsidePageFromFile } from "@pnp/sp/clientside-pages";
import "@pnp/sp/comments/clientside-page";
import "@pnp/sp/webs";
import { PropertyFieldFilePicker, IFilePickerResult } from "@pnp/spfx-property-controls/lib/PropertyFieldFilePicker";
import { BrowserUtilities } from '../../framework/BrowserUtilities';

export interface IAthenaTourWebPartProps {
  tourButtonText: string;
  tourStepsData: any[];
  filePickerResult: IFilePickerResult;
  absUrl: string;
  pictureWidth: number;
  pictureHeight: number;
  webpartUI: boolean;

}
export default class AthenaTourWebPart extends BaseClientSideWebPart<IAthenaTourWebPartProps> {
  private loadIndicator: boolean = true;
  private webpartList: any[] = new Array<any[]>();


  public onInit(): Promise<void> {
    return super.onInit().then(_ => {
      sp.setup({
        spfxContext: this.context

      });
    });
  }

  public render(): void {
    if (this.properties.filePickerResult) {
      this.properties.absUrl = this.properties.filePickerResult.fileAbsoluteUrl;
    }
    else {
      this.properties.absUrl = "";
    }
    this.properties.tourButtonText = (this.properties.tourButtonText == "") ? null : this.properties.tourButtonText;
    this.properties.absUrl = (this.properties.absUrl == "") ? null : this.properties.absUrl;

    const element: React.ReactElement<IAthenaTourProps> = React.createElement(
      AthenaTour,
      {
        tourButtonText: this.properties.tourButtonText,
        tourStepsData: this.properties.tourStepsData,
        context: this.context,
        imgUrl: this.properties.absUrl,
        pictureWidth: this.properties.pictureWidth,
        pictureHeight: this.properties.pictureHeight,
        webpartUI: this.properties.webpartUI
      }
    );
    if (BrowserUtilities.IsMobile() === false) {
      ReactDom.render(element, this.domElement);
    }
  }



  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }


  public getAllWebpartInPage = async (): Promise<any> => {

    let file = sp.web.getFileByServerRelativePath(this.context.pageContext.site.serverRequestPath);
    let page = await ClientsidePageFromFile(file);
    let webPartData: any[] = [];

    page.sections.forEach(section => {
      section.columns.forEach(column => {
        column.controls.forEach(control => {
          let webPartName = {};

          if (control.data.webPartData != undefined && (this.context.instanceId !== control.data.id)) {
            webPartName = `sec[${section.order}] col[${column.order}] - ${control.data.webPartData.title}`;
            let webPart = { text: webPartName, key: control.data.webPartData.instanceId };
            webPartData.push(webPart);
          }

        });

      });
    });
    return webPartData;
  }
  protected onPropertyPaneConfigurationStart(): void {

    this.getAllWebpartInPage().then(data => {
      this.webpartList = data;
      this.loadIndicator = false;
      this.context.propertyPane.refresh();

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
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('tourButtonText', {
                  label: strings.ButtonFieldLabel
                }),
                PropertyFieldCollectionData("tourStepsData", {
                  key: "tourStepsData",
                  label: strings.tourStepsLabel,
                  panelHeader: strings.panelHeaderLabel,
                  manageBtnLabel: strings.buttonLabel,
                  value: this.properties.tourStepsData,
                  saveAndAddBtnLabel: strings.saveAndCloseBtn,
                  fields: [
                    {
                      id: "webPart",
                      title: strings.webPartColTitle,
                      type: CustomCollectionFieldType.dropdown,
                      options: this.webpartList,
                      required: true,
                    },
                    {
                      id: "stepDescription",
                      title: strings.descriptionColTitle,
                      type: CustomCollectionFieldType.custom,
                      onCustomRender: (field, value, onUpdate, item, itemId) => {
                        return (
                          React.createElement("div", null,
                            React.createElement("textarea",
                              {
                                style: { width: "350px", height: "100px" },
                                placeHolder: "Description",
                                key: itemId,
                                value: value,
                                onChange: (event: React.FormEvent<HTMLTextAreaElement>) => {
                                  onUpdate(field.id, event.currentTarget.value);
                                }
                              })
                          )
                        );
                      }
                    },
                    {
                      id: "position",
                      title: "Position",
                      type: CustomCollectionFieldType.number,
                      required: true,

                    },
                    {
                      id: "enabled",
                      title: "Enabled",
                      type: CustomCollectionFieldType.boolean,
                      defaultValue: true
                    }
                  ],
                  disabled: false
                }),
                PropertyFieldFilePicker('filePicker', {
                  context: this.context as any,
                  filePickerResult: this.properties.filePickerResult,
                  onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                  properties: this.properties,
                  onSave: (e: IFilePickerResult) => { console.log(e); this.properties.filePickerResult = e; },
                  onChanged: (e: IFilePickerResult) => { console.log(e); this.properties.filePickerResult = e; },
                  key: "filePickerId",
                  buttonLabel: "Image picker",
                  label: strings.filePickerLabel,
                  hideLocalUploadTab: true
                }),

                PropertyPaneTextField('pictureWidth', {
                  label: strings.pictureWidthLabel
                }),
                PropertyPaneTextField('pictureHeight', {
                  label: strings.pictureHeightLabel
                }),
                PropertyPaneToggle('webpartUI', {
                  label: strings.tourImageLabel,
                })

              ]
            }
          ]
        }
      ],
      loadingIndicatorDelayTime: 2,
      showLoadingIndicator: this.loadIndicator
    };
  }
}
