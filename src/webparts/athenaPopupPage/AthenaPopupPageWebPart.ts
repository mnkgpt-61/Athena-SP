import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneToggle, PropertyPaneSlider, PropertyPaneLabel } from '@microsoft/sp-property-pane';
import { PropertyFieldFilePicker, IFilePickerResult } from "@pnp/spfx-property-controls/lib/PropertyFieldFilePicker"; // IPropertyFieldFilePickerProps
import { FilePickerTabType } from '@pnp/spfx-property-controls/lib/propertyFields/filePicker/filePickerControls/FilePicker.types';

import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'AthenaPopupPageWebPartStrings';
import AthenaPopupPage from './components/AthenaPopupPage';
import { IAthenaPopupPageProps } from './components/IAthenaPopupPageProps';

export interface IAthenaPopupPageWebPartProps {
  popupUrl: string;
  buttonText: string;
  closeButtonText: string;
  filePickerResult: IFilePickerResult;
  showIconInCorner: boolean;
  setWidthPct: number;
  setHeightPct: number;
}

export default class AthenaPopupPageWebPart extends BaseClientSideWebPart<IAthenaPopupPageWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  protected onInit(): Promise<void> {
    this._environmentMessage = this._getEnvironmentMessage();

    return super.onInit();
  }

  public render(): void {
    const element: React.ReactElement<IAthenaPopupPageProps> = React.createElement(
      AthenaPopupPage,
      {
        popupUrl: this.properties.popupUrl,
        buttonText: this.properties.buttonText,
        closeButtonText: strings.CloseButtonLabel,
        showIconInCorner: this.properties.showIconInCorner,
        setWidthPct: this.properties.setWidthPct,
        setHeightPct: this.properties.setHeightPct
      }
    );

    ReactDom.render(element, this.domElement);
  }

  private _getEnvironmentMessage(): string {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams
      return this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
    }

    return this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment;
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;
    this.domElement.style.setProperty('--bodyText', semanticColors.bodyText);
    this.domElement.style.setProperty('--link', semanticColors.link);
    this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered);

  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  // https://pnp.github.io/sp-dev-fx-property-controls/controls/PropertyFieldFilePicker/
  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyFieldFilePicker('filePicker', {
                  context: this.context,
                  filePickerResult: this.properties.filePickerResult,
                  onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                  properties: this.properties,
                  onSave: (e: IFilePickerResult) => { console.log(e); this.properties.filePickerResult = e; this.properties.popupUrl = e.fileAbsoluteUrl; },
                  onChanged: (e: IFilePickerResult) => { console.log(e); this.properties.filePickerResult = e; this.properties.popupUrl = e.fileAbsoluteUrl; },
                  key: "filePickerId",
                  buttonLabel: strings.FilePickerButtonLabel,
                  label: strings.FilePickerLabel,
                  buttonIcon: "FabricOpenFolderHorizontal",
                  required: true,
                  hideRecentTab: true,
                  hideWebSearchTab: true,
                  hideStockImages: true,
                  hideOrganisationalAssetTab: true,
                  hideOneDriveTab: true,
                  hideSiteFilesTab: true,
                  hideLocalUploadTab: true,
                  hideLinkUploadTab: true,
                  storeLastActiveTab: false,
                  defaultSelectedTab: FilePickerTabType.SiteFilesTab,
                  allowExternalLinks: true,
                  includePageLibraries: true,
                  checkIfFileExists: true,
                  accepts: [".aspx"]
                }),
                PropertyPaneLabel('popupUrl', {
                  text: strings.PopupUrlLabel
                }),
                PropertyPaneTextField('buttonText', {
                  label: strings.ButtonLabel
                }),
                PropertyPaneToggle('showIconInCorner', {
                  label: strings.ShowIconInCornerLabel,
                  checked: this.properties.showIconInCorner
                }),
                PropertyPaneSlider('setWidthPct', {
                  label: strings.SetWidthLabel,
                  min: 10,
                  max: 100,
                  showValue: true,
                  value: this.properties.setWidthPct,
                  step: 1
                }),
                PropertyPaneSlider('setHeightPct', {
                  label: strings.SetHeightLabel,
                  min: 10,
                  max: 100,
                  showValue: true,
                  value: this.properties.setHeightPct,
                  step: 1
                }),
              ]
            }
          ]
        }
      ]
    };
  }
}
