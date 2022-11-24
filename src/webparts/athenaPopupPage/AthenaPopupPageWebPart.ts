import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneToggle, PropertyPaneSlider } from '@microsoft/sp-property-pane';
import { PropertyFieldFilePicker, IFilePickerResult } from "@pnp/spfx-property-controls/lib/PropertyFieldFilePicker"; // IPropertyFieldFilePickerProps
import { FilePickerTabType } from '@pnp/spfx-property-controls/lib/propertyFields/filePicker/filePickerControls/FilePicker.types';

import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'AthenaPopupPageWebPartStrings';
import styles from "./components/AthenaPopupPage.module.scss";

import AthenaPopupPage from './components/AthenaPopupPage';
import { IAthenaPopupPageProps } from './components/IAthenaPopupPageProps';

export interface IAthenaPopupPageWebPartProps {
  popupUrl: string;
  buttonText: string;
  closeButtonText: string;
  filePickerResult: IFilePickerResult;
  iconName: string;
  showIcon: boolean;
  showTextLabel: boolean;
  showIconInCorner: boolean;
  flowLocation: number;
  setWidthPct: number;
  setHeightPct: number;
}

export default class AthenaPopupPageWebPart extends BaseClientSideWebPart<IAthenaPopupPageWebPartProps> {
  private popupButtonModificationRunning: boolean = false;
  private moreButtonModificationRunning: boolean = false;
  private addPopupButtonToNavBarFunc: () => void;

  private FLOW_LEFT: number = 0;
  // private FLOW_CENTER: number = 1;
  // private FLOW_RIGHT: number = 2;

  protected onInit(): Promise<void> {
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
        setHeightPct: this.properties.setHeightPct,
        flowLocation: this.properties.flowLocation,
        iconName: this.properties.iconName,
        showIcon: this.properties.showIcon,
        showTextLabel: this.properties.showTextLabel
      }
    );

    // if (this.displayMode === DisplayMode.Read && this.properties.showIconInCorner === true) {

    //   let popupButtonWrapper = document.createElement("div");
    //   ReactDom.render(element, popupButtonWrapper);
    //   this.configurePopupButtonInActionBar(popupButtonWrapper);
    // }
    // else {
      ReactDom.render(element, this.domElement);
    // }
  }

  // private configurePopupButtonInActionBar(divElement: HTMLDivElement) {
  //   console.log("configurePopupButtonInActionBar() -> INSTANCEID: [" + this.instanceId + "]");
  //   this.getNavBar().then(navBar => {
  //     if (this.addPopupButtonToNavBarFunc) {
  //       navBar.removeEventListener("DOMSubtreeModified", this.addPopupButtonToNavBarFunc);
  //     }
  //     this.addPopupButtonToNavBarFunc = () => this.addPopupButtonToActionBar(navBar, divElement, this.instanceId);
  //     navBar.addEventListener("DOMSubtreeModified", this.addPopupButtonToNavBarFunc);
  //   });
  // }

  // private addPopupButtonToActionBar(navBar: Element, divElement: HTMLDivElement, instanceId: string) {
  //   const actionsWrapper = navBar.querySelector("[class^='actionsWrapper']");
  //   console.log("addPopupButtonToActionBar() -> INSTANCEID1: [" + instanceId + "]");
  //   instanceId = (instanceId === undefined || instanceId === null) ? "x" : instanceId;

  //   if (actionsWrapper) {
  //     let actions = actionsWrapper ? actionsWrapper.querySelector("[class^='actionsSubcellPopup" + instanceId + "']") : null;
  //     if (actions && actions.id !== ('AthenaPopupSubcell' + instanceId)) {
  //       actions.parentElement.removeChild(actions);
  //       actions = null;
  //     }
  //     if (!actions && !this.popupButtonModificationRunning) {
  //       this.popupButtonModificationRunning = true;
  //       setTimeout(() => {
  //         console.log("addPopupButtonToActionBar().timeOut1 -> INSTANCEID: [" + instanceId + "]");
  //         actions = document.createElement("div");
  //         actions.id = ('AthenaPopupSubcell' + instanceId);
  //         actions.classList.add("actionsSubcell");
  //         actions.classList.add("actionsSubcellPopup" + instanceId);
  //         actions.appendChild(divElement);
  //         actionsWrapper.appendChild(actions);
  //         this.popupButtonModificationRunning = false;
  //       });
  //     }
  //   }

  //   // let sideActionsWrapper = navBar.querySelector("[class^='sideActionsWrapper']");
  //   // if (sideActionsWrapper) {
  //   //   let moreActionButtonWrapper = sideActionsWrapper ? sideActionsWrapper.querySelector("[class^='moreActionButton']") : null;
  //   //   if (!moreActionButtonWrapper) {
  //   //     moreActionButtonWrapper = document.createElement("div");
  //   //     moreActionButtonWrapper.classList.add("moreActionButton");
  //   //     sideActionsWrapper.appendChild(moreActionButtonWrapper);
  //   //     setTimeout(() => {
  //   //       sideActionsWrapper.querySelectorAll(":not(.moreActionButton)")
  //   //         .forEach(elem => {
  //   //           if (elem.parentElement == sideActionsWrapper)
  //   //             sideActionsWrapper.removeChild(elem);
  //   //         });
  //   //     });
  //   //   }
  //   //   let moreButton: HTMLButtonElement = moreActionButtonWrapper ? moreActionButtonWrapper.querySelector("[aria-label='More'") : null;
  //   //   if (moreButton && moreButton.id !== ('popupMoreButton' + instanceId)) {
  //   //     moreButton.parentElement.removeChild(moreButton);
  //   //     moreButton = null;
  //   //   }
  //   //   if (!moreButton && !this.moreButtonModificationRunning) {
  //   //     this.moreButtonModificationRunning = true;
  //   //     setTimeout(() => {
  //   //       moreButton = this.generateMoreButton();
  //   //       console.log("addPopupButtonToActionBar().timeOut2 -> INSTANCEID: [" + instanceId + "]");
  //   //       moreButton.id = ('popupMoreButton' + instanceId);
  //   //       moreButton.style.backgroundColor = "rgb(255, 255, 255)";
  //   //       moreButton.style.borderStyle = "none";
  //   //       moreActionButtonWrapper.appendChild(moreButton);
  //   //       moreButton.addEventListener("click", (e) => {
  //   //         e.stopPropagation();
  //   //         const rect = moreButton.getBoundingClientRect();
  //   //         console.log("addPopupButtonToActionBar().addEventListener -> INSTANCEID: [" + instanceId + "]");

  //   //         if (!document.getElementById(('popupBox' + instanceId))) {
  //   //           const popUp = document.createElement("div");
  //   //           popUp.id = ('popupBox' + instanceId);
  //   //           popUp.className = styles.popupBox;
  //   //           popUp.style.top = rect.bottom + "px";
  //   //           popUp.style.right = (document.body.clientWidth - rect.right - 16) + "px";

  //   //           popUp.addEventListener("mouseenter", () => {
  //   //             popUp.style.backgroundColor = "rgb(244, 244, 244)";
  //   //           });
  //   //           popUp.addEventListener("mouseleave", () => {
  //   //             popUp.style.backgroundColor = "rgb(255, 255, 255)";
  //   //           });

  //   //           popUp.appendChild(divElement);

  //   //           const clickFunction = () => {
  //   //             window.removeEventListener("click", clickFunction);
  //   //             window.removeEventListener("resize", clickFunction);
  //   //             window.removeEventListener("wheel", clickFunction);
  //   //             popUp.parentElement.removeChild(popUp);
  //   //           };
  //   //           window.addEventListener("click", clickFunction);
  //   //           window.addEventListener("resize", clickFunction);
  //   //           window.addEventListener("wheel", clickFunction);

  //   //           document.body.appendChild(popUp);
  //   //         }
  //   //       });
  //   //       this.moreButtonModificationRunning = false;
  //   //     });
  //   //   }
  //   // }
  // }

  // private generateMoreButton(): HTMLButtonElement {
  //   const moreButton = document.createElement("button");
  //   moreButton.setAttribute("type", "button");
  //   moreButton.setAttribute("role", "button");
  //   moreButton.setAttribute("aria-label", "More");
  //   moreButton.className = styles.popupButtonIcon;

  //   moreButton.addEventListener("mouseenter", () => {
  //     moreButton.style.color = "rgb(86, 82, 72)";
  //     moreButton.style.backgroundColor = "rgb(181, 178, 168)";
  //   });
  //   moreButton.addEventListener("mouseleave", () => {
  //     moreButton.style.color = "rgb(110, 106, 94)";
  //     moreButton.style.backgroundColor = "transparent";
  //   });

  //   const flexContainer = document.createElement("span");
  //   flexContainer.className = styles.popupMoreButtonSpan;

  //   const icon = document.createElement("i");
  //   icon.innerText = "";
  //   icon.className = styles.popupMoreButtonIcon;

  //   flexContainer.appendChild(icon);
  //   moreButton.appendChild(flexContainer);

  //   return moreButton;
  // }

  // private getNavBar(iteration: number = 0): Promise<Element> {
  //   const WAITING_TIME = 100;
  //   const WAITTING_ITTERATIONS = 300;

  //   let navBar = document.querySelector("[data-automationid=SiteHeader]");
  //   if (navBar)
  //     return Promise.resolve(navBar);
  //   else {
  //     if (iteration < WAITTING_ITTERATIONS)
  //       return this.waiter(WAITING_TIME)
  //         .then(() => this.getNavBar(++iteration));
  //     else
  //       return Promise.reject("TIMEOUT");
  //   }
  // }

  // private waiter(timeMs: number): Promise<void> {
  //   return new Promise<void>((resolve) => {
  //     setTimeout(() => resolve(), timeMs);
  //   });
  // }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    const { semanticColors } = currentTheme;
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

    if (this.properties.showIcon === undefined || this.properties.showIcon === null) {
      this.properties.showIcon = false;
    }

    if (this.properties.showTextLabel === undefined || this.properties.showTextLabel === null) {
      this.properties.showTextLabel = true;
    }

    if (this.properties.flowLocation === undefined || this.properties.flowLocation === null) {
      this.properties.flowLocation = this.FLOW_LEFT;
    }

    if (this.properties.showIconInCorner === undefined || this.properties.showIconInCorner === null) {
      this.properties.showIconInCorner = false;
    }

    if (this.properties.setWidthPct === undefined || this.properties.setWidthPct === null) {
      this.properties.setWidthPct = 90;
    }

    if (this.properties.setHeightPct === undefined || this.properties.setHeightPct === null) {
      this.properties.setHeightPct = 90;
    }

    return {
      pages: [
        {
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyFieldFilePicker('filePicker', {
                  context: this.context as any,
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
                PropertyPaneTextField('buttonText', {
                  label: strings.ButtonLabel
                }),
                PropertyPaneToggle('showTextLabel', {
                  label: strings.ShowTextLabel,
                  checked: this.properties.showTextLabel
                }),
                PropertyPaneToggle('showIcon', {
                  label: strings.ShowIconLabel,
                  checked: this.properties.showIcon
                }),
                PropertyPaneTextField('iconName', {
                  description: strings.IconNameDescription,
                  label: strings.IconNameLabel,
                  disabled: !this.properties.showIcon
                }),
                // PropertyPaneToggle('showIconInCorner', {
                //   label: strings.ShowIconInCornerLabel,
                //   checked: this.properties.showIconInCorner
                // }),
                PropertyPaneSlider('flowLocation', {
                  label: strings.FlowLocationLabel,
                  min: 0,
                  max: 2,
                  showValue: false,
                  value: this.properties.flowLocation,
                  step: 1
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
