import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneDropdown,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import {
  ThemeProvider,
  ThemeChangedEventArgs,
  IReadonlyTheme
} from '@microsoft/sp-component-base';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'AthenaTextWebPartStrings';
import AthenaText from './components/AthenaText';
import { IAthenaTextProps } from './components/IAthenaTextProps';
import { BrowserUtilities } from '../../framework/BrowserUtilities';


export default class AthenaTextWebPart extends BaseClientSideWebPart<IAthenaTextProps> {
  private _themeProvider: ThemeProvider;
  private _themeVariant: IReadonlyTheme | undefined;
  private _textPositionStyle = 'static';
  protected onInit(): Promise<void> {
    this._themeProvider = this.context.serviceScope.consume(ThemeProvider.serviceKey);
    this._themeVariant = this._themeProvider.tryGetTheme();
    this._themeProvider.themeChangedEvent.add(this, this._handleThemeChangedEvent);
    return super.onInit();
  }

  public render(): void {
    if (BrowserUtilities.IsMobile() === false && this.properties.enableStickyText === true) {
      this._textPositionStyle = 'fixed';
    }
    else { this._textPositionStyle = 'static'; }
    const element: React.ReactElement<IAthenaTextProps> = React.createElement(
      AthenaText,
      {
        displayedText: this.properties.displayedText,
        selectedStyle: this.properties.selectedStyle,
        themeVariant: this._themeVariant,
        textLayout: this.properties.textLayout,
        position: this._textPositionStyle,
        enableStickyText: this.properties.enableStickyText
      }
    );

    //this.domElement.parentElement.parentElement.style.backgroundColor = "transparent";
    ReactDom.render(element, this.domElement);

  }

  private _handleThemeChangedEvent(args: ThemeChangedEventArgs): void {
    this._themeVariant = args.theme;
    this.render();
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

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
                PropertyPaneTextField('displayedText', {
                  label: strings.DisplayesTextFieldLabel,
                  multiline: true,
                  rows: 3
                }),
                PropertyPaneDropdown('selectedStyle', {
                  label: strings.StyleFieldLabel,
                  options: [
                    { key: "0", text: "None" },
                    { key: "1", text: "Heading with pink line" },
                    { key: "2", text: "Heading with dash" },
                    { key: "3", text: "Heading with uppercase 44px" },
                    { key: "4", text: "Heading with uppercase 36px" },
                    { key: "5", text: "Heading with uppercase 32px" },
                    { key: "6", text: "Heading with uppercase 28px" },
                    { key: "7", text: "Heading with uppercase 20px" },
                    { key: "17", text: "Heading with uppercase 18px" },
                    { key: "8", text: "Heading with uppercase 16px" },
                    { key: "9", text: "Heading 44px" },
                    { key: "15", text: "Heading 40px" },
                    { key: "10", text: "Heading 36px" },
                    { key: "11", text: "Heading 32px" },
                    { key: "12", text: "Heading 28px" },
                    { key: "13", text: "Heading 20px" },
                    { key: "16", text: "Heading 18px" },
                    { key: "14", text: "Heading 16px" }
                  ],
                  selectedKey: "0",
                }),
                PropertyPaneDropdown('textLayout', {
                  label: strings.LayoutFieldLabel,
                  options: [
                    { key: "0", text: "Left" },
                    { key: "1", text: "Center" },
                    { key: "2", text: "Right" },
                    { key: "3", text: "Justify" }
                  ],
                  selectedKey: "0",
                }),
                PropertyPaneToggle('enableStickyText', {
                  label: strings.EnableStickyLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
