import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'ImageCarouselWebPartStrings';
import ImageCarousel from './components/ImageCarousel';
import { IImageCarouselProps } from './components/IImageCarouselProps';
import { IImageCarouselWebPartProps } from './IImageCarouselWebPartProps';
import { PropertyPaneSlider } from '@microsoft/sp-property-pane';


export default class ImageCarouselWebPart extends BaseClientSideWebPart<IImageCarouselWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  public render(): void {
    const element: React.ReactElement<IImageCarouselProps> = React.createElement(
      ImageCarousel,
      {
        folderPath: this.properties.folderPath,
        siteUrl: this.context.pageContext.web.absoluteUrl,
        intervalSeconds: this.properties.intervalSeconds,
        height: this.properties.height,
        spHttpClient: this.context.spHttpClient,
        context: this.context,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    // Valores por defecto seguros
    if (!this.properties.intervalSeconds || this.properties.intervalSeconds < 2) {
      this.properties.intervalSeconds = 5;
    }

    if (!this.properties.height || this.properties.height < 100) {
      this.properties.height = 300;
    }
    return this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
    });
  }



  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }

  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: "Configuración del carrusel"
          },
          groups: [
            {
              groupName: "Ajustes",
              groupFields: [
                PropertyPaneTextField('folderPath', {
                  label: 'Ruta de la carpeta de imágenes'
                }),
                PropertyPaneSlider('intervalSeconds', {
                  label: 'Intervalo (segundos)',
                  min: 2,
                  max: 20,
                  value: 5
                }),
                PropertyPaneSlider('height', {
                  label: 'Alto (px)',
                  min: 150,
                  max: 600,
                  value: 300
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
