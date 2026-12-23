import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  IPropertyPaneField,
  PropertyPaneButton,
  PropertyPaneButtonType,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'AskHrWebPartStrings';
import AskHr from './components/AskHr';
import { IAskHrProps, IAskHrContent, ASKHR_DEFAULTS } from './components/IAskHrProps';
import { sp } from '@pnp/sp/presets/all';
import {
  PropertyFieldFilePicker, IFilePickerResult
} from '@pnp/spfx-property-controls/lib/PropertyFieldFilePicker';

export interface IAskHrWebPartProps extends IAskHrContent {
  description: string;
  filePickerResult: IFilePickerResult;
  bannerImageUrl: string;
}

export default class AskHrWebPart extends BaseClientSideWebPart<IAskHrWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  protected onInit(): Promise<void> {
    this._environmentMessage = this._getEnvironmentMessage();

    sp.setup({
      spfxContext: this.context
    });

    return super.onInit();
  }

  public render(): void {
    const element: React.ReactElement<IAskHrProps> = React.createElement(
      AskHr,
      {
        // all editable text / link properties (see IAskHrContent)
        ...this.properties,
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        context: this.context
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

  /**
   * Takes the image chosen in the file picker, uploads it to Site Assets when it
   * comes from the local computer, stores its URL in bannerImageUrl and re-renders.
   */
  private async _saveBannerImage(result: IFilePickerResult): Promise<void> {
    try {
      let imageUrl: string;

      if (result.fileAbsoluteUrl) {
        // Already online (SharePoint, stock image, web link): use as is
        imageUrl = result.fileAbsoluteUrl;
      } else {
        // Chosen from the local computer: upload to Site Assets
        const file: File = await result.downloadFileContent();
        const webRelative = this.context.pageContext.web.serverRelativeUrl;
        const folderUrl = (webRelative === '/' ? '' : webRelative) + '/SiteAssets';

        const uploaded = await sp.web
          .getFolderByServerRelativeUrl(folderUrl)
          .files.add(file.name, file, true);

        imageUrl = uploaded.data.ServerRelativeUrl;
      }

      this._setBannerUrl(imageUrl);
    } catch (error) {
      console.error('Banner image upload error:', error);
    }
  }

  private _setBannerUrl(url: string): void {
    const oldValue = this.properties.bannerImageUrl;
    this.properties.bannerImageUrl = url;
    this.onPropertyPaneFieldChanged('bannerImageUrl', oldValue, url);
    this.render();
    this.context.propertyPane.refresh();
  }

  private _resetBanner = (): void => {
    this.properties.filePickerResult = undefined as any;
    this._setBannerUrl('');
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

  /**
   * Builds a text field that shows the default text as placeholder
   * (the default is used on the page whenever the field is left empty).
   */
  private _field(key: keyof IAskHrContent, label: string, multiline: boolean = false): IPropertyPaneField<any> {
    return PropertyPaneTextField(key, {
      label: label,
      multiline: multiline,
      rows: multiline ? 4 : undefined,
      resizable: multiline,
      placeholder: ASKHR_DEFAULTS[key]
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
              groupName: 'Hero banner',
              groupFields: [
                PropertyFieldFilePicker('filePickerResult', {
                  context: this.context as any,
                  filePickerResult: this.properties.filePickerResult,
                  onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                  properties: this.properties,
                  onSave: (result: IFilePickerResult) => {
                    this.properties.filePickerResult = result;
                    this._saveBannerImage(result);
                  },
                  onChanged: (result: IFilePickerResult) => {
                    this.properties.filePickerResult = result;
                  },
                  key: 'bannerFilePicker',
                  buttonLabel: 'Select banner image',
                  label: 'Hero - Banner image',
                  accepts: ['.png', '.jpg', '.jpeg', '.webp']
                }),
                PropertyPaneButton('resetBanner', {
                  text: 'Reset banner to default',
                  buttonType: PropertyPaneButtonType.Normal,
                  onClick: this._resetBanner
                }),
                this._field('heroTitle', 'Hero - Title')
              ]
            },
            {
              groupName: 'Breadcrumb',
              groupFields: [
                this._field('breadcrumbHomeText', 'Home - Text'),
                this._field('breadcrumbHomeLink', 'Home - Link'),
                this._field('breadcrumbCurrentText', 'Current page text')
              ]
            },
            {
              groupName: 'Page header',
              groupFields: [
                this._field('pageTitle', 'Title'),
                this._field('pageDescription', 'Description', true)
              ]
            },
            {
              groupName: 'Ask HR banner',
              groupFields: [
                this._field('AskHRTitle', 'Header'),
                this._field('AskHRDescription', 'Description', true),
                this._field('portalBtnText', 'Button - Text'),
                this._field('ServicePortalLink', 'Button - Link (Service Portal Link)')
              ]
            },
            {
              groupName: 'Other ways to reach us',
              groupFields: [
                this._field('contactTitle', 'Header')
              ]
            },
            {
              groupName: 'What to expect',
              groupFields: [
                this._field('expectTitle', 'Header'),
                this._field('tierColumnTitle', 'Service tier column'),
                this._field('coversColumnTitle', 'What it covers column'),
                this._field('responseColumnTitle', 'Response standard column')
              ]
            },
            {
              groupName: 'Escalation box',
              groupFields: [
                this._field('EscalationHeading', 'Header'),
                this._field('EscalationDescription', 'Description', true)
              ]
            },
            {
              groupName: 'FAQ banner',
              groupFields: [
                this._field('faqIconText', 'Icon text'),
                this._field('quickAnswer', 'Header'),
                this._field('FAQsBaseQuestions', 'Description', true),
                this._field('faqBtnText', 'Button - Text'),
                this._field('BrowseFAQsLink', 'Button - Link (Browse FAQs Link)')
              ]
            }
          ]
        }
      ]
    };
  }
}