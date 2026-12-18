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

import * as strings from 'NrsHomePageWebPartStrings';
import NrsHomePage from './components/NrsHomePage';
import { INrsHomePageProps, INrsHomePageContent, NRS_DEFAULTS } from './components/INrsHomePageProps';
import { sp } from '@pnp/sp/presets/all';
import {
  PropertyFieldFilePicker, IFilePickerResult
} from '@pnp/spfx-property-controls/lib/PropertyFieldFilePicker';

import {
  SPHttpClient,
  SPHttpClientResponse
} from "@microsoft/sp-http";

export interface INrsHomePageWebPartProps extends INrsHomePageContent {
  description: string;
  filePickerResult: IFilePickerResult;
  bannerImageUrl: string;
}

export default class NrsHomePageWebPart extends BaseClientSideWebPart<INrsHomePageWebPartProps> {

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
    const element: React.ReactElement<INrsHomePageProps> = React.createElement(
      NrsHomePage,
      {
        // all editable text / link properties (see INrsHomePageContent)
        ...this.properties,
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        context: this.context
        // filePickerResult: this.properties.filePickerResult,
        // bannerImageUrl: this.properties.bannerImageUrl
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
  private _field(key: keyof INrsHomePageContent, label: string, multiline: boolean = false): IPropertyPaneField<any> {
    return PropertyPaneTextField(key, {
      label: label,
      multiline: multiline,
      rows: multiline ? 4 : undefined,
      resizable: multiline,
      placeholder: NRS_DEFAULTS[key]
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
                  context:this.context as any,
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
                this._field('HRPolicieTitle', 'Hero - Eyebrow text'),
                this._field('HRPolicieDescription', 'Hero - Title', true),
                this._field('HRPolicieSource', 'Hero - Description', true)
              ]
            },
            {
              groupName: 'Welcome section',
              groupFields: [
                this._field('welcomeLabel', 'Welcome - Label'),
                this._field('welcomeTitle', 'Welcome - Header', true),
                this._field('welcomeDescription', 'Welcome - Description', true),
                this._field('welcomePrimaryBtnText', 'Primary button - Text'),
                this._field('welcomePrimaryBtnLink', 'Primary button - Link'),
                this._field('welcomeSecondaryBtnText', 'Secondary button - Text'),
                this._field('welcomeSecondaryBtnLink', 'Secondary button - Link')
              ]
            },
            {
              groupName: 'Explore the Hub',
              groupFields: [
                this._field('exploreTitle', 'Header'),
                this._field('exploreDescription', 'Sub header / description', true)
              ]
            },
            {
              groupName: 'Policy journey',
              groupFields: [
                this._field('journeyTitle', 'Header'),
                this._field('journeyDescription', 'Sub header / description', true),
                this._field('journeyNotice', 'Notice text', true)
              ]
            },
            {
              groupName: 'Browse by HR domain',
              groupFields: [
                this._field('domainTitle', 'Header'),
                this._field('domainDescription', 'Sub header / description', true),
                this._field('domainViewAllText', 'Link - Text'),
                this._field('domainViewAllLink', 'Link - URL')
              ]
            },
            {
              groupName: 'Recently updated policies',
              groupFields: [
                this._field('recentTitle', 'Header'),
                this._field('recentDescription', 'Sub header / description', true),
                this._field('recentViewAllText', 'Link - Text'),
                this._field('recentViewAllLink', 'Link - URL')
              ]
            },
            {
              groupName: 'HR Policies A to Z banner',
              groupFields: [
                this._field('azIconText', 'Icon text'),
                this._field('azTitle', 'Header'),
                this._field('azDescription', 'Description', true),
                this._field('azBtnText', 'Button - Text'),
                this._field('azBtnLink', 'Button - Link')
              ]
            },
            {
              groupName: 'News and announcements',
              groupFields: [
                this._field('newsTitle', 'Header'),
                this._field('newsSeeAllText', 'Link - Text'),
                this._field('newsSeeAllLink', 'Link - URL')
              ]
            },
            {
              groupName: 'Quick card - FAQs',
              groupFields: [
                this._field('faqTitle', 'Header'),
                this._field('faqDescription', 'Description', true),
                this._field('faqLinkText', 'Link - Text'),
                this._field('faqLink', 'Link - URL (card and link)')
              ]
            },
            {
              groupName: 'Quick card - Ask HR',
              groupFields: [
                this._field('askHrTitle', 'Header'),
                this._field('askHrDescription', 'Description', true),
                this._field('askHrLinkText', 'Link - Text'),
                this._field('askHrLink', 'Link - URL (card and link)')
              ]
            }
          ]
        }
      ]
    };
  }
}