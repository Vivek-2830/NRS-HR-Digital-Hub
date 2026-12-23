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

import { sp } from '@pnp/sp/presets/all';
import {
  PropertyFieldFilePicker, IFilePickerResult
} from '@pnp/spfx-property-controls/lib/PropertyFieldFilePicker';

import * as strings from 'FormsAndResourcesWebPartStrings';
import FormsAndResources from './components/FormsAndResources';
import { IFormsAndResourcesProps, IFormsAndResourcesContent, FR_DEFAULTS } from './components/IFormsAndResourcesProps';

export interface IFormsAndResourcesWebPartProps extends IFormsAndResourcesContent {
  description: string;
  listTitle: string;
  hrDomainField: string;
  typeField: string;
  nameField: string;
  filePickerResult: IFilePickerResult;
  bannerImageUrl: string;
}

export default class FormsAndResourcesWebPart extends BaseClientSideWebPart<IFormsAndResourcesWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  protected onInit(): Promise<void> {
    this._environmentMessage = this._getEnvironmentMessage();

    return super.onInit().then(() => {
      sp.setup({ spfxContext: this.context as any });
    });
  }

  public render(): void {
    const element: React.ReactElement<IFormsAndResourcesProps> = React.createElement(
      FormsAndResources,
      {
        // all editable text / link properties (see IFormsAndResourcesContent)
        ...this.properties,
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        siteUrl: this.context.pageContext.web.absoluteUrl.replace(/\/$/, ''),
        listTitle: this.properties.listTitle || 'HR Policies',
        hrDomainField: this.properties.hrDomainField || 'HRDomain',
        typeField: this.properties.typeField || 'PolicyType',
        nameField: this.properties.nameField || 'Title'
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
  private _field(key: keyof IFormsAndResourcesContent, label: string, multiline: boolean = false, description?: string): IPropertyPaneField<any> {
    return PropertyPaneTextField(key, {
      label: label,
      description: description,
      multiline: multiline,
      rows: multiline ? 4 : undefined,
      resizable: multiline,
      placeholder: FR_DEFAULTS[key]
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
              groupName: 'Data source',
              groupFields: [
                PropertyPaneTextField('listTitle', {
                  label: 'Document library name'
                }),
                PropertyPaneTextField('hrDomainField', {
                  label: 'HR Domain column (lookup) - internal name'
                }),
                PropertyPaneTextField('typeField', {
                  label: 'Type column (choice) - internal name'
                }),
                PropertyPaneTextField('nameField', {
                  label: 'Name column (single line of text) - internal name'
                })
              ]
            },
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
                this._field('breadcrumbHomeLink', 'Home - Link (empty = current site)'),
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
              groupName: 'Filters and search',
              groupFields: [
                this._field('allDomainsText', 'Domain dropdown - "all" option text'),
                this._field('allTypesText', 'Type dropdown - "all" option text'),
                this._field('searchPlaceholder', 'Search box placeholder')
              ]
            },
            {
              groupName: 'Table headers',
              groupFields: [
                this._field('resourceColumnTitle', 'Form or resource column'),
                this._field('domainColumnTitle', 'HR domain column'),
                this._field('typeColumnTitle', 'Type column')
              ]
            },
            {
              groupName: 'Messages and notes',
              groupFields: [
                this._field('loadingText', 'Loading message'),
                this._field('noResultsText', 'No results message'),
                this._field('noAccessText', 'No access message', true),
                this._field('viewNote', 'Note below the table', true)
              ]
            },
            {
              groupName: 'Bottom card - FAQs',
              groupFields: [
                this._field('faqCardTitle', 'Header'),
                this._field('faqCardDescription', 'Description', true),
                this._field('faqCardLinkText', 'Link - Text'),
                this._field('faqCardLink', 'Link - URL (card and link)')
              ]
            },
            {
              groupName: 'Bottom card - Ask HR',
              groupFields: [
                this._field('askHrCardTitle', 'Header'),
                this._field('askHrCardDescription', 'Description', true),
                this._field('askHrCardLinkText', 'Link - Text'),
                this._field('askHrCardLink', 'Link - URL (card and link)')
              ]
            }
          ]
        }
      ]
    };
  }
}