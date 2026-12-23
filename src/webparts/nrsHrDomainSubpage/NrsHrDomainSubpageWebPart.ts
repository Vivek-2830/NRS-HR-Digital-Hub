import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneButton,
  PropertyPaneButtonType,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { sp } from '@pnp/sp/presets/all';
import {
  PropertyFieldFilePicker, IFilePickerResult
} from '@pnp/spfx-property-controls/lib/PropertyFieldFilePicker';

import * as strings from 'NrsHrDomainSubpageWebPartStrings';
import NrsHrDomainSubpage from './components/NrsHrDomainSubpage';
import { INrsHrDomainSubpageProps } from './components/INrsHrDomainSubpageProps';
import { HrService } from '../nrsHrDomains/components/HrService';

export interface INrsHrDomainSubpageWebPartProps {
  homeUrl: string;
  domainPageUrl: string;
  hubList: string;
  library: string;
  filePickerResult: IFilePickerResult;
  bannerImageUrl: string;
}

export default class NrsHrDomainSubpageWebPart extends BaseClientSideWebPart<INrsHrDomainSubpageWebPartProps> {

  protected onInit(): Promise<void> {
    return super.onInit().then(() => {
      sp.setup({ spfxContext: this.context as any });
    });
  }

  public render(): void {
    const siteUrl: string = this.context.pageContext.web.absoluteUrl;

    const service: HrService = new HrService(
      this.context.spHttpClient,
      siteUrl,
      this.properties.hubList || 'HR Domain Hub',
      this.properties.library || 'HR Policies'
    );

    const element: React.ReactElement<INrsHrDomainSubpageProps> = React.createElement(
      NrsHrDomainSubpage,
      {
        service,
        siteUrl,
        homeUrl: this.properties.homeUrl || siteUrl,
        domainPageUrl: this.properties.domainPageUrl || undefined,
        bannerImageUrl: this.properties.bannerImageUrl
      }
    );

    ReactDom.render(element, this.domElement);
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
                })
              ]
            },
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('homeUrl', {
                  label: 'Home page URL (breadcrumb)'
                }),
                PropertyPaneTextField('domainPageUrl', {
                  label: 'HR Domains page URL (breadcrumb)'
                }),
                PropertyPaneTextField('hubList', {
                  label: 'Domain hub list title',
                  placeholder: 'HR Domain Hub'
                }),
                PropertyPaneTextField('library', {
                  label: 'Policies library title',
                  placeholder: 'HR Policies'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}