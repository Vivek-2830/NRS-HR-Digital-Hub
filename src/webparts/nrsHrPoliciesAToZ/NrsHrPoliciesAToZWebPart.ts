import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  IPropertyPaneField,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';

import * as strings from 'NrsHrPoliciesAToZWebPartStrings';
import NrsHrPoliciesAToZ from './components/NrsHrPoliciesAToZ';
import { INrsHrPoliciesAToZProps, INrsHrPoliciesAToZContent, AZ_DEFAULTS } from './components/INrsHrPoliciesAToZProps';

export interface INrsHrPoliciesAToZWebPartProps extends INrsHrPoliciesAToZContent {
  description: string;
}

export default class NrsHrPoliciesAToZWebPart extends BaseClientSideWebPart<INrsHrPoliciesAToZWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  protected onInit(): Promise<void> {
    this._environmentMessage = this._getEnvironmentMessage();

    return super.onInit();
  }

  public render(): void {
    const element: React.ReactElement<INrsHrPoliciesAToZProps> = React.createElement(
      NrsHrPoliciesAToZ,
      {
        // all editable text / link properties (see INrsHrPoliciesAToZContent)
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

  // protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
  //   return {
  //     pages: [
  //       {
  //         header: {
  //           description: strings.PropertyPaneDescription
  //         },
  //         groups: [
  //           {
  //             groupName: strings.BasicGroupName,
  //             groupFields: [
  //               PropertyPaneTextField('description', {
  //                 label: strings.DescriptionFieldLabel
  //               })
  //             ]
  //           }
  //         ]
  //       }
  //     ]
  //   };
  // }

  /**
   * Builds a text field that shows the default text as placeholder
   * (the default is used on the page whenever the field is left empty).
   */
  private _field(key: keyof INrsHrPoliciesAToZContent, label: string, multiline: boolean = false, description?: string): IPropertyPaneField<any> {
    return PropertyPaneTextField(key, {
      label: label,
      description: description,
      multiline: multiline,
      rows: multiline ? 4 : undefined,
      resizable: multiline,
      placeholder: AZ_DEFAULTS[key]
    });
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'HR Policies A to Z settings' },
          groups: [
          {
            groupName: 'Banner',
            groupFields: [
              this._field('bannerImageUrl', 'Banner image URL', false, 'Paste the full or site-relative URL of the image'),
              this._field('bannerTitle', 'Banner title')
            ]
          },
          {
            groupName: 'Breadcrumb',
            groupFields: [
              this._field('breadcrumbHomeText', 'Home link text'),
              this._field('breadcrumbHomeUrl', 'Home link URL'),
              this._field('breadcrumbMiddleText', 'Middle item text'),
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
            groupName: 'Filter and search',
            groupFields: [
              this._field('allDomainsText', 'Domain dropdown - "all" option text'),
              this._field('searchPlaceholder', 'Search box placeholder')
            ]
          },
          {
            groupName: 'Table headers',
            groupFields: [
              this._field('policyColumnTitle', 'Policy column'),
              this._field('domainColumnTitle', 'HR domain column'),
              this._field('typeColumnTitle', 'Type column')
            ]
          },
          {
            groupName: 'Messages',
            groupFields: [
              this._field('loadingText', 'Loading message'),
              this._field('noResultsText', 'No results message'),
              this._field('noAccessText', 'No access message', true)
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