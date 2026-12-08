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

import * as strings from 'AskHrWebPartStrings';
import AskHr from './components/AskHr';
import { IAskHrProps, IAskHrContent, ASKHR_DEFAULTS } from './components/IAskHrProps';
import { sp } from '@pnp/sp/presets/all';

export interface IAskHrWebPartProps extends IAskHrContent {
  description: string;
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