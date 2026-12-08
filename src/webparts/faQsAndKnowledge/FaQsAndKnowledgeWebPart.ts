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

import * as strings from 'FaQsAndKnowledgeWebPartStrings';
import FaQsAndKnowledge from './components/FaQsAndKnowledge';
import { IFaQsAndKnowledgeProps, IFaQsAndKnowledgeContent, FAQ_DEFAULTS } from './components/IFaQsAndKnowledgeProps';
import { sp } from '@pnp/sp/presets/all';

export interface IFaQsAndKnowledgeWebPartProps extends IFaQsAndKnowledgeContent {
  description: string;
}

export default class FaQsAndKnowledgeWebPart extends BaseClientSideWebPart<IFaQsAndKnowledgeWebPartProps> {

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
    const element: React.ReactElement<IFaQsAndKnowledgeProps> = React.createElement(
      FaQsAndKnowledge,
      {
        // all editable text / link properties (see IFaQsAndKnowledgeContent)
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
  private _field(key: keyof IFaQsAndKnowledgeContent, label: string, multiline: boolean = false): IPropertyPaneField<any> {
    return PropertyPaneTextField(key, {
      label: label,
      multiline: multiline,
      rows: multiline ? 4 : undefined,
      resizable: multiline,
      placeholder: FAQ_DEFAULTS[key]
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
              groupName: 'FAQs section',
              groupFields: [
                this._field('faqsTitle', 'Header'),
                this._field('faqsDescription', 'Sub header / description', true)
              ]
            },
            {
              groupName: 'Knowledge Base FAQs section',
              groupFields: [
                this._field('knowledgeFaqsTitle', 'Header')
              ]
            },
            {
              groupName: 'Definitions and glossary section',
              groupFields: [
                this._field('glossaryTitle', 'Header')
              ]
            },
            {
              groupName: 'Knowledge articles section',
              groupFields: [
                this._field('knowledgeArticlesTitle', 'Header')
              ]
            },
            {
              groupName: 'Help card',
              groupFields: [
                this._field('HelpTitle', 'Header'),
                this._field('HelpDescription', 'Description', true),
                this._field('helpButtonText', 'Button - Text'),
                this._field('HRPortalLink', 'Button - Link (HR Portal Link)')
              ]
            }
          ]
        }
      ]
    };
  }
}