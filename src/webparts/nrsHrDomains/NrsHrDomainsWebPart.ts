import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  IPropertyPaneField,
  PropertyPaneDropdown,
  IPropertyPaneDropdownOption,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';


import NrsHrDomains from './components/NrsHrDomains';
import { HrService } from './components/HrService';

import { INrsHrDomainsProps, INrsHrDomainsContent, HR_DEFAULTS } from './components/INrsHrDomainsProps';

export interface INrsHrDomainsWebPartProps extends INrsHrDomainsContent {
  service: HrService;
  categoryId: number;
  siteUrl: string;
}

export default class NrsHrDomainsWebPart extends BaseClientSideWebPart<INrsHrDomainsWebPartProps> {
  private service: HrService;
  private options: IPropertyPaneDropdownOption[] = [];
  private loadingOptions = false;

  protected async onInit(): Promise<void> {
    this.service = new HrService(
      this.context.spHttpClient,
      this.context.pageContext.web.absoluteUrl
    );
  }

  public render(): void {
    const element: React.ReactElement<INrsHrDomainsProps> = React.createElement(NrsHrDomains, {
      // all editable text / link properties (see INrsHrDomainsContent)
      ...this.properties,
      service: this.service,
      categoryId: Number(this.properties.categoryId),
      siteUrl: this.context.pageContext.web.absoluteUrl
    });
    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected async onPropertyPaneConfigurationStart(): Promise<void> {
    if (this.options.length || this.loadingOptions) return;
    this.loadingOptions = true;
    this.context.propertyPane.refresh();
    try {
      const domains = await this.service.getDomains();
      this.options = domains.map(d => ({ key: d.Id, text: d.Title }));
    } finally {
      this.loadingOptions = false;
      this.context.propertyPane.refresh();
    }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  /**
   * Builds a text field that shows the default text as placeholder
   * (the default is used on the page whenever the field is left empty).
   */
  private _field(key: keyof INrsHrDomainsContent, label: string, multiline: boolean = false, description?: string): IPropertyPaneField<any> {
    return PropertyPaneTextField(key, {
      label: label,
      description: description,
      multiline: multiline,
      rows: multiline ? 4 : undefined,
      resizable: multiline,
      placeholder: HR_DEFAULTS[key]
    });
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'HR Domain settings' },
          groups: [
            {
              groupName: 'Data',
              groupFields: [
                PropertyPaneDropdown('categoryId', {
                  label: 'Category (HR Domain Hub)',
                  options: this.options,
                  selectedKey: this.properties.categoryId,
                  disabled: this.loadingOptions
                })
              ]
            },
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
                this._field('breadcrumbHomeLink', 'Home - Link (empty = current site)'),
                this._field('breadcrumbDomainsText', 'HR Domains - Text'),
                this._field('breadcrumbDomainsLink', 'HR Domains - Link')
              ]
            },
            {
              groupName: 'Overview section',
              groupFields: [
                this._field('overviewTitle', 'Header'),
                this._field('overviewText', 'Description', true, 'You can use {domain}, {count} (number of policies) and {policyWord} (policy / policies).')
              ]
            },
            {
              groupName: 'Section headers',
              groupFields: [
                this._field('policiesTitle', 'Policies - Header'),
                this._field('proceduresTitle', 'Procedures - Header'),
                this._field('formsTitle', 'Forms - Header'),
                this._field('guidesTitle', 'Guides and checklists - Header'),
                this._field('resourcesTitle', 'Resources - Header')
              ]
            },
            {
              groupName: 'FAQ section',
              groupFields: [
                this._field('faqTitle', 'Header'),
                this._field('faq1Question', 'Question 1', true, 'You can use {domain} for the HR domain name.'),
                this._field('faq1Answer', 'Answer 1', true),
                this._field('faq2Question', 'Question 2', true, 'You can use {domain} for the HR domain name.'),
                this._field('faq2Answer', 'Answer 2', true),
                this._field('faqSeeAllText', 'Link - Text'),
                this._field('faqSeeAllLink', 'Link - URL',true,'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/FAQsandKnowledgeBase.aspx')
              ]
            },
            {
              groupName: 'Ask HR banner',
              groupFields: [
                this._field('askBannerTitle', 'Header', false, 'You can use {domain} for the HR domain name.'),
                this._field('askBannerDescription', 'Description', true),
                this._field('askBannerBtnText', 'Button - Text'),
                this._field('ServicePortalLink', 'Button - Link (Service Portal Link)')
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