import { HrService } from '../components/HrService';

/**
 * All text / link content that can be edited from the web part property pane.
 * Every field is optional: when a field is empty the default in HR_DEFAULTS is used.
 * Tokens {domain}, {count} and {policyWord} can be used in the texts that support them.
 */
export interface INrsHrDomainsContent {
  heroTitle?: string;
  breadcrumbHomeText?: string;
  breadcrumbHomeLink?: string;
  breadcrumbDomainsText?: string;
  breadcrumbDomainsLink?: string;
  overviewTitle?: string;
  overviewText?: string;
  policiesTitle?: string;
  proceduresTitle?: string;
  formsTitle?: string;
  guidesTitle?: string;
  resourcesTitle?: string;
  faqTitle?: string;
  faq1Question?: string;
  faq1Answer?: string;
  faq2Question?: string;
  faq2Answer?: string;
  faqSeeAllText?: string;
  faqSeeAllLink?: string;
  askBannerTitle?: string;
  askBannerDescription?: string;
  askBannerBtnText?: string;
  ServicePortalLink?: string;
  faqCardTitle?: string;
  faqCardDescription?: string;
  faqCardLinkText?: string;
  faqCardLink?: string;
  askHrCardTitle?: string;
  askHrCardDescription?: string;
  askHrCardLinkText?: string;
  askHrCardLink?: string;
}

export const HR_DEFAULTS: Required<INrsHrDomainsContent> = {
  heroTitle: 'HR Policies and Procedures',
  breadcrumbHomeText: 'Home',
  breadcrumbHomeLink: '',
  breadcrumbDomainsText: 'HR Domains',
  breadcrumbDomainsLink: '#',
  overviewTitle: 'Overview',
  overviewText: 'This domain holds {count} {policyWord}. Use the sections below to reach the policies, procedures, forms, guidance and resources for {domain}.',
  policiesTitle: 'Policies',
  proceduresTitle: 'Procedures',
  formsTitle: 'Forms',
  guidesTitle: 'Guides and checklists',
  resourcesTitle: 'Resources',
  faqTitle: 'FAQs',
  faq1Question: 'Where do I find the {domain} policies?',
  faq1Answer: 'They are listed in the Policies section above, and in the HR Policies A to Z.',
  faq2Question: 'Who do I contact about {domain}?',
  faq2Answer: 'Use Ask HR at the foot of this page to reach the People Service Portal.',
  faqSeeAllText: 'See all FAQs and the knowledge base',
  faqSeeAllLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/FAQsandKnowledgeBase.aspx',
  askBannerTitle: 'Ask HR about {domain}',
  askBannerDescription: 'Have a question this domain does not answer? Raise it through the People Service Portal.',
  askBannerBtnText: 'Open the People Service Portal',
  ServicePortalLink: 'https://myhcmd.nrs.gov.ng/dashboard',
  faqCardTitle: 'FAQs and Knowledge Base',
  faqCardDescription: 'Quick answers for this area of HR.',
  faqCardLinkText: 'Go to FAQs',
  faqCardLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/FAQsandKnowledgeBase.aspx',
  askHrCardTitle: 'Ask HR',
  askHrCardDescription: 'Raise a query through the People Service Portal.',
  askHrCardLinkText: 'Ask HR',
  askHrCardLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/AskHR.aspx',
};

export interface INrsHrDomainsProps extends INrsHrDomainsContent {
  service: HrService;
  categoryId: number;
  siteUrl: string;
}