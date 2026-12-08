import { WebPartContext } from '@microsoft/sp-webpart-base';

/**
 * All text / link content that can be edited from the web part property pane.
 * Every field is optional: when a field is empty the default in AZ_DEFAULTS is used.
 */
export interface INrsHrPoliciesAToZContent {
  bannerImageUrl?: string;
  bannerTitle?: string;
  breadcrumbHomeText?: string;
  breadcrumbHomeUrl?: string;
  breadcrumbMiddleText?: string;
  breadcrumbCurrentText?: string;
  pageTitle?: string;
  pageDescription?: string;
  allDomainsText?: string;
  searchPlaceholder?: string;
  policyColumnTitle?: string;
  domainColumnTitle?: string;
  typeColumnTitle?: string;
  loadingText?: string;
  noResultsText?: string;
  noAccessText?: string;
  faqCardTitle?: string;
  faqCardDescription?: string;
  faqCardLinkText?: string;
  faqCardLink?: string;
  askHrCardTitle?: string;
  askHrCardDescription?: string;
  askHrCardLinkText?: string;
  askHrCardLink?: string;
}

export const AZ_DEFAULTS: Required<INrsHrPoliciesAToZContent> = {
  bannerImageUrl: '',
  bannerTitle: 'HR Policies and Procedures',
  breadcrumbHomeText: 'Home',
  breadcrumbHomeUrl: '/',
  breadcrumbMiddleText: 'HR Policies & Procedures',
  breadcrumbCurrentText: 'HR Policies A to Z',
  pageTitle: 'HR Policies A to Z',
  pageDescription: 'Every NRS HR policy in one alphabetical list, each linking straight to its policy page',
  allDomainsText: 'All HR domains',
  searchPlaceholder: 'Search this list',
  policyColumnTitle: 'Policy',
  domainColumnTitle: 'HR domain',
  typeColumnTitle: 'Type',
  loadingText: 'Loading policies...',
  noResultsText: 'No matching policies found.',
  noAccessText: 'You are not a member of any HR domain group. Please contact HR for access.',
  faqCardTitle: 'FAQs and Knowledge Base',
  faqCardDescription: 'Quick answers for this area of HR.',
  faqCardLinkText: 'Go to FAQs',
  faqCardLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/FAQsandKnowledgeBase.aspx',
  askHrCardTitle: 'Ask HR',
  askHrCardDescription: 'Raise a query through the People Service Portal.',
  askHrCardLinkText: 'Ask HR',
  askHrCardLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/AskHR.aspx',
};

export interface INrsHrPoliciesAToZProps extends INrsHrPoliciesAToZContent {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;
}