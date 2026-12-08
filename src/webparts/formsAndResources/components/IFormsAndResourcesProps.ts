/**
 * All text / link content that can be edited from the web part property pane.
 * Every field is optional: when a field is empty the default in FR_DEFAULTS is used.
 */
export interface IFormsAndResourcesContent {
  heroTitle?: string;
  breadcrumbHomeText?: string;
  breadcrumbHomeLink?: string;
  breadcrumbCurrentText?: string;
  pageTitle?: string;
  pageDescription?: string;
  allDomainsText?: string;
  allTypesText?: string;
  searchPlaceholder?: string;
  resourceColumnTitle?: string;
  domainColumnTitle?: string;
  typeColumnTitle?: string;
  loadingText?: string;
  noResultsText?: string;
  noAccessText?: string;
  viewNote?: string;
  faqCardTitle?: string;
  faqCardDescription?: string;
  faqCardLinkText?: string;
  faqCardLink?: string;
  askHrCardTitle?: string;
  askHrCardDescription?: string;
  askHrCardLinkText?: string;
  askHrCardLink?: string;
}

export const FR_DEFAULTS: Required<IFormsAndResourcesContent> = {
  heroTitle: 'HR Policies and Procedures',
  breadcrumbHomeText: 'Home',
  breadcrumbHomeLink: '',
  breadcrumbCurrentText: 'Resources',
  pageTitle: 'Resources',
  pageDescription: 'One place for every HR form, template and checklist. Filter by HR domain or type, search the list, and download what you need.',
  allDomainsText: 'All HR domains',
  allTypesText: 'All types',
  searchPlaceholder: 'Search this list',
  resourceColumnTitle: 'Form or resource',
  domainColumnTitle: 'HR domain',
  typeColumnTitle: 'Type',
  loadingText: 'Loading...',
  noResultsText: 'No resources found.',
  noAccessText: 'You are not a member of any HR domain group. Please contact HR for access.',
  viewNote: 'This is a SharePoint document library view. Forms are linked to their policies and can be filtered by domain and type. Downloads are indicative in this prototype.',
  faqCardTitle: 'FAQs and Knowledge Base',
  faqCardDescription: 'Quick answers for this area of HR.',
  faqCardLinkText: 'Go to FAQs',
  faqCardLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/FAQsandKnowledgeBase.aspx',
  askHrCardTitle: 'Ask HR',
  askHrCardDescription: 'Raise a query through the People Service Portal.',
  askHrCardLinkText: 'Ask HR',
  askHrCardLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/AskHR.aspx',
};

export interface IFormsAndResourcesProps extends IFormsAndResourcesContent {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;

  // Dynamic data settings
  siteUrl: string;
  listTitle: string;       // Document library name
  hrDomainField: string;   // Lookup column (internal name)
  typeField: string;       // Choice column (internal name)
  nameField: string;
}
