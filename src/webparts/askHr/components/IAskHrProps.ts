/**
 * All text / link content that can be edited from the web part property pane.
 * Every field is optional: when a field is empty the default in ASKHR_DEFAULTS is used.
 */
export interface IAskHrContent {
  heroTitle?: string;
  breadcrumbHomeText?: string;
  breadcrumbHomeLink?: string;
  breadcrumbCurrentText?: string;
  pageTitle?: string;
  pageDescription?: string;
  AskHRTitle?: string;
  AskHRDescription?: string;
  portalBtnText?: string;
  ServicePortalLink?: string;
  contactTitle?: string;
  expectTitle?: string;
  tierColumnTitle?: string;
  coversColumnTitle?: string;
  responseColumnTitle?: string;
  EscalationHeading?: string;
  EscalationDescription?: string;
  faqIconText?: string;
  quickAnswer?: string;
  FAQsBaseQuestions?: string;
  faqBtnText?: string;
  BrowseFAQsLink?: string;
}

export const ASKHR_DEFAULTS: Required<IAskHrContent> = {
  heroTitle: 'HR Policies and Procedures',
  breadcrumbHomeText: 'Home',
  breadcrumbHomeLink: '#',
  breadcrumbCurrentText: 'Ask HR, Help and Support',
  pageTitle: 'Ask HR, Help and Support',
  pageDescription: 'The Human Capital Management Group is here to help. Raise a question through the People Service Portal, or use the channels below.',
  AskHRTitle: 'Ask HR',
  AskHRDescription: 'Submit a question or request through the People Service Portal, the Service HR helpdesk, and track it to resolution.',
  portalBtnText: 'Open the People Service Portal',
  ServicePortalLink: '#',
  contactTitle: 'Other ways to reach us',
  expectTitle: 'What to expect',
  tierColumnTitle: 'Service tier',
  coversColumnTitle: 'What it covers',
  responseColumnTitle: 'Response standard',
  EscalationHeading: 'Escalation',
  EscalationDescription: 'If your request is not resolved within the service standard above, ask for it to be escalated to the Director, Workforce Management through the People Service Portal.',
  faqIconText: 'FAQ',
  quickAnswer: 'Looking for a quick answer?',
  FAQsBaseQuestions: 'The FAQs and Knowledge Base cover the questions we are asked most across HR.',
  faqBtnText: 'Browse the FAQs',
  BrowseFAQsLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/FAQsandKnowledgeBase.aspx',
};

export interface IAskHrProps extends IAskHrContent {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: any;
}