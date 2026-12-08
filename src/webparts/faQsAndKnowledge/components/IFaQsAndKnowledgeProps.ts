/**
 * All text / link content that can be edited from the web part property pane.
 * Every field is optional: when a field is empty the default in FAQ_DEFAULTS is used.
 */
export interface IFaQsAndKnowledgeContent {
  heroTitle?: string;
  breadcrumbHomeText?: string;
  breadcrumbHomeLink?: string;
  breadcrumbCurrentText?: string;
  faqsTitle?: string;
  faqsDescription?: string;
  knowledgeFaqsTitle?: string;
  glossaryTitle?: string;
  knowledgeArticlesTitle?: string;
  HelpTitle?: string;
  HelpDescription?: string;
  helpButtonText?: string;
  HRPortalLink?: string;
}

export const FAQ_DEFAULTS: Required<IFaQsAndKnowledgeContent> = {
  heroTitle: 'HR Policies and Procedures',
  breadcrumbHomeText: 'Home',
  breadcrumbHomeLink: '#',
  breadcrumbCurrentText: 'FAQs and Knowledge Base',
  faqsTitle: 'FAQs',
  faqsDescription: 'Quick answers to common questions, plain English definitions, and short guides across HR. Select a category to open it.',
  knowledgeFaqsTitle: 'Knowledge Base FAQs',
  glossaryTitle: 'Definitions and glossary',
  knowledgeArticlesTitle: 'Knowledge articles',
  HelpTitle: 'Still need help?',
  HelpDescription: 'If your question is not answered here, raise a request through the People Service Portal.',
  helpButtonText: 'Ask HR',
  HRPortalLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/AskHR.aspx',
};

export interface IFaQsAndKnowledgeProps extends IFaQsAndKnowledgeContent {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: any;
}