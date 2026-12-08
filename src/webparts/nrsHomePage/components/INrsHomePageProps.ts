/**
 * All text / link content that can be edited from the web part property pane.
 * Every field is optional: when a field is empty the default in NRS_DEFAULTS is used.
 */
export interface INrsHomePageContent {
  HRPolicieTitle?: string;
  HRPolicieDescription?: string;
  HRPolicieSource?: string;
  welcomeLabel?: string;
  welcomeTitle?: string;
  welcomeDescription?: string;
  welcomePrimaryBtnText?: string;
  welcomePrimaryBtnLink?: string;
  welcomeSecondaryBtnText?: string;
  welcomeSecondaryBtnLink?: string;
  exploreTitle?: string;
  exploreDescription?: string;
  journeyTitle?: string;
  journeyDescription?: string;
  journeyNotice?: string;
  domainTitle?: string;
  domainDescription?: string;
  domainViewAllText?: string;
  domainViewAllLink?: string;
  recentTitle?: string;
  recentDescription?: string;
  recentViewAllText?: string;
  recentViewAllLink?: string;
  azIconText?: string;
  azTitle?: string;
  azDescription?: string;
  azBtnText?: string;
  azBtnLink?: string;
  newsTitle?: string;
  newsSeeAllText?: string;
  newsSeeAllLink?: string;
  faqTitle?: string;
  faqDescription?: string;
  faqLinkText?: string;
  faqLink?: string;
  askHrTitle?: string;
  askHrDescription?: string;
  askHrLinkText?: string;
  askHrLink?: string;
}

export const NRS_DEFAULTS: Required<INrsHomePageContent> = {
  HRPolicieTitle: 'HUMAN CAPITAL MANAGEMENT GROUP',
  HRPolicieDescription: 'Your home for every HR policy, procedure and form',
  HRPolicieSource: 'Find what you need quickly. Search the Hub, browse by HR domain, or open the full A to Z of policies',
  welcomeLabel: 'WELCOME TO THE HR POLICY AND PROCEDURE DIGITAL HUB',
  welcomeTitle: 'Everything you need to know about working at the Service, in one place',
  welcomeDescription: 'From your first day to your next promotion, the Service has a clear policy for every stage of your career. The Hub brings all of it together, written in plain language and kept up to date. Take a few minutes to explore the policies that shape your working life, so you always know your rights, your responsibilities, and where to turn',
  welcomePrimaryBtnText: 'Browse the HR domains',
  welcomePrimaryBtnLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub#HRdomain',
  welcomeSecondaryBtnText: 'Open the A to Z',
  welcomeSecondaryBtnLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/HR-Policies-and-Procedures-A-to-Z.aspx',
  exploreTitle: 'Explore the Hub',
  exploreDescription: 'Seven ways into the Hub, whatever you came to do',
  journeyTitle: 'A policy for every stage of your journey',
  journeyDescription: 'Wherever you are in your career at the Service, there is guidance to help. Explore the stage that matters to you now',
  journeyNotice: 'Standards of conduct, fair treatment, leave and inclusion apply at every stage of your journey',
  domainTitle: 'Browse by HR domain',
  domainDescription: 'The thirteen HR domains organise the Hub. Open a domain to see every policy it holds',
  domainViewAllText: 'All domains',
  domainViewAllLink: '#',
  recentTitle: 'Recently updated policies',
  recentDescription: '',
  recentViewAllText: 'See all',
  recentViewAllLink: '#',
  azIconText: 'A–Z',
  azTitle: 'HR Policies A to Z',
  azDescription: 'Every NRS HR policy in one alphabetical list, each linking straight to its policy page',
  azBtnText: 'Open the A to Z',
  azBtnLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/HR-Policies-and-Procedures-A-to-Z.aspx',
  newsTitle: 'Latest news and announcements',
  newsSeeAllText: 'See all',
  newsSeeAllLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/NewsandAnnouncements.aspx',
  faqTitle: 'FAQs and Knowledge Base',
  faqDescription: 'Quick answers, definitions and guidance across HR.',
  faqLinkText: 'Go to FAQs',
  faqLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/FAQsandKnowledgeBase.aspx',
  askHrTitle: 'Ask HR',
  askHrDescription: 'Raise a query through the People Service Portal.',
  askHrLinkText: 'Ask HR',
  askHrLink: 'https://firsgovng.sharepoint.com/sites/HRDigitalHub/SitePages/AskHR.aspx',
};

export interface INrsHomePageProps extends INrsHomePageContent {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: any;
  // filePickerResult: any;
  // bannerImageUrl: string;
}
