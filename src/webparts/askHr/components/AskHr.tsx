import * as React from 'react';
import styles from './AskHr.module.scss';
import { IAskHrProps, IAskHrContent, ASKHR_DEFAULTS } from './IAskHrProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { sp } from '@pnp/sp';

require('../assets/style.css');

export interface IAskHrState {
  ReachOutDetails: any;
  WhatToExpectDetails: any;
}

export default class AskHr extends React.Component<IAskHrProps, IAskHrState> {

  constructor(props: IAskHrProps, state: IAskHrState) {

    super(props);

    this.state = {
      ReachOutDetails: "",
      WhatToExpectDetails: ""
    };

  }

  public render(): React.ReactElement<IAskHrProps> {
    const {
      description,
      isDarkTheme,
      environmentMessage,
      hasTeamsContext,
      userDisplayName
    } = this.props;

    // Returns the value set in the property pane, or the default text/link when empty
    const t = (key: keyof IAskHrContent): string => (this.props[key] as string) || ASKHR_DEFAULTS[key];

    // Banner image chosen in the property pane (empty = default image from style.css)
    const bannerUrl: string = (this.props as IAskHrProps & { bannerImageUrl?: string }).bannerImageUrl || '';

    return (

      <>
        <section className="nrsHrDomains">
          <div className="nrsHomePage">
            <div className="hr-red-shapes"></div>
            <div className="hr-hero-copy">
              <h1 className="hr-title">{t('heroTitle')}</h1>
            </div>
            <div
              className="hr-team-photo"
              role="img"
              aria-label="Human Capital Management Group team"
              style={bannerUrl ? { backgroundImage: `url("${bannerUrl}")` } : undefined}
            ></div>
          </div>
        </section>

        <section className="askHr">

          <div className="ask-hr-container">

            <div className="breadcrumb">
              <a href={t('breadcrumbHomeLink')}>{t('breadcrumbHomeText')}</a>
              <span>/</span>
              <span>{t('breadcrumbCurrentText')}</span>
            </div>

            <div className="page-header">
              <h1>{t('pageTitle')}</h1>
              <p>
                {t('pageDescription')}
              </p>
              <div className="header-line"></div>
            </div>

            <div className="ask-hr-banner">
              <div className="banner-icon">
                <span><img src={require('../assets/Ask.png')} /></span>
              </div>

              <div className="banner-content">
                <h2>{t('AskHRTitle')}</h2>
                <p>
                  {t('AskHRDescription')}
                </p>
              </div>

              <a href={t('ServicePortalLink')} className="portal-button">
                {t('portalBtnText')}
                <span><img src={require('../assets/Next.png')} /></span>
              </a>
            </div>

            <section className="contact-section">
              <h2>{t('contactTitle')}</h2>

              <div className="contact-grid">

                {
                  this.state.ReachOutDetails.length > 0 &&
                  this.state.ReachOutDetails.map((item: any, index: number) => {
                    return (
                      <div className="contact-card" key={index}>
                        <div className="card-icon">
                          <img src={item.Icon} alt={item.Title} />
                        </div>
                        <h3>{item.Title}</h3>
                        <p>{item.Description}</p>

                        {[item.Title, item.ContactType].some((v: string) => v.trim().toLowerCase() === 'email hr') ? (
                          <a href={`mailto:${item.ContactType}`}>
                            {item.ContactType}
                          </a>
                        ) : (
                          <span>{item.ContactType}</span>
                        )}
                      </div>
                    );
                  })
                }

              </div>
            </section>

          </div>

          <div className="hr-expect-container">

            <h2 className="expect-title">{t('expectTitle')}</h2>

            <div className="service-table-wrapper">
              <table className="service-table">
                <thead>
                  <tr>
                    <th>{t('tierColumnTitle')}</th>
                    <th>{t('coversColumnTitle')}</th>
                    <th>{t('responseColumnTitle')}</th>
                  </tr>
                </thead>
                {
                  this.state.WhatToExpectDetails.length > 0 &&
                  this.state.WhatToExpectDetails.map((item: any) => {
                    return (
                      <tbody>
                        <tr>
                          <td>{item.Servicetier}</td>
                          <td>{item.Whatitcovers}</td>
                          <td>
                            {item.Responsestandard}
                          </td>
                        </tr>
                      </tbody>
                    );
                  })
                }
              </table>
            </div>

            <div className="escalation-box">
              <h3>{t('EscalationHeading')}</h3>
              <p>
                {t('EscalationDescription')}
              </p>
            </div>

            <div className="faq-banner">

              <div className="faq-icon">
                {t('faqIconText')}
              </div>

              <div className="faq-content">
                <h3>{t('quickAnswer')}</h3>
                <p>{t('FAQsBaseQuestions')}</p>
              </div>

              <a href={t('BrowseFAQsLink')} target="_blank" rel="noopener noreferrer" data-interception="off" className="faq-button">
                {t('faqBtnText')}
              </a>

            </div>

          </div>

        </section>
      </>

    );
  }

  public async componentDidMount() {
    this.getReachOutDetails();
    this.getWhatToExpactDetails();
  }

  public async getReachOutDetails() {
    const waysout = await sp.web.lists.getByTitle("Other Ways to Ask HR").items.select(
      "ID", "Title", "Description", "ContactType", "Icon"
    ).expand("AttachmentFiles").get();

    const AllData = waysout.map((item: any) => ({
      ID: item.ID || "",
      Title: item.Title || "",
      Description: item.Description || "",
      ContactType: item.ContactType || "",
      Icon: item.AttachmentFiles.length > 0 ? item.AttachmentFiles[0].ServerRelativeUrl : item.Icon ? JSON.parse(item.Icon).serverRelativeUrl : require(`../assets/Ask.png`)
    }));

    this.setState({ ReachOutDetails: AllData });
  }

  public async getWhatToExpactDetails() {
    const response = await sp.web.lists.getByTitle("What to expect").items.select(
      "ID", "Servicetier", "Whatitcovers", "Responsestandard"
    ).get();

    const AllData = response.map((item: any) => ({
      ID: item.ID || "",
      Servicetier: item.Servicetier || "",
      Whatitcovers: item.Whatitcovers || "",
      Responsestandard: item.Responsestandard || ""
    }));

    this.setState({ WhatToExpectDetails: AllData });
  }

}