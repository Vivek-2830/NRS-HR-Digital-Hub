import * as React from 'react';
import styles from './FaQsAndKnowledge.module.scss';
import { IFaQsAndKnowledgeProps, IFaQsAndKnowledgeContent, FAQ_DEFAULTS } from './IFaQsAndKnowledgeProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { sp } from "@pnp/sp/presets/all";

require('../assets/style.css');

export interface IFaQsAndKnowledgeState {
  FAQsDetailsData: any;
  DefinitionsData: any;
  KnowledgearticleData: any;
  KnowledgeFAQsData: any;
}

export default class FaQsAndKnowledge extends React.Component<IFaQsAndKnowledgeProps, IFaQsAndKnowledgeState> {

  constructor(props: IFaQsAndKnowledgeProps, state: IFaQsAndKnowledgeState) {

    super(props);

    this.state = {
      FAQsDetailsData: "",
      DefinitionsData: "",
      KnowledgearticleData: "",
      KnowledgeFAQsData: ""
    };
  }

  private getGroupedFAQs() {

    const groupedFAQs: { [key: string]: any[] } = {};

    const faqData = Array.isArray(this.state.FAQsDetailsData)
      ? this.state.FAQsDetailsData
      : [];

    faqData.forEach((item: any) => {

      const faqType = item.FAQType || "Other";

      if (!groupedFAQs[faqType]) {
        groupedFAQs[faqType] = [];
      }

      groupedFAQs[faqType].push(item);

    });

    return groupedFAQs;
  }

  private getKnowledgeFAQs() {

    const groupedKnowledgeFAQs: { [key: string]: any[] } = {};

    const faqData = Array.isArray(this.state.KnowledgeFAQsData)
      ? this.state.KnowledgeFAQsData
      : [];

    faqData.forEach((item: any) => {

      const faqType = item.FAQType || "Other";

      if (!groupedKnowledgeFAQs[faqType]) {
        groupedKnowledgeFAQs[faqType] = [];
      }

      groupedKnowledgeFAQs[faqType].push(item);

    });

    return groupedKnowledgeFAQs;
  }

  public render(): React.ReactElement<IFaQsAndKnowledgeProps> {

    const { HelpTitle, HelpDescription, HRPortalLink } = this.props;

    // Returns the value set in the property pane, or the default text/link when empty
    const t = (key: keyof IFaQsAndKnowledgeContent): string => (this.props[key] as string) || FAQ_DEFAULTS[key];

    const groupedFAQs = this.getGroupedFAQs();
    const groupedKnowledgeFAQs = this.getKnowledgeFAQs();

    // Banner image chosen in the property pane (empty = default image from style.css)
    const bannerUrl: string = (this.props as IFaQsAndKnowledgeProps & { bannerImageUrl?: string }).bannerImageUrl || '';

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

        <div className="container">
          <section className="faQsAndKnowledge">

            <div className="faq-container">

              <div className="breadcrumb">
                <a href={t('breadcrumbHomeLink')}>{t('breadcrumbHomeText')}</a>
                <span>/</span>
                <div>{t('breadcrumbCurrentText')}</div>
              </div>

              <div className="faq-heading">
                <h1>{t('faqsTitle')}</h1>

                <p>
                  {t('faqsDescription')}
                </p>

                <div className="heading-line"></div>
              </div>

              <div className="faq-list">

                {Object.keys(groupedFAQs).map((faqType, index) => (

                  <details className="faq-item" key={faqType}>

                    <summary>

                      <div className="faq-title">

                        <svg
                          className="faq-icon"
                          viewBox="0 0 24 24"
                          fill="none"
                          stroke="currentColor"
                          strokeWidth="1.8"
                        >
                          <path d="M6 2h9l5 5v15H6z" />
                          <path d="M14 2v6h6M9 13h8M9 17h8" />
                        </svg>

                        {faqType}

                      </div>

                      <span className="faq-arrow">›</span>

                    </summary>

                    {/* Questions and Answers display together */}
                    <div className="faq-content">

                      {groupedFAQs[faqType].map((faq: any) => (

                        <div className="faq-question-answer" key={faq.ID}>

                          <h4 className="faq-question">
                            {faq.Question}
                          </h4>

                          <p className="faq-answer">
                            {faq.Answer}
                          </p>

                        </div>

                      ))}

                    </div>

                  </details>

                ))}

              </div>

              <div className="faq-Knowledgeheading">
                <h1>{t('knowledgeFaqsTitle')}</h1>

                <div className="Knowheading-line"></div>
              </div>

              <div className="faq-list">

                {Object.keys(groupedKnowledgeFAQs).map((faqType, index) => (

                  <details className="faq-item" key={faqType}>

                    <summary>

                      <div className="faq-title">

                        <svg
                          className="faq-icon"
                          viewBox="0 0 24 24"
                          fill="none"
                          stroke="currentColor"
                          strokeWidth="1.8"
                        >
                          <path d="M6 2h9l5 5v15H6z" />
                          <path d="M14 2v6h6M9 13h8M9 17h8" />
                        </svg>

                        {faqType}

                      </div>

                      <span className="faq-arrow">›</span>

                    </summary>

                    {/* Questions and Answers display together */}
                    <div className="faq-content">

                      {groupedKnowledgeFAQs[faqType].map((faq: any) => (

                        <div className="faq-question-answer" key={faq.ID}>

                          <h4 className="faq-question">
                            {faq.Question}
                          </h4>

                          <p className="faq-answer">
                            {faq.Answer}
                          </p>

                        </div>

                      ))}

                    </div>

                  </details>

                ))}

              </div>

            </div>

          </section>

          <div className="glossary-container">

            <div className="glossary-heading">
              <span className="question-icon">?</span>
              <h2>{t('glossaryTitle')}</h2>
            </div>

            <div className="glossary-card">

              {
                this.state.DefinitionsData && this.state.DefinitionsData.map((item : any) => (
                  <div className="glossary-item" key={item.ID}>
                    <h3>{item.Title}</h3>
                    <p>{item.Description}</p>
                  </div>
                ))
              }

            </div>
          </div>

          <div className="knowledge-container">

            <div className="knowledge-heading">
              <svg className="heading-icon" viewBox="0 0 24 24">
                <path d="M6 2.5h8l4 4v15H6z"></path>
                <path d="M14 2.5v4h4M9 11h6M9 15h6"></path>
              </svg>
              <h2>{t('knowledgeArticlesTitle')}</h2>
            </div>

            <div className="knowledge-card">

              {
                this.state.KnowledgearticleData.length > 0 &&
                  this.state.KnowledgearticleData.map((item : any) => {
                    return (
                      <a href={item.ArticleLink.Url} target="_blank" rel="noopener noreferrer" data-interception="off" style={{ textDecoration: "none", color: "inherit", cursor: "pointer" }}>
                        <div className="knowledge-item">
                          <svg className="article-icon" viewBox="0 0 24 24">
                            <path d="M6 2.5h8l4 4v15H6z"></path>
                            <path d="M14 2.5v4h4M9 11h6M9 15h6"></path>
                          </svg>

                          <div className="article-content">
                            <h3>{item.Title}</h3>
                            <p>{item.ArticleDescription}</p>
                          </div>
                        </div>
                      </a>
                    );
                  })
              }

              {/* <div className="knowledge-item">
                <svg className="article-icon" viewBox="0 0 24 24">
                  <path d="M6 2.5h8l4 4v15H6z"></path>
                  <path d="M14 2.5v4h4M9 11h6M9 15h6"></path>
                </svg>

                <div className="article-content">
                  <h3>How to read an NRS HR policy</h3>
                  <p>A short guide to the structure of every policy and where to find what you need.</p>
                </div>
              </div>

              <div className="knowledge-item">
                <svg className="article-icon" viewBox="0 0 24 24">
                  <path d="M6 2.5h8l4 4v15H6z"></path>
                  <path d="M14 2.5v4h4M9 11h6M9 15h6"></path>
                </svg>

                <div className="article-content">
                  <h3>Understanding your leave entitlement</h3>
                  <p>What counts towards your annual leave and how carry over works.</p>
                </div>
              </div>

              <div className="knowledge-item">
                <svg className="article-icon" viewBox="0 0 24 24">
                  <path d="M6 2.5h8l4 4v15H6z"></path>
                  <path d="M14 2.5v4h4M9 11h6M9 15h6"></path>
                </svg>

                <div className="article-content">
                  <h3>Preparing for your performance appraisal</h3>
                  <p>Practical steps to get the most from the appraisal conversation.</p>
                </div>
              </div> */}

            </div>

            <div className="help-card">

              <div className="help-icon">
                ?
              </div>

              <div className="help-content">
                <h3>{t('HelpTitle')}</h3>
                <p>{t('HelpDescription')}</p>
              </div>

              <a href={t('HRPortalLink')} target="_blank" rel="noopener noreferrer" data-interception="off" className="ask-hr-btn">{t('helpButtonText')}</a>

            </div>

          </div>

        </div>
      </>

    );
  }

  public async componentDidMount() {
    this.getFAQsRepository();
    this.getDefinitionsData();
    this.getKnowledgeData();
    this.getKnowledgeFAQ();
  }

  public async getFAQsRepository() {
    try {
      const response = await sp.web.lists
        .getByTitle("FAQs")
        .items
        .select("ID", "Question", "Answer", "FAQType")
        .get();

      const AllData = response.map((item: any) => ({
        ID: item.ID || "",
        Question: item.Question || "",
        Answer: item.Answer || "",
        FAQType: item.FAQType || ""
      }));

      this.setState({
        FAQsDetailsData: AllData
      });

      console.log("FAQs Data:", AllData);

    } catch (error) {
      console.log("Error fetching FAQs:", error);
    }
  }

  public async getKnowledgeFAQ() {
    try {
      const response = await sp.web.lists
        .getByTitle("Knowledge FAQs")
        .items
        .select("ID", "Question", "Answer", "FAQType")
        .get();

      const AllData = response.map((item: any) => ({
        ID: item.ID || "",
        Question: item.Question || "",
        Answer: item.Answer || "",
        FAQType: item.FAQType || ""
      }));

      this.setState({
        KnowledgeFAQsData: AllData
      });

      console.log("KnowledgeFAQs Data:", AllData);

    } catch (error) {
      console.log("Error fetching KnowledgeFAQs:", error);
    }
  }

  public async getDefinitionsData() {
    const glossary = await sp.web.lists.getByTitle("Definitions and glossary").items.select(
      "ID","Title", "Description"
    ).get();

    const AllData = glossary.map((item: any) => ({
      ID: item.ID || "",
      Title: item.Title || "",
      Description: item.Description || ""
    }));

    this.setState({
      DefinitionsData: AllData
    });

    console.log("Definitions Data:", AllData);
  }

  public async getKnowledgeData() {
    const knowledge = await sp.web.lists.getByTitle("Knowledge articles").items.select(
      "ID","Title", "ArticleDescription", "ArticleLink"
    ).get();

    const AllData = knowledge.map((item: any) => ({
      ID: item.ID || "",
      Title: item.Title || "",
      ArticleDescription: item.ArticleDescription || "",
      ArticleLink: item.ArticleLink || ""
    }));

    this.setState({
      KnowledgearticleData: AllData
    });

    console.log("Knowledge Data:", AllData);
  }

}