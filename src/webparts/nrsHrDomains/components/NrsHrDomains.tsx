import * as React from 'react';
import { HrService, IDomain, IPolicyDoc } from './HrService';
import { INrsHrDomainsProps, INrsHrDomainsContent, HR_DEFAULTS } from './INrsHrDomainsProps';

require('../assets/style.css');

const TYPES = {
  policies: 'Policies',
  procedures: 'Procedures',
  forms: 'Forms',
  guides: 'Guides and checklists',
  resources: 'Resources' // must match the PolicyType choice value in the library
};

const BADGE: { [k: string]: string } = {
  [TYPES.procedures]: 'Procedure',
  [TYPES.forms]: 'Form',
  [TYPES.guides]: 'Guide',
  [TYPES.resources]: 'Resource'
};

const stripExt = (n: string): string => n.replace(/\.[^/.]+$/, '');
const downloadUrl = (site: string, fileRef: string): string =>
  `${site}/_layouts/15/download.aspx?SourceUrl=${encodeURIComponent(fileRef)}`;

const DocIcon = (): JSX.Element => (
  <img src={require('../assets/fileicon.png')} />
);

const DownloadIcon = (): JSX.Element => (
  <svg viewBox="0 0 24 24" fill="none">
    <path d="M12 3V15M7 10L12 15L17 10" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" />
    <path d="M5 19H19" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
  </svg>
);

const ResourceSection: React.FC<{ title: string; docs: IPolicyDoc[]; siteUrl: string }> = ({ title, docs, siteUrl }) => {
  if (!docs.length) return null;
  return (
    <section className="resource-section">
      <h2 className="section-title"><DocIcon />{title}</h2>
      <div className="resource-list">
        {docs.map(d => {
          const name = d.Title || stripExt(d.FileLeafRef);
          return (
            <div className="resource-item" key={d.Id}>
              <a href={d.FileRef} className="resource-name" target="_blank" rel="noreferrer" data-interception="off">
                <DocIcon />
                {name}
              </a>
              <div className="resource-actions">
                <span className="badge">{BADGE[d.PolicyType] || d.PolicyType}</span>
                <a href={downloadUrl(siteUrl, d.FileRef)} className="download-btn" aria-label={`Download ${name}`}>
                  <DownloadIcon />
                </a>
              </div>
            </div>
          );
        })}
      </div>
    </section>
  );
};

const NrsHrDomains: React.FC<INrsHrDomainsProps> = (props) => {
  const { service, categoryId, siteUrl } = props;
  // Returns the value set in the property pane, or the default text/link when empty
  const t = (key: keyof INrsHrDomainsContent): string => (props[key] as string) || HR_DEFAULTS[key];
  const policyPage = `${siteUrl}/SitePages/Policy.aspx`; // your subpage URL
  const [domains, setDomains] = React.useState<IDomain[]>([]);
  const [docs, setDocs] = React.useState<IPolicyDoc[]>([]);
  const [loading, setLoading] = React.useState(false);
  const [error, setError] = React.useState('');

  React.useEffect(() => {
    service.getDomains().then(setDomains).catch(e => setError(e.message));
  }, [service]);

  React.useEffect(() => {
    if (!categoryId) { setDocs([]); return; }

    let cancelled = false;
    setLoading(true);
    setError('');

    service.getDocs(categoryId)
      .then(result => {
        if (!cancelled) {
          setDocs(result);
          setLoading(false);
        }
      })
      .catch(e => {
        if (!cancelled) {
          setError(e.message);
          setLoading(false);
        }
      });

    return () => { cancelled = true; };
  }, [service, categoryId]);

  if (!categoryId) return <div>Select a category in the web part property pane.</div>;
  if (error) return <div role="alert">Error: {error}</div>;

  const current = domains.filter(d => d.Id === categoryId)[0];
  const by = (t: string): IPolicyDoc[] => docs.filter(d => d.PolicyType === t);
  const policies = by(TYPES.policies);
  const related = domains.filter(d => d.Id !== categoryId).slice(0, 3);
  const title = current ? current.Title : '';
  // Replaces the {domain}, {count} and {policyWord} tokens used in the editable texts
  const fill = (text: string): string => text
    .replace(/\{domain\}/g, title)
    .replace(/\{count\}/g, String(policies.length))
    .replace(/\{policyWord\}/g, policies.length === 1 ? 'policy' : 'policies');

  // Banner image chosen in the property pane (empty = default image from style.css)
  const bannerUrl: string = (props as INrsHrDomainsProps & { bannerImageUrl?: string }).bannerImageUrl || '';

  return (
    <div id='domainpage' style={{ position: 'relative' }}>
      {/* Hero */}
      <section className="nrsHrDomains">
        <div className="nrsHomePage">
          <div className="hr-red-shapes"></div>
          <div className="hr-hero-copy">
            <h1 className="hr-domain-title">{t('heroTitle')}</h1>
          </div>
          <div
            className="hr-team-photo"
            role="img"
            aria-label="Human Capital Management Group team"
            style={bannerUrl ? { backgroundImage: `url("${bannerUrl}")` } : undefined}
          ></div>
        </div>
      </section>

      {/* Overview + Policies */}
      <main className="container">
        <nav className="breadcrumb" aria-label="Breadcrumb">
          <a href={t('breadcrumbHomeLink') || siteUrl}>{t('breadcrumbHomeText')}</a>
          <span className="separator">/</span>
          <a href={t('breadcrumbDomainsLink')}>{t('breadcrumbDomainsText')}</a>
          <span className="separator">/</span>
          <a href="#">{title}</a>
        </nav>

        <header>
          <h1 className="page-title">{title}</h1>
          <div className="title-underline"></div>
        </header>

        <section className="overview-section">
          <h2 className="section-heading">
            <svg className="section-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8">
              <circle cx="12" cy="12" r="9"></circle>
              <path d="M9.6 9a2.5 2.5 0 0 1 4.8 1c0 1.7-2.4 2-2.4 3.5"></path>
              <circle cx="12" cy="17" r=".6" fill="currentColor"></circle>
            </svg>
            <span>{t('overviewTitle')}</span>
          </h2>
          <div className="overview-box">
            {current && current.Overview && (
              <div dangerouslySetInnerHTML={{ __html: current.Overview }} />
            )}
            <p>{fill(t('overviewText'))}</p>
          </div>
        </section>

        {loading && <p>Loading…</p>}

        {policies.length > 0 && (
          <section className="policies-section">
            <h2 className="section-heading">
              <img src={require('../assets/fileicon.png')} />
              <span>{t('policiesTitle')}</span>
            </h2>
            <div className="policies-grid">
              {policies.map(p => (
                <a
                  key={p.Id}
                  href={`${policyPage}?policyId=${p.Id}`}
                  className="homepolicy-card"
                  data-interception="off"
                >
                  <div className="document-icon">
                    <svg viewBox="0 0 24 24">
                      <path d="M6 3h8l4 4v14H6z"></path>
                      <path d="M14 3v5h4"></path>
                      <path d="M9 12h6"></path>
                      <path d="M9 16h6"></path>
                    </svg>
                  </div>
                  <div className="policy-content">
                    <h3 className="policy-title">{p.Title || stripExt(p.FileLeafRef)}</h3>
                  </div>
                </a>
              ))}
            </div>
          </section>
        )}
      </main>

      {/* Procedures / Forms / Guides / Resources */}
      <div className="resources-container">
        <ResourceSection title={t('proceduresTitle')} docs={by(TYPES.procedures)} siteUrl={siteUrl} />
        <ResourceSection title={t('formsTitle')} docs={by(TYPES.forms)} siteUrl={siteUrl} />
        <ResourceSection title={t('guidesTitle')} docs={by(TYPES.guides)} siteUrl={siteUrl} />
        <ResourceSection title={t('resourcesTitle')} docs={by(TYPES.resources)} siteUrl={siteUrl} />
      </div>

      {/* FAQ, related, Ask HR */}
      <main className="Faqcontainer">
        <section className="faq-section">
          <h2 className="section-title">
            <i className="fa-regular fa-circle-question red-icon"></i>
            {t('faqTitle')}
          </h2>
          <div className="faq-box">
            <div className="faq-item">
              <h3>{fill(t('faq1Question'))}</h3>
              <p>{fill(t('faq1Answer'))}</p>
            </div>
            <div className="faq-item">
              <h3>{fill(t('faq2Question'))}</h3>
              <p>{fill(t('faq2Answer'))}</p>
            </div>
            <a href={t('faqSeeAllLink')} className="red-link">
              {t('faqSeeAllText')}
              <i className="fa-solid fa-caret-right"></i>
            </a>
          </div>
        </section>

        {/* <section className="related-section">
          <h2 className="section-title">
            <i className="fa-solid fa-arrow-right-arrow-left red-icon"></i>
            Related HR processes
          </h2>
          <div className="process-grid">
            {related.map(r => {
              const domainUrl = r.DomainLink && r.DomainLink.Url ? r.DomainLink.Url : '';
              return (
                <a style={{ textDecoration: 'none', color: 'inherit' }} href={domainUrl} className="process-card" key={r.Id}>
                  <div className="icon-box">
                    <img src={require('../assets/related.png')} />
                  </div>
                  <div className="card-content">
                    <h3>{r.Title}</h3>
                    <span className="red-link" style={domainUrl ? undefined : { opacity: 0.5 }}>
                      Open domain <i className="fa-solid fa-caret-right"></i>
                    </span>
                  </div>
                </a>
              );
            })}
          </div>
        </section> */}

        <section className="ask-hr-banner">
          <div className="banner-left">
            <div className="banner-icon"><img src={require('../assets/msg.png')} /></div>
            <div className="banner-content">
              <h2>{fill(t('askBannerTitle'))}</h2>
              <p>{fill(t('askBannerDescription'))}</p>
            </div>
          </div>
          <a href={t('ServicePortalLink')} className="portal-button">
            {t('askBannerBtnText')}
            <i className="fa-solid fa-arrow-up-right-from-square"></i>
          </a>
        </section>

        <section className="bottom-grid">
          <a style={{ textDecoration: 'none', color: 'inherit' }} href={t('faqCardLink')} className="bottom-card">
            <div className="icon-box">
              <svg className="section-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8">
                <circle cx="12" cy="12" r="9"></circle>
                <path d="M9.6 9a2.5 2.5 0 0 1 4.8 1c0 1.7-2.4 2-2.4 3.5"></path>
                <circle cx="12" cy="17" r=".6" fill="currentColor"></circle>
              </svg>
            </div>
            <div className="bottom-content">
              <h3>{fill(t('faqCardTitle'))}</h3>
              <p>{fill(t('faqCardDescription'))}</p>
              <span className="bottom-link">{t('faqCardLinkText')} <i className="fa-solid fa-caret-right"></i></span>
            </div>
          </a>
          <a style={{ textDecoration: 'none', color: 'inherit' }} href={t('askHrCardLink')} className="bottom-card">
            <div className="icon-box">
              <svg className="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.6">
                <path d="M5 5h14v12H8l-3 3z"></path>
                <path d="M9 9h6M9 12h4"></path>
              </svg>
            </div>
            <div className="bottom-content">
              <h3>{fill(t('askHrCardTitle'))}</h3>
              <p>{fill(t('askHrCardDescription'))}</p>
              <span className="bottom-link">{t('askHrCardLinkText')} <i className="fa-solid fa-caret-right"></i></span>
            </div>
          </a>
        </section>
      </main>
    </div>
  );
};

export default NrsHrDomains;