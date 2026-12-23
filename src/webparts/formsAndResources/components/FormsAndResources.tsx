import * as React from 'react';
import { sp } from '@pnp/sp/presets/all';
import { IFormsAndResourcesProps, IFormsAndResourcesContent, FR_DEFAULTS } from './IFormsAndResourcesProps';

require('../assets/style.css');

interface IResourceItem {
  id: number;
  name: string;        // value of the "Name" column (falls back to file name)
  fileName: string;    // actual file name incl. extension
  ext: string;         // PDF, DOCX, PNG ...
  url: string;         // open in browser
  downloadUrl: string; // force download
  domains: string[];   // HR Domain (lookup)
  types: string[];     // Type (choice) - policy files are left out
}

interface IFormsAndResourcesState {
  items: IResourceItem[];
  loading: boolean;
  error: string;
  domainFilter: string;
  typeFilter: string;
  search: string;
  isOwner: boolean;          // Site Owners group member (or site collection admin)
  groupKeys: string[];       // normalised names of the user's groups (used to match HR domains)
}

const ALL_DOMAINS = '__all_domains__';
const ALL_TYPES = '__all_types__';

// Any file with a type containing this text is hidden (Policy, Policies and Procedures, etc.)
const EXCLUDED_TYPE_KEYWORD: string = 'polic';

const isExcludedType = (type: string): boolean => normalize(type).indexOf(EXCLUDED_TYPE_KEYWORD) > -1;

// Group naming convention: a group maps to an HR domain when its name equals the domain title.
// If your groups look like "HR - Recruitment", set the prefix/suffix so they get stripped.
const GROUP_NAME_PREFIX: string = '';
const GROUP_NAME_SUFFIX: string = '';

const normalize = (v: string): string => (v || '').trim().toLowerCase().replace(/\s+/g, ' ');

const groupToDomainKey = (groupTitle: string): string => {
  let t = (groupTitle || '').trim();
  if (GROUP_NAME_PREFIX && t.toLowerCase().indexOf(GROUP_NAME_PREFIX.toLowerCase()) === 0) {
    t = t.substring(GROUP_NAME_PREFIX.length);
  }
  if (GROUP_NAME_SUFFIX && t.toLowerCase().slice(-GROUP_NAME_SUFFIX.length) === GROUP_NAME_SUFFIX.toLowerCase()) {
    t = t.substring(0, t.length - GROUP_NAME_SUFFIX.length);
  }
  return normalize(t);
};

export default class FormsAndResources extends React.Component<IFormsAndResourcesProps,IFormsAndResourcesState> {

  constructor(props: IFormsAndResourcesProps) {
    super(props);
    this.state = {
      items: [],
      loading: true,
      error: '',
      domainFilter: ALL_DOMAINS,
      typeFilter: ALL_TYPES,
      search: '',
      isOwner: false,
      groupKeys: []
    };
  }

  public componentDidMount(): void {
    this.loadItems();
  }

  public componentDidUpdate(prev: IFormsAndResourcesProps): void {
    if (
      prev.listTitle !== this.props.listTitle ||
      prev.hrDomainField !== this.props.hrDomainField ||
      prev.typeField !== this.props.typeField ||
      prev.nameField !== this.props.nameField
    ) {
      this.loadItems();
    }
  }

  // ---------- helpers ----------

  private toArray(value: any, prop?: string): string[] {
    if (value === null || value === undefined || value === '') { return []; }
    const arr = Object.prototype.toString.call(value) === '[object Array]' ? value : [value];
    const out: string[] = [];
    for (let i = 0; i < arr.length; i++) {
      const v = prop && arr[i] ? arr[i][prop] : arr[i];
      if (v) { out.push(String(v)); }
    }
    return out;
  }

  private getExt(fileName: string): string {
    const idx = fileName.lastIndexOf('.');
    return idx > -1 ? fileName.substring(idx + 1).toUpperCase() : '';
  }

  private unique(values: string[]): string[] {
    const seen: { [k: string]: boolean } = {};
    const out: string[] = [];
    for (let i = 0; i < values.length; i++) {
      if (!seen[values[i]]) { seen[values[i]] = true; out.push(values[i]); }
    }
    return out.sort((a, b) => a.localeCompare(b));
  }

  // Returns the item's types, trimmed and without duplicates
  private getVisibleTypes(types: string[]): string[] {
    const out: string[] = [];
    for (let i = 0; i < types.length; i++) {
      const t = types[i].trim();
      if (t && out.indexOf(t) === -1) {
        out.push(t);
      }
    }
    return out;
  }

  // True when the user may see an item with these domains
  private canSee(domains: string[], isOwner: boolean, groupKeys: string[]): boolean {
    if (isOwner) { return true; }
    for (let i = 0; i < domains.length; i++) {
      if (groupKeys.indexOf(normalize(domains[i])) > -1) { return true; }
    }
    return false;
  }

  // Site Owners (or site collection admin) => everything; otherwise limited to their domain groups
  private async loadAccess(): Promise<{ isOwner: boolean; groupKeys: string[] }> {
    const [groups, ownerGroup, me] = await Promise.all([
      sp.web.currentUser.groups.select('Id', 'Title')(),
      sp.web.associatedOwnerGroup.select('Id')(),
      sp.web.currentUser.select('IsSiteAdmin')()
    ]);

    const list: any[] = groups as any[];
    const ownerId = (ownerGroup as any).Id;
    const isOwner = !!(me as any).IsSiteAdmin || list.some((g) => g.Id === ownerId);

    return { isOwner: isOwner, groupKeys: list.map((g) => groupToDomainKey(g.Title)) };
  }

  // ---------- data ----------

  private async loadItems(): Promise<void> {
    const { listTitle, hrDomainField, typeField, nameField, siteUrl } = this.props;

    this.setState({ loading: true, error: '' });

    try {
      const access = await this.loadAccess();

      const select: string[] = ['Id', 'FileLeafRef', 'FileRef', 'FSObjType', typeField, hrDomainField + '/Id', hrDomainField + '/Title'];
      if (nameField && nameField !== 'FileLeafRef') { select.push(nameField); }

      // getAll() pages through the whole library, so every file type is returned
      const rows: any[] = await sp.web.lists
        .getByTitle(listTitle)
        .items
        .select(...select)
        .expand(hrDomainField)
        .getAll(5000);

      const items: IResourceItem[] = [];

      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        if (r.FSObjType === 1) { continue; } // skip folders

        // skip files with no type, or with any policy type (even if they have other types too)
        const visibleTypes = this.getVisibleTypes(this.toArray(r[typeField]));
        if (visibleTypes.length === 0 || visibleTypes.some(isExcludedType)) { continue; }

        // non-owners only see items in the domains their groups map to
        const itemDomains = this.toArray(r[hrDomainField], 'Title');
        if (!this.canSee(itemDomains, access.isOwner, access.groupKeys)) { continue; }

        const fileName: string = r.FileLeafRef || '';
        const ext = this.getExt(fileName);
        const nameValue: string = nameField && nameField !== 'FileLeafRef' ? r[nameField] : '';
        const baseName = ext ? fileName.substring(0, fileName.length - ext.length - 1) : fileName;

        items.push({
          id: r.Id,
          name: nameValue || baseName,
          fileName: fileName,
          ext: ext,
          url: r.FileRef,
          downloadUrl: siteUrl + '/_layouts/15/download.aspx?SourceUrl=' + encodeURIComponent(r.FileRef),
          domains: itemDomains,
          types: visibleTypes
        });
      }

      items.sort((a, b) => a.name.localeCompare(b.name));
      this.setState({ items: items, loading: false, isOwner: access.isOwner, groupKeys: access.groupKeys });
    } catch (e) {
      const msg = e && (e as any).message ? (e as any).message : String(e);
      this.setState({
        loading: false,
        error: 'Unable to load "' + listTitle + '". Check the library name and column internal names in the web part settings. (' + msg + ')'
      });
    }
  }

  // ---------- render ----------

  private getFilteredItems(): IResourceItem[] {
    const { items, domainFilter, typeFilter, search } = this.state;
    const q = search.trim().toLowerCase();

    return items.filter((item) => {
      if (domainFilter !== ALL_DOMAINS && item.domains.indexOf(domainFilter) === -1) { return false; }
      if (typeFilter !== ALL_TYPES && item.types.indexOf(typeFilter) === -1) { return false; }
      if (q) {
        const haystack = (item.name + ' ' + item.fileName + ' ' + item.domains.join(' ') + ' ' + item.types.join(' ')).toLowerCase();
        if (haystack.indexOf(q) === -1) { return false; }
      }
      return true;
    });
  }

  public render(): React.ReactElement<IFormsAndResourcesProps> {

    const { items, loading, error, domainFilter, typeFilter, search, isOwner, groupKeys } = this.state;

    // Returns the value set in the property pane, or the default text/link when empty
    const t = (key: keyof IFormsAndResourcesContent): string => (this.props[key] as string) || FR_DEFAULTS[key];

    // dropdown only offers domains the user can see
    const domainOptions: string[] = [];
    items.forEach((i) => {
      i.domains.forEach((d) => {
        if (isOwner || groupKeys.indexOf(normalize(d)) > -1) { domainOptions.push(d); }
      });
    });
    const domains = this.unique(domainOptions);

    // Type dropdown: only the types used by the loaded files
    const typeOptions: string[] = [];
    items.forEach((i) => { i.types.forEach((type) => typeOptions.push(type)); });
    const types = this.unique(typeOptions);
    const filtered = this.getFilteredItems();

    // Banner image chosen in the property pane (empty = default image from style.css)
    const bannerUrl: string = (this.props as IFormsAndResourcesProps & { bannerImageUrl?: string }).bannerImageUrl || '';

    return (
      <div id="formsandresources">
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
          <section className="formsAndResources">
            <div className="breadcrumb">
              <a href={t('breadcrumbHomeLink') || this.props.siteUrl}>{t('breadcrumbHomeText')}</a>
              <span>/</span>
              <span>{t('breadcrumbCurrentText')}</span>
            </div>

            <div className="page-header">
              <h1>{t('pageTitle')}</h1>
              <p>
                {t('pageDescription')}
              </p>
              <div className="red-line"></div>
            </div>

            <div className="resource-container">

              <div className="toolbar">

                <div className="filters">
                  <select
                    value={domainFilter}
                    onChange={(e) => this.setState({ domainFilter: e.target.value })}
                  >
                    <option value={ALL_DOMAINS}>{t('allDomainsText')}</option>
                    {domains.map((d) => <option key={d} value={d}>{d}</option>)}
                  </select>

                  <select
                    className="type-filter"
                    value={typeFilter}
                    onChange={(e) => this.setState({ typeFilter: e.target.value })}
                  >
                    <option value={ALL_TYPES}>{t('allTypesText')}</option>
                    {types.map((type) => <option key={type} value={type}>{type}</option>)}
                  </select>
                </div>

                <div className="search-box">
                  <span className="search-icon">⌕</span>
                  <input
                    type="text"
                    placeholder={t('searchPlaceholder')}
                    value={search}
                    onChange={(e) => this.setState({ search: e.target.value })}
                  />
                </div>

              </div>

              <div className="table-responsive">
                <table>
                  <thead>
                    <tr>
                      <th>{t('resourceColumnTitle')}</th>
                      <th>{t('domainColumnTitle')}</th>
                      <th>{t('typeColumnTitle')}</th>
                    </tr>
                  </thead>

                  <tbody>
                    {loading && (
                      <tr><td colSpan={3} className="table-message">{t('loadingText')}</td></tr>
                    )}

                    {!loading && error && (
                      <tr><td colSpan={3} className="table-message table-error">{error}</td></tr>
                    )}

                    {!loading && !error && filtered.length === 0 && (
                      <tr><td colSpan={3} className="table-message">
                        {!isOwner && groupKeys.length === 0
                          ? t('noAccessText')
                          : t('noResultsText')}
                      </td></tr>
                    )}

                    {!loading && !error && filtered.map((item) => (
                      <tr key={item.id}>
                        <td>
                          <a href={item.url} target="_blank" rel="noopener noreferrer" data-interception="off">
                            {item.name}
                          </a>
                          {item.ext && <span className="file-ext">{item.ext}</span>}
                        </td>
                        <td>{item.domains.join(', ')}</td>
                        <td>
                          <a href={item.downloadUrl} data-interception="off">
                            {item.types.length > 0 ? item.types.join(', ') : 'Download'} <span className="download">↓</span>
                          </a>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

            </div>

            <p className='view'>{t('viewNote')}</p>

            <div className="hr-container">

              <a style={{textDecoration:'none'}} href={t('faqCardLink')} className="hr-card">
                <div className="hr-icon">
                  <svg viewBox="0 0 24 24">
                    <circle cx="12" cy="12" r="9"></circle>
                    <path d="M9.5 9a2.5 2.5 0 0 1 5 0c0 2-2.5 2-2.5 4"></path>
                    <circle cx="12" cy="16.5" r=".5" fill="currentColor"></circle>
                  </svg>
                </div>

                <div className="hr-content">
                  <h3>{t('faqCardTitle')}</h3>
                  <p>{t('faqCardDescription')}</p>
                  <a href={t('faqCardLink')}>
                    {t('faqCardLinkText')} <span>›</span>
                  </a>
                </div>
              </a>

              <a style={{textDecoration:'none'}} href={t('askHrCardLink')} className="hr-card">
                <div className="hr-icon">
                  <svg viewBox="0 0 24 24">
                    <path d="M5 4.5h14v12H9l-4 3v-15z"></path>
                    <path d="M9 9h6M9 12h4"></path>
                  </svg>
                </div>

                <div className="hr-content">
                  <h3>{t('askHrCardTitle')}</h3>
                  <p>{t('askHrCardDescription')}</p>
                  <a href={t('askHrCardLink')}>
                    {t('askHrCardLinkText')} <span>›</span>
                  </a>
                </div>
              </a>

            </div>

          </section>
        </div>

      </div>

    );
  }
}