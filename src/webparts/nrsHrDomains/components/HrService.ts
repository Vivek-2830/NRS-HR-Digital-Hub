import { SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';

export interface IDomain {
  Id: number;
  Title: string;
  Overview?: string;
  DomainLink?: { Url: string; Description?: string };
}

export interface IPolicyDoc {
  Id: number;
  Title: string;
  FileLeafRef: string;
  FileRef: string;
  PolicyType: string;
  HRDomain?: { Id: number; Title: string };
  // Policies this file belongs to (set on Procedures and Resources, empty on Policies)
  ParentPolicy?: { Id: number; Title: string }[];
  // document control – change to your real internal column names
  PolicyOverview?: string;
  Reference?: string;
  PolicyVersion?: string;
  ApprovalDate?: string;
  EffectiveDate?: string;
  NextReview?: string;
  DocOwner?: string;
}

export class HrService {
  constructor(
    private http: SPHttpClient,
    private siteUrl: string,
    private hubList = 'HR Domain Hub',
    private library = 'HR Policies'
  ) {}

  private async get<T>(url: string): Promise<T> {
    const res = await this.http.get(url, SPHttpClient.configurations.v1);
    if (!res.ok) throw new Error(`${res.status} ${res.statusText}`);
    return (await res.json()).value as T;
  }

  public getDomains(): Promise<IDomain[]> {
    return this.get<IDomain[]>(
      `${this.siteUrl}/_api/web/lists/getbytitle('${this.hubList}')/items` +
      `?$select=Id,Title,Overview,DomainLink&$orderby=Title&$top=500`
    );
  }

  public getDocs(HRDomainId: number): Promise<IPolicyDoc[]> {
    return this.get<IPolicyDoc[]>(
      `${this.siteUrl}/_api/web/lists/getbytitle('${this.library}')/items` +
      `?$select=Id,Title,FileLeafRef,FileRef,PolicyType,HRDomain/Id,HRDomain/Title` +
      `&$expand=HRDomain&$filter=HRDomain/Id eq ${HRDomainId} and FSObjType eq 0` +
      `&$orderby=Title&$top=500`
    );
  }

  // Procedures and resources linked to one policy through the ParentPolicy column
  public async getRelatedDocs(policyId: number): Promise<IPolicyDoc[]> {
    const select =
      `$select=Id,Title,FileLeafRef,FileRef,PolicyType,PolicyVersion,` +
      `ParentPolicy/Id,ParentPolicy/Title&$expand=ParentPolicy`;
    const listUrl = `${this.siteUrl}/_api/web/lists/getbytitle('${this.library}')`;

    // 1) Simple REST filter on the lookup ID
    try {
      return await this.get<IPolicyDoc[]>(
        `${listUrl}/items?${select}` +
        `&$filter=ParentPolicy/Id eq ${policyId} and FSObjType eq 0&$top=500`
      );
    } catch (e) {
      try {
        // 2) Fallback: CAML query for multi-value lookups
        return await this.getRelatedDocsCaml(listUrl, select, policyId);
      } catch (e2) {
        // 3) Last resort: load the files and filter in the browser (no lookup filter on the server)
        const all = await this.get<IPolicyDoc[]>(
          `${listUrl}/items?${select}&$filter=FSObjType eq 0&$top=5000`
        );
        return all.filter(d => (d.ParentPolicy || []).some(p => p.Id === policyId));
      }
    }
  }

  private async getRelatedDocsCaml(listUrl: string, select: string, policyId: number): Promise<IPolicyDoc[]> {
    const viewXml =
      `<View><Query><Where><Includes>` +
      `<FieldRef Name='ParentPolicy' LookupId='TRUE'/><Value Type='LookupMulti'>${policyId}</Value>` +
      `</Includes></Where></Query><RowLimit>500</RowLimit></View>`;

    const options: ISPHttpClientOptions = {
      headers: {
        'Accept': 'application/json;odata.metadata=none',
        'Content-Type': 'application/json;odata.metadata=none'
      },
      body: JSON.stringify({ query: { ViewXml: viewXml } })
    };

    const res = await this.http.post(`${listUrl}/GetItems?${select}`, SPHttpClient.configurations.v1, options);
    if (!res.ok) {
      // Show SharePoint's real reason (wrong column name, bad query, etc.)
      let detail = '';
      try { detail = ((await res.json()) as any).error.message.value || ''; } catch (e) { /* ignore */ }
      throw new Error(`${res.status} ${res.statusText} ${detail}`);
    }
    return (await res.json()).value as IPolicyDoc[];
  }

  public async getPolicy(id: number): Promise<IPolicyDoc> {
    const url =
      `${this.siteUrl}/_api/web/lists/getbytitle('${this.library}')/items(${id})` +
      `?$select=Id,Title,FileLeafRef,FileRef,PolicyType,PolicyOverview,Reference,PolicyVersion,` +
      `ApprovalDate,EffectiveDate,NextReview,DocOwner,HRDomain/Id,HRDomain/Title` +
      `&$expand=HRDomain`;
    const res = await this.http.get(url, SPHttpClient.configurations.v1);
    if (!res.ok) throw new Error(`${res.status} ${res.statusText}`);
    return (await res.json()) as IPolicyDoc;
  }

  // Returns the "Domain Link" URL for one item in the HR Domain Hub list
  public async getDomainLink(domainId: number): Promise<string> {
    const url =
      `${this.siteUrl}/_api/web/lists/getbytitle('${this.hubList}')/items(${domainId})` +
      `?$select=Id,DomainLink`;
    const res = await this.http.get(url, SPHttpClient.configurations.v1);
    if (!res.ok) throw new Error(`${res.status} ${res.statusText}`);
    const item = (await res.json()) as IDomain;
    const v: any = item.DomainLink;
    return typeof v === 'string' ? v : (v && v.Url) || '';
  }
}