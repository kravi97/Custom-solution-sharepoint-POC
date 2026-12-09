interface ISpPageContextInfo {
  siteId?: string;
  webId?: string;
  webAbsoluteUrl?: string;
}

interface ITermLabel {
  name?: string;
  isDefault?: boolean;
}

interface ITermProperty {
  key: string;
  value: string;
}

interface ITerm {
  id: string;
  labels?: ITermLabel[];
  properties?: ITermProperty[];
  parent?: { id?: string };
  name?: string;
  displayName?: string;
}

interface IODataCollection<T> {
  value?: T[];
  '@odata.nextLink'?: string;
}

const JSON_HEADERS = { accept: 'application/json;odata.metadata=none' };

export function siteTermBaseUrl(): string {
  const pc = ((window as unknown as { _spPageContextInfo?: ISpPageContextInfo })._spPageContextInfo ??
    {}) as ISpPageContextInfo;
  const host = location.hostname;
  const siteId = String(pc.siteId || '').replace(/[{}]/g, '');
  const webId = String(pc.webId || '').replace(/[{}]/g, '');
  const base = (pc.webAbsoluteUrl || location.origin).replace(/\/$/, '');
  return `${base}/_api/v2.1/sites/${host},${siteId},${webId}/termStore`;
}

export async function fetchAllTermsInSet(setId: string): Promise<ITerm[]> {
  let url = `${siteTermBaseUrl()}/sets/${setId}/terms?$select=id,labels,properties,parent`;
  const all: ITerm[] = [];

  while (url) {
    const r = await fetch(url, { headers: JSON_HEADERS });
    if (!r.ok) throw new Error(`[SiteTermStore-REST] terms failed ${r.status}`);
    const j = (await r.json()) as IODataCollection<ITerm>;
    all.push(...(j.value ?? []));
    url = j['@odata.nextLink'] ?? '';
  }
  return all;
}
