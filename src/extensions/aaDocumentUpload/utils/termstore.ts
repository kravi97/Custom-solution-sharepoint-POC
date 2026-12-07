import type { MmdOption } from './type';

interface ISpPageContextInfo {
  siteId?: string;
  webId?: string;
  webAbsoluteUrl?: string;
}

interface ILocalizedName {
  name?: string;
  default?: boolean;
}

interface ITermLabel {
  name?: string;
  isDefault?: boolean;
}

interface ITermProperty {
  key: string;
  value: string;
}

interface ITermNamed {
  displayName?: string;
  localizedNames?: ILocalizedName[];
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

export function pickDisplayName(obj: ITermNamed | undefined): string {
  const ln = obj?.localizedNames;
  const lnName =
    Array.isArray(ln) && ln.length
      ? ln.find((x) => x?.name)?.name ?? ln.find((x) => x?.default === true)?.name ?? ln[0]?.name
      : undefined;

  return String(obj?.displayName ?? lnName ?? '').trim();
}

export async function fetchSiteGroups(): Promise<Array<{ id: string; name: string }>> {
  const url = `${siteTermBaseUrl()}/groups?$select=id,displayName`;
  const r = await fetch(url, { headers: JSON_HEADERS });
  if (!r.ok) throw new Error(`[SiteTermStore-REST] groups failed ${r.status}`);
  const j = (await r.json()) as IODataCollection<ITermNamed & { id: string }>;
  return (j.value ?? []).map((g) => ({ id: g.id, name: pickDisplayName(g) }));
}

export async function fetchSetsInGroup(groupId: string): Promise<Array<{ id: string; name: string }>> {
  const url = `${siteTermBaseUrl()}/groups/${groupId}/sets?$select=id,displayName,localizedNames`;
  const r = await fetch(url, { headers: JSON_HEADERS });
  if (!r.ok) throw new Error(`[SiteTermStore-REST] sets failed ${r.status}`);
  const j = (await r.json()) as IODataCollection<ITermNamed & { id: string }>;
  return (j.value ?? []).map((s) => ({ id: s.id, name: pickDisplayName(s) }));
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

export async function getSiteLevelTermOptions(
  siteGroupDisplayName: string,
  termSetDisplayName: string
): Promise<MmdOption[]> {
  const groups = await fetchSiteGroups();
  const group = groups.find((g) => g.name.toLowerCase() === siteGroupDisplayName.toLowerCase());
  if (!group) {
    return [];
  }

  const sets = await fetchSetsInGroup(group.id);
  const set = sets.find((s) => s.name && s.name.toLowerCase() === termSetDisplayName.toLowerCase());
  if (!set) {
    return [];
  }

  const terms = await fetchAllTermsInSet(set.id);

  const labelOf = (t: ITerm): string =>
    t.labels?.find((l) => l.isDefault === true)?.name ??
    t.labels?.[0]?.name ??
    t.name ??
    t.displayName ??
    'Term';

  const map = new Map<string, ITerm>();
  for (const t of terms) {
    const props = t.properties ?? [];
    const isDeprecated = props.find((p) => p.key === 'isDeprecated')?.value === 'true';
    const isAvailable = props.find((p) => p.key === 'isAvailableForTagging')?.value !== 'false';
    if (!isDeprecated && isAvailable) map.set(t.id, t);
  }

  const out: MmdOption[] = [];
  map.forEach((t) => {
    const pathLabels: string[] = [];
    let cur: ITerm | undefined = t;
    const seen = new Set<string>();

    while (cur) {
      if (seen.has(cur.id)) break;
      seen.add(cur.id);
      pathLabels.unshift(labelOf(cur));
      const pid: string | undefined = cur.parent?.id;
      cur = pid ? map.get(pid) : undefined;
    }

    out.push({ label: pathLabels.join(' > '), guid: t.id });
  });

  out.sort((a, b) => a.label.localeCompare(b.label));
  return out;
}
