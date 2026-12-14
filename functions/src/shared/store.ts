import { DefaultAzureCredential } from '@azure/identity';
import { TableClient, odata } from '@azure/data-tables';
import { config } from './config';

export type InviteStatus = 'Pending' | 'Completed' | 'Failed' | 'Expired';

export interface InviteEntity {
  partitionKey: string; // site name, lower-case
  rowKey: string; // guest user object id
  name: string;
  email: string;
  siteUrl: string;
  siteName: string;
  groupName: string;
  loginUrl: string;
  requestedByUpn: string;
  requestedByName: string;
  status: InviteStatus;
  groupAdded: boolean;
  /** Entra group has been added to the site's Visitors/Members group. */
  siteAccessGranted?: boolean;
  attempts: number;
  lastError: string;
  createdAt: string;
  completedAt: string;
}

let client: TableClient | undefined;

function getClient(): TableClient {
  if (client) return client;

  const conn = process.env.STORAGE_CONNECTION || process.env.AzureWebJobsStorage;
  if (conn && conn.includes('=')) {
    client = TableClient.fromConnectionString(conn, config.tableName, {
      allowInsecureConnection: conn.includes('UseDevelopmentStorage=true')
    });
    return client;
  }

  // Identity-based storage: AzureWebJobsStorage__accountName
  const account = process.env.STORAGE_ACCOUNT_NAME || process.env.AzureWebJobsStorage__accountName;
  if (!account) throw new Error('No storage configured (STORAGE_CONNECTION or STORAGE_ACCOUNT_NAME).');
  client = new TableClient(`https://${account}.table.core.windows.net`, config.tableName, new DefaultAzureCredential());
  return client;
}

let tableReady: Promise<void> | undefined;

async function ensureTable(): Promise<TableClient> {
  const c = getClient();
  if (!tableReady) {
    tableReady = c.createTable().catch((e: { statusCode?: number }) => {
      if (e.statusCode !== 409) {
        tableReady = undefined;
        throw e;
      }
    });
  }
  await tableReady;
  return c;
}

export function partitionFor(siteName: string): string {
  return siteName.toLowerCase();
}

export async function getInvite(partitionKey: string, rowKey: string): Promise<InviteEntity | undefined> {
  const c = await ensureTable();
  try {
    return (await c.getEntity<InviteEntity>(partitionKey, rowKey)) as unknown as InviteEntity;
  } catch (e) {
    if ((e as { statusCode?: number }).statusCode === 404) return undefined;
    throw e;
  }
}

export async function upsertInvite(entity: InviteEntity): Promise<void> {
  const c = await ensureTable();
  await c.upsertEntity(entity, 'Replace');
}

export async function mergeInvite(
  partitionKey: string,
  rowKey: string,
  changes: Partial<InviteEntity>
): Promise<void> {
  const c = await ensureTable();
  await c.updateEntity({ ...changes, partitionKey, rowKey }, 'Merge');
}

export async function listInvitesForSite(siteName: string, limit = 100): Promise<InviteEntity[]> {
  const c = await ensureTable();
  const items: InviteEntity[] = [];
  const iter = c.listEntities<InviteEntity>({
    queryOptions: { filter: odata`PartitionKey eq ${partitionFor(siteName)}` }
  });
  for await (const e of iter) {
    items.push(e as unknown as InviteEntity);
    if (items.length >= limit) break;
  }
  return items.sort((a, b) => (b.createdAt ?? '').localeCompare(a.createdAt ?? ''));
}

export async function listPendingInvites(): Promise<InviteEntity[]> {
  const c = await ensureTable();
  const items: InviteEntity[] = [];
  const iter = c.listEntities<InviteEntity>({
    queryOptions: { filter: odata`status eq ${'Pending'}` }
  });
  for await (const e of iter) items.push(e as unknown as InviteEntity);
  return items;
}

/** One Completed invite per site (for re-applying scoped portal permissions). */
export async function listCompletedInviteSites(): Promise<InviteEntity[]> {
  const c = await ensureTable();
  const bySite = new Map<string, InviteEntity>();
  const iter = c.listEntities<InviteEntity>({
    queryOptions: { filter: odata`status eq ${'Completed'}` }
  });
  for await (const raw of iter) {
    const e = raw as unknown as InviteEntity;
    const key = (e.siteUrl || e.siteName || '').toLowerCase();
    if (!key || bySite.has(key)) continue;
    bySite.set(key, e);
  }
  return [...bySite.values()];
}
