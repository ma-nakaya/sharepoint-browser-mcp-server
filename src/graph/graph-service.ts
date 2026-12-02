import type { GraphTokenProvider } from "./az-token-provider.js";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";
const ID_PATTERN = /^[A-Za-z0-9!_\-.]+$/u;
export const DEFAULT_GRAPH_RESULTS = 20;
export const MAX_GRAPH_RESULTS = 100;
// webUrl of Office files is a Doc.aspx viewer link; webDavUrl is the direct file URL.
const ITEM_SELECT = "$select=id,name,webUrl,webDavUrl,size,folder,lastModifiedDateTime,parentReference";

export interface GraphDriveItem {
  readonly siteUrl: string;
  readonly driveId: string;
  readonly driveName: string;
  readonly itemId: string;
  readonly name: string;
  readonly webUrl: string;
  /** Direct file URL. Pass it as fileUrl to the Edge-based document tools. */
  readonly fileUrl: string;
  readonly isFolder: boolean;
  readonly sizeBytes: number;
  readonly lastModified: string | undefined;
}

export interface GraphSiteError {
  readonly siteUrl: string;
  readonly message: string;
}

export interface GraphSearchResult {
  readonly query: string;
  readonly returnedItems: number;
  readonly items: readonly GraphDriveItem[];
  readonly errors: readonly GraphSiteError[];
}

export interface GraphDrive {
  readonly driveId: string;
  readonly name: string;
  readonly webUrl: string;
}

export type GraphFolderResult =
  | { readonly siteUrl: string; readonly kind: "drives"; readonly drives: readonly GraphDrive[] }
  | { readonly siteUrl: string; readonly kind: "children"; readonly items: readonly GraphDriveItem[] };

interface RawDriveItem {
  id?: string;
  name?: string;
  webUrl?: string;
  webDavUrl?: string;
  size?: number;
  folder?: unknown;
  lastModifiedDateTime?: string;
  parentReference?: { driveId?: string };
}

/**
 * Read-only SharePoint access through Microsoft Graph, limited to the configured sites.
 * File contents are not downloaded here: SharePoint rejects downloads authorized by the
 * Azure CLI token, so callers read files with the Edge-based tools using the returned fileUrl.
 */
export class GraphSharePointService {
  private readonly siteIds = new Map<string, Promise<string>>();

  constructor(
    private readonly siteUrls: readonly string[],
    private readonly tokens: GraphTokenProvider,
    private readonly fetchImpl: typeof fetch = fetch,
    private readonly timeoutMs = 30_000,
  ) {}

  async search(query: string, siteUrl?: string, limit = DEFAULT_GRAPH_RESULTS): Promise<GraphSearchResult> {
    const trimmed = query.trim();
    if (trimmed.length === 0) {
      throw new Error("query must not be empty.");
    }
    const q = encodeURIComponent(trimmed.replaceAll("'", "''"));
    const items: GraphDriveItem[] = [];
    const errors: GraphSiteError[] = [];
    for (const site of this.selectSites(siteUrl)) {
      try {
        for (const drive of await this.listDrives(site)) {
          const body = await this.getJson<{ value?: RawDriveItem[] }>(
            `/drives/${drive.driveId}/root/search(q='${q}')?$top=${MAX_GRAPH_RESULTS}&${ITEM_SELECT}`,
          );
          items.push(...(body.value ?? []).map((raw) => toItem(site, drive, raw)));
        }
      } catch (error) {
        errors.push({ siteUrl: site, message: errorMessage(error) });
      }
    }
    const limited = items.slice(0, clampLimit(limit));
    return { query: trimmed, returnedItems: limited.length, items: limited, errors };
  }

  async listFolder(siteUrl: string, driveId?: string, itemId?: string, limit = MAX_GRAPH_RESULTS): Promise<GraphFolderResult> {
    const [site] = this.selectSites(siteUrl);
    if (!site) {
      throw new Error("siteUrl is not a configured SharePoint site.");
    }
    const drives = await this.listDrives(site);
    if (!driveId) {
      return { siteUrl: site, kind: "drives", drives };
    }
    assertId(driveId, "driveId");
    const drive = drives.find((candidate) => candidate.driveId === driveId);
    if (!drive) {
      throw new Error("driveId does not belong to the selected site.");
    }
    const parent = itemId ? `items/${assertId(itemId, "itemId")}` : "root";
    const body = await this.getJson<{ value?: RawDriveItem[] }>(
      `/drives/${driveId}/${parent}/children?$top=${clampLimit(limit)}&${ITEM_SELECT}`,
    );
    return { siteUrl: site, kind: "children", items: (body.value ?? []).map((raw) => toItem(site, drive, raw)) };
  }

  private selectSites(siteUrl: string | undefined): readonly string[] {
    if (!siteUrl) {
      return this.siteUrls;
    }
    const normalized = siteUrl.replace(/\/+$/u, "").toLowerCase();
    return this.siteUrls.filter((site) => site.toLowerCase() === normalized);
  }

  private async listDrives(siteUrl: string): Promise<GraphDrive[]> {
    const siteId = await this.resolveSiteId(siteUrl);
    const body = await this.getJson<{ value?: Array<{ id?: string; name?: string; webUrl?: string }> }>(
      `/sites/${siteId}/drives?$select=id,name,webUrl`,
    );
    return (body.value ?? []).map((drive) => ({
      driveId: drive.id ?? "",
      name: drive.name ?? "",
      webUrl: drive.webUrl ?? "",
    }));
  }

  private resolveSiteId(siteUrl: string): Promise<string> {
    let pending = this.siteIds.get(siteUrl);
    if (!pending) {
      const url = new URL(siteUrl);
      pending = this.getJson<{ id?: string }>(`/sites/${url.hostname}:${encodeURI(url.pathname)}?$select=id`).then(
        (body) => {
          if (!body.id) {
            throw new Error("Microsoft Graph returned no site ID.");
          }
          return body.id;
        },
      );
      pending.catch(() => this.siteIds.delete(siteUrl));
      this.siteIds.set(siteUrl, pending);
    }
    return pending;
  }

  private async getJson<T>(path: string): Promise<T> {
    const token = await this.tokens.getToken();
    const response = await this.fetchImpl(`${GRAPH_BASE}${path}`, {
      headers: { Authorization: `Bearer ${token}`, Accept: "application/json" },
      signal: AbortSignal.timeout(this.timeoutMs),
    });
    if (!response.ok) {
      throw new Error(`Microsoft Graph returned HTTP ${response.status}${graphErrorCode(await response.text())}.`);
    }
    return (await response.json()) as T;
  }
}

function toItem(siteUrl: string, drive: GraphDrive, raw: RawDriveItem): GraphDriveItem {
  return {
    siteUrl,
    driveId: raw.parentReference?.driveId ?? drive.driveId,
    driveName: drive.name,
    itemId: raw.id ?? "",
    name: raw.name ?? "",
    webUrl: raw.webUrl ?? "",
    fileUrl: raw.webDavUrl ?? raw.webUrl ?? "",
    isFolder: raw.folder !== undefined,
    sizeBytes: raw.size ?? 0,
    lastModified: raw.lastModifiedDateTime,
  };
}

function assertId(value: string, name: string): string {
  if (!ID_PATTERN.test(value)) {
    throw new Error(`${name} has an invalid format.`);
  }
  return value;
}

function clampLimit(value: number): number {
  return Math.min(Math.max(Math.trunc(value), 1), MAX_GRAPH_RESULTS);
}

function graphErrorCode(body: string): string {
  try {
    const code = (JSON.parse(body) as { error?: { code?: string } }).error?.code;
    return code ? ` (${code})` : "";
  } catch {
    return "";
  }
}

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : "Unknown error";
}
