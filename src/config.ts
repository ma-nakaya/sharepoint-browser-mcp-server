import os from "node:os";
import path from "node:path";

export const BROWSER_CHANNELS = [
  "msedge",
  "msedge-beta",
  "msedge-dev",
  "msedge-canary",
] as const;

export type BrowserChannel = (typeof BROWSER_CHANNELS)[number];

export const EDGE_MODES = ["shared", "exclusive"] as const;

export type EdgeMode = (typeof EDGE_MODES)[number];

export const DEFAULT_CDP_PORT = 9229;

export interface AppConfig {
  readonly siteUrl: string;
  readonly siteUrls: readonly string[];
  readonly siteOrigin: string;
  readonly profileDir: string;
  readonly browserChannel: BrowserChannel;
  readonly headless: boolean;
  readonly requestTimeoutMs: number;
  readonly edgeMode: EdgeMode;
  readonly cdpPort: number;
  readonly edgeExecutablePath: string | undefined;
  /** Azure CLI subscription (or tenant-level account) ID used to obtain Microsoft Graph tokens. Graph tools are enabled only when set. */
  readonly graphAzSubscription: string | undefined;
}

export function loadConfig(
  env: NodeJS.ProcessEnv = process.env,
  options: { readonly forceHeaded?: boolean } = {},
): AppConfig {
  const rawSiteUrl = requireValue(env.SHAREPOINT_SITE_URL, "SHAREPOINT_SITE_URL");
  const siteUrl = normalizeSharePointSiteUrl(rawSiteUrl);
  const siteUrls = normalizeSharePointSiteUrls(
    siteUrl,
    env.SHAREPOINT_ADDITIONAL_SITE_URLS,
  );
  const profileDir = resolveProfileDir(env.SHAREPOINT_PROFILE_DIR, env);
  assertSafeProfileDirectory(profileDir);

  const browserChannel = parseBrowserChannel(env.SHAREPOINT_BROWSER_CHANNEL);
  const configuredHeadless = parseBoolean(env.SHAREPOINT_HEADLESS, true, "SHAREPOINT_HEADLESS");
  const requestTimeoutMs = parsePositiveInteger(
    env.SHAREPOINT_REQUEST_TIMEOUT_MS,
    15_000,
    "SHAREPOINT_REQUEST_TIMEOUT_MS",
  );
  const edgeMode = parseEdgeMode(env.SHAREPOINT_EDGE_MODE);
  const cdpPort = parseCdpPort(env.SHAREPOINT_CDP_PORT);
  const edgeExecutablePath = env.SHAREPOINT_EDGE_EXECUTABLE_PATH?.trim() || undefined;
  const graphAzSubscription = env.SHAREPOINT_GRAPH_AZ_SUBSCRIPTION?.trim() || undefined;

  return {
    siteUrl,
    siteUrls,
    siteOrigin: new URL(siteUrl).origin,
    profileDir,
    browserChannel,
    headless: options.forceHeaded === true ? false : configuredHeadless,
    requestTimeoutMs,
    edgeMode,
    cdpPort,
    edgeExecutablePath,
    graphAzSubscription,
  };
}

export function normalizeSharePointSiteUrls(
  primarySiteUrl: string,
  additionalSiteUrls: string | undefined,
): readonly string[] {
  const primary = normalizeSharePointSiteUrl(primarySiteUrl);
  const primaryOrigin = new URL(primary).origin;
  const values = additionalSiteUrls
    ?.split(/[;,\r\n]+/u)
    .map((value) => value.trim())
    .filter(Boolean) ?? [];
  const normalized = [primary, ...values.map(normalizeSharePointSiteUrl)];

  if (normalized.some((siteUrl) => new URL(siteUrl).origin !== primaryOrigin)) {
    throw new Error(
      "SHAREPOINT_ADDITIONAL_SITE_URLS must use the same SharePoint tenant as SHAREPOINT_SITE_URL.",
    );
  }

  const unique = [...new Map(
    normalized.map((siteUrl) => [siteUrl.toLowerCase(), siteUrl] as const),
  ).values()];
  if (unique.length > 10) {
    throw new Error("At most 10 SharePoint sites may be configured.");
  }
  return unique;
}

export function normalizeSharePointSiteUrl(value: string): string {
  let url: URL;
  try {
    url = new URL(value.trim());
  } catch {
    throw new Error("SHAREPOINT_SITE_URL must be an absolute URL.");
  }

  if (url.protocol !== "https:") {
    throw new Error("SHAREPOINT_SITE_URL must use HTTPS.");
  }
  if (url.username !== "" || url.password !== "") {
    throw new Error("SHAREPOINT_SITE_URL must not contain credentials.");
  }
  if (url.search !== "" || url.hash !== "") {
    throw new Error("SHAREPOINT_SITE_URL must not contain a query string or fragment.");
  }

  const hostname = url.hostname.toLowerCase();
  if (!hostname.endsWith(".sharepoint.com")) {
    throw new Error("SHAREPOINT_SITE_URL must use a SharePoint Online host.");
  }
  if (hostname.endsWith("-my.sharepoint.com")) {
    throw new Error("OneDrive hosts are not allowed.");
  }

  const segments = url.pathname.split("/").filter(Boolean);
  const managedPath = segments[0]?.toLowerCase();
  if ((managedPath !== "sites" && managedPath !== "teams") || segments.length < 2) {
    throw new Error(
      "SHAREPOINT_SITE_URL must identify a site collection under /sites/<name> or /teams/<name>.",
    );
  }

  url.hostname = hostname;
  url.pathname = `/${segments.join("/")}`;
  return url.toString().replace(/\/$/, "");
}

export function resolveProfileDir(
  configuredValue: string | undefined,
  env: NodeJS.ProcessEnv = process.env,
): string {
  const configured = configuredValue?.trim();
  if (configured) {
    return path.resolve(configured);
  }

  const baseDir = env.LOCALAPPDATA?.trim() || path.join(os.homedir(), ".local", "share");
  return path.resolve(baseDir, "sharepoint-browser-mcp-server", "edge-profile");
}

export function assertSafeProfileDirectory(profileDir: string): void {
  const resolved = path.resolve(profileDir);
  const normalized = resolved.toLowerCase();
  const basename = path.basename(resolved).toLowerCase();
  const protectedPaths = new Set([
    path.parse(resolved).root.toLowerCase(),
    path.resolve(os.homedir()).toLowerCase(),
    path.resolve(process.cwd()).toLowerCase(),
  ]);

  if (protectedPaths.has(normalized)) {
    throw new Error("SHAREPOINT_PROFILE_DIR must be a dedicated subdirectory.");
  }

  if (basename === "user data" || basename === "default" || /^profile\s+\d+$/u.test(basename)) {
    throw new Error("SHAREPOINT_PROFILE_DIR must not point to a normal Edge profile.");
  }

  const normalizedWithSlashes = normalized.replaceAll("\\", "/");
  const edgeUserDataPattern = /\/microsoft\/edge(?: beta| dev| sxs)?\/user data(?:\/|$)/u;
  if (edgeUserDataPattern.test(normalizedWithSlashes)) {
    throw new Error("SHAREPOINT_PROFILE_DIR must not be inside Edge's normal User Data directory.");
  }
}

function requireValue(value: string | undefined, name: string): string {
  const normalized = value?.trim();
  if (!normalized) {
    throw new Error(`${name} is required.`);
  }
  return normalized;
}

function parseBrowserChannel(value: string | undefined): BrowserChannel {
  const normalized = value?.trim() || "msedge";
  if (!BROWSER_CHANNELS.includes(normalized as BrowserChannel)) {
    throw new Error(
      `SHAREPOINT_BROWSER_CHANNEL must be one of: ${BROWSER_CHANNELS.join(", ")}.`,
    );
  }
  return normalized as BrowserChannel;
}

function parseBoolean(value: string | undefined, defaultValue: boolean, name: string): boolean {
  const normalized = value?.trim().toLowerCase();
  if (!normalized) {
    return defaultValue;
  }
  if (normalized === "true") {
    return true;
  }
  if (normalized === "false") {
    return false;
  }
  throw new Error(`${name} must be true or false.`);
}

function parseEdgeMode(value: string | undefined): EdgeMode {
  const normalized = value?.trim().toLowerCase() || "shared";
  if (!EDGE_MODES.includes(normalized as EdgeMode)) {
    throw new Error(
      `SHAREPOINT_EDGE_MODE must be one of: ${EDGE_MODES.join(", ")}.`,
    );
  }
  return normalized as EdgeMode;
}

function parseCdpPort(value: string | undefined): number {
  const port = parsePositiveInteger(value, DEFAULT_CDP_PORT, "SHAREPOINT_CDP_PORT");
  if (port < 1024 || port > 65_535) {
    throw new Error("SHAREPOINT_CDP_PORT must be between 1024 and 65535.");
  }
  return port;
}

function parsePositiveInteger(value: string | undefined, defaultValue: number, name: string): number {
  const normalized = value?.trim();
  if (!normalized) {
    return defaultValue;
  }

  const parsed = Number(normalized);
  if (!Number.isSafeInteger(parsed) || parsed <= 0) {
    throw new Error(`${name} must be a positive integer.`);
  }
  return parsed;
}
