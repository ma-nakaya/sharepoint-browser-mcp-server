import { execFile } from "node:child_process";

export interface GraphTokenProvider {
  getToken(): Promise<string>;
}

type AzRunner = (args: readonly string[]) => Promise<string>;

const SUBSCRIPTION_PATTERN = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/iu;
const REFRESH_MARGIN_MS = 5 * 60 * 1_000;

/**
 * Obtains Microsoft Graph access tokens from the signed-in Azure CLI.
 * The subscription selects the account without changing the Azure CLI default.
 * Tokens stay in memory and are never logged or returned to MCP clients.
 */
export class AzCliGraphTokenProvider implements GraphTokenProvider {
  private cached: { readonly token: string; readonly expiresAtMs: number } | undefined;
  private pending: Promise<string> | undefined;

  constructor(
    private readonly subscription: string,
    private readonly runAz: AzRunner = runAzCli,
    private readonly now: () => number = Date.now,
  ) {
    if (!SUBSCRIPTION_PATTERN.test(subscription)) {
      throw new Error("SHAREPOINT_GRAPH_AZ_SUBSCRIPTION must be a subscription or tenant GUID.");
    }
  }

  async getToken(): Promise<string> {
    if (this.cached && this.cached.expiresAtMs - REFRESH_MARGIN_MS > this.now()) {
      return this.cached.token;
    }
    this.pending ??= this.fetchToken().finally(() => {
      this.pending = undefined;
    });
    return this.pending;
  }

  private async fetchToken(): Promise<string> {
    let stdout: string;
    try {
      stdout = await this.runAz([
        "account",
        "get-access-token",
        "--resource-type",
        "ms-graph",
        "--subscription",
        this.subscription,
        "--output",
        "json",
      ]);
    } catch {
      throw new Error(
        "Azure CLI could not issue a Microsoft Graph token. Run `az login` for the SharePoint tenant and retry.",
      );
    }
    const parsed = JSON.parse(stdout) as {
      accessToken?: unknown;
      expires_on?: unknown;
      expiresOn?: unknown;
    };
    if (typeof parsed.accessToken !== "string" || parsed.accessToken.length === 0) {
      throw new Error("Azure CLI returned no Microsoft Graph token.");
    }
    this.cached = { token: parsed.accessToken, expiresAtMs: parseExpiry(parsed) };
    return parsed.accessToken;
  }
}

function parseExpiry(value: { expires_on?: unknown; expiresOn?: unknown }): number {
  if (typeof value.expires_on === "number") {
    return value.expires_on * 1_000;
  }
  if (typeof value.expiresOn === "string") {
    const parsed = Date.parse(value.expiresOn.replace(" ", "T"));
    if (!Number.isNaN(parsed)) {
      return parsed;
    }
  }
  return Date.now() + REFRESH_MARGIN_MS * 2;
}

function runAzCli(args: readonly string[]): Promise<string> {
  // az is a .cmd wrapper on Windows, which requires a shell. Every argument is fixed or a validated GUID.
  return new Promise((resolve, reject) => {
    execFile(
      "az",
      [...args],
      { shell: process.platform === "win32", timeout: 60_000, windowsHide: true },
      (error, stdout) => (error ? reject(error) : resolve(stdout)),
    );
  });
}
