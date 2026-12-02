import assert from "node:assert/strict";
import test from "node:test";

import { AzCliGraphTokenProvider } from "../src/graph/az-token-provider.js";
import { GraphSharePointService } from "../src/graph/graph-service.js";

const SITE = "https://example.sharepoint.com/sites/genai";
const OTHER = "https://example.sharepoint.com/sites/denied";
const SUB = "00000000-0000-0000-0000-000000000001";

interface Call {
  readonly url: string;
  readonly auth: string | null;
}

function fakeFetch(routes: Record<string, () => Response>, calls: Call[]): typeof fetch {
  return (async (input: string | URL | Request, init?: RequestInit) => {
    const url = String(input);
    calls.push({ url, auth: new Headers(init?.headers).get("authorization") });
    const key = Object.keys(routes).find((candidate) => url.includes(candidate));
    return key ? routes[key]!() : new Response("{}", { status: 404 });
  }) as typeof fetch;
}

const json = (body: unknown, status = 200) => () =>
  new Response(JSON.stringify(body), { status, headers: { "content-type": "application/json" } });

const tokens = { getToken: async () => "token-1" };

test("search merges results per library and reports denied sites", async () => {
  const calls: Call[] = [];
  const service = new GraphSharePointService(
    [SITE, OTHER],
    tokens,
    fakeFetch(
      {
        "/sites/example.sharepoint.com:/sites/genai": json({ id: "site-1" }),
        "/sites/example.sharepoint.com:/sites/denied": json({ id: "site-2" }),
        "/sites/site-1/drives": json({ value: [{ id: "drive-1", name: "Documents", webUrl: SITE }] }),
        "/sites/site-2/drives": json({ error: { code: "accessDenied" } }, 403),
        "/drives/drive-1/root/search(q='O''Brien')?$top=100&$select=": json({
          value: [
            {
              id: "item-1",
              name: "a.docx",
              webUrl: `${SITE}/_layouts/15/Doc.aspx?sourcedoc=x`,
              webDavUrl: `${SITE}/Shared Documents/a.docx`,
              size: 10,
            },
          ],
        }),
      },
      calls,
    ),
  );

  const result = await service.search("O'Brien");

  assert.equal(result.returnedItems, 1);
  assert.deepEqual(result.items[0], {
    siteUrl: SITE,
    driveId: "drive-1",
    driveName: "Documents",
    itemId: "item-1",
    name: "a.docx",
    webUrl: `${SITE}/_layouts/15/Doc.aspx?sourcedoc=x`,
    fileUrl: `${SITE}/Shared Documents/a.docx`,
    isFolder: false,
    sizeBytes: 10,
    lastModified: undefined,
  });
  assert.equal(result.errors.length, 1);
  assert.match(result.errors[0]!.message, /HTTP 403 \(accessDenied\)/u);
  assert.ok(calls.every((call) => call.auth === "Bearer token-1"));
});

test("listFolder rejects sites and drives outside the configuration", async () => {
  const service = new GraphSharePointService(
    [SITE],
    tokens,
    fakeFetch(
      {
        "/sites/example.sharepoint.com:/sites/genai": json({ id: "site-1" }),
        "/sites/site-1/drives": json({ value: [{ id: "drive-1", name: "Documents" }] }),
      },
      [],
    ),
  );

  await assert.rejects(service.listFolder(OTHER), /not a configured/u);
  await assert.rejects(service.listFolder(SITE, "drive-9"), /does not belong/u);
  await assert.rejects(service.listFolder(SITE, "drive-1", "../x"), /invalid format/u);
});

test("token provider caches until shortly before expiry and validates the subscription", async () => {
  let now = 1_000_000;
  let runs = 0;
  const provider = new AzCliGraphTokenProvider(
    SUB,
    async (args) => {
      runs += 1;
      assert.deepEqual(args.slice(-4), ["--subscription", SUB, "--output", "json"]);
      return JSON.stringify({ accessToken: `t${runs}`, expires_on: (now + 3_600_000) / 1_000 });
    },
    () => now,
  );

  assert.equal(await provider.getToken(), "t1");
  now += 30 * 60 * 1_000;
  assert.equal(await provider.getToken(), "t1");
  now += 28 * 60 * 1_000;
  assert.equal(await provider.getToken(), "t2");
  assert.throws(() => new AzCliGraphTokenProvider("x; rm -rf /"), /GUID/u);
});
