import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";

import {
  DEFAULT_GRAPH_RESULTS,
  MAX_GRAPH_RESULTS,
  type GraphSharePointService,
} from "../graph/graph-service.js";

const readOnlyAnnotations = {
  readOnlyHint: true,
  destructiveHint: false,
  idempotentHint: true,
  openWorldHint: false,
} as const;

function asResult(result: object) {
  return { content: [{ type: "text" as const, text: JSON.stringify(result, null, 2) }] };
}

export function registerGraphTools(
  server: McpServer,
  service: Pick<GraphSharePointService, "search" | "listFolder">,
): void {
  server.registerTool(
    "sharepoint_graph_search",
    {
      title: "Search SharePoint files via Microsoft Graph",
      description: [
        "Searches file names and contents in the document libraries of the configured SharePoint sites through Microsoft Graph.",
        "Does not use the Edge session. Sites that deny access are listed in errors; use the Edge-based tools for those.",
        "To read a file's text, pass its webUrl as fileUrl to sharepoint_extract_document_text. Read-only.",
      ].join(" "),
      inputSchema: {
        query: z.string().min(1).max(200).describe("Search text."),
        siteUrl: z.string().url().optional().describe("Optional configured site URL to search exclusively."),
        limit: z.number().int().min(1).max(MAX_GRAPH_RESULTS).default(DEFAULT_GRAPH_RESULTS),
      },
      annotations: readOnlyAnnotations,
    },
    async ({ query, siteUrl, limit }) => asResult(await service.search(query, siteUrl, limit)),
  );

  server.registerTool(
    "sharepoint_graph_list_folder",
    {
      title: "List SharePoint libraries or folders via Microsoft Graph",
      description: [
        "Without driveId, lists the document libraries (drives) of a configured site.",
        "With driveId, lists the library root, or the folder given by itemId.",
        "To read a file's text, pass its webUrl as fileUrl to sharepoint_extract_document_text. Read-only.",
      ].join(" "),
      inputSchema: {
        siteUrl: z.string().url().describe("Configured SharePoint site URL."),
        driveId: z.string().optional(),
        itemId: z.string().optional().describe("Folder item ID. Omit for the library root."),
        limit: z.number().int().min(1).max(MAX_GRAPH_RESULTS).default(MAX_GRAPH_RESULTS),
      },
      annotations: readOnlyAnnotations,
    },
    async ({ siteUrl, driveId, itemId, limit }) => asResult(await service.listFolder(siteUrl, driveId, itemId, limit)),
  );
}
