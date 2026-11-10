import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import type { Logger } from "pino";
import type { Config } from "./config.js";
import type { UserContext } from "./auth/token.js";
import { OboError } from "./auth/obo.js";
import { GraphError, type GraphClient } from "./graph/client.js";
import { enabledTools } from "./tools/index.js";

export const SERVER_NAME = "hermes-365";
export const SERVER_VERSION = "1.0.0";

const INSTRUCTIONS = `Hermes 365 gives access to the signed-in user's Microsoft 365 data (Outlook mail and calendar, OneDrive/SharePoint files, Teams chats and channels, people directory) using that user's own permissions.
- Use search tools first, then the get/read tools with returned ids for full content.
- Resolve names to email addresses with search_people before composing mail or meetings.
- Times are ISO 8601; pass timeZone (call get_me for the user's mailbox time zone).
- Prefer creating drafts (outlook_create_draft / outlook_reply with send=false) and confirm with the user before sending mail, posting messages, or changing calendars.`;

function errorResult(message: string): CallToolResult {
  return { isError: true, content: [{ type: "text", text: message }] };
}

export function describeError(err: unknown): string {
  if (err instanceof GraphError) {
    const hint =
      err.status === 403
        ? " (the user or app lacks permission for this resource; an admin may need to grant consent)"
        : err.status === 404
          ? " (not found; check the id)"
          : err.status === 429
            ? " (throttled by Microsoft Graph; retry later)"
            : "";
    return `Microsoft Graph error ${err.status} ${err.code}: ${err.message}${hint}${err.requestId ? ` [request-id ${err.requestId}]` : ""}`;
  }
  if (err instanceof OboError) {
    return err.requiresReauth
      ? `${err.message}. The user's Microsoft 365 sign-in has expired or was revoked; they must re-authenticate (the gateway will prompt on the next call).`
      : err.message;
  }
  return `Error: ${(err as Error)?.message ?? String(err)}`;
}

/** Build a per-request MCP server bound to one authenticated user. */
export function buildMcpServer(cfg: Config, user: UserContext, graph: GraphClient, log: Logger): McpServer {
  const server = new McpServer(
    { name: SERVER_NAME, version: SERVER_VERSION, title: "Hermes 365" },
    { instructions: INSTRUCTIONS, capabilities: { tools: { listChanged: false } } },
  );
  const audit = log.child({ tid: user.tenantId, oid: user.objectId, upn: user.upn });

  for (const tool of enabledTools(cfg)) {
    server.registerTool(
      tool.name,
      {
        title: tool.title,
        description: tool.description,
        inputSchema: tool.input,
        annotations: {
          title: tool.title,
          readOnlyHint: !tool.write,
          destructiveHint: tool.write ? Boolean(tool.destructive) : undefined,
          idempotentHint: tool.write ? Boolean(tool.idempotent) : undefined,
          openWorldHint: true,
        },
      },
      async (args: any): Promise<CallToolResult> => {
        const started = Date.now();
        try {
          const result = await tool.handler(args, { graph, user, cfg, log: audit });
          audit.info({ tool: tool.name, ms: Date.now() - started, ok: true }, "tool call");
          const text = typeof result === "string" ? result : JSON.stringify(result, null, 1);
          return { content: [{ type: "text", text }] };
        } catch (err) {
          audit.warn(
            {
              tool: tool.name,
              ms: Date.now() - started,
              ok: false,
              err: err instanceof GraphError ? { status: err.status, code: err.code } : (err as Error)?.message,
            },
            "tool call failed",
          );
          return errorResult(describeError(err));
        }
      },
    );
  }
  return server;
}
