import type { ZodRawShape, z } from "zod";
import type { Logger } from "pino";
import type { Config } from "../config.js";
import type { GraphClient } from "../graph/client.js";
import type { UserContext } from "../auth/token.js";

export interface ToolContext {
  graph: GraphClient;
  user: UserContext;
  cfg: Config;
  log: Logger;
}

export interface ToolDef<S extends ZodRawShape = ZodRawShape> {
  name: string;
  title: string;
  description: string;
  /** Tool changes data in Microsoft 365 (hidden when HERMES_TOOL_MODE=readonly). */
  write: boolean;
  destructive?: boolean;
  /** Repeated calls with the same arguments have no additional effect. */
  idempotent?: boolean;
  input: S;
  handler: (args: z.objectOutputType<S, z.ZodTypeAny>, ctx: ToolContext) => Promise<unknown>;
}

export function defineTool<S extends ZodRawShape>(def: ToolDef<S>): ToolDef<S> {
  return def;
}
