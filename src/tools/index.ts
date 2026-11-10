import type { Config } from "../config.js";
import type { ToolDef } from "./types.js";
import { mailTools } from "./mail.js";
import { calendarTools } from "./calendar.js";
import { fileTools } from "./files.js";
import { teamsTools } from "./teams.js";
import { peopleTools } from "./people.js";

export const allTools: ToolDef<any>[] = [...peopleTools, ...mailTools, ...calendarTools, ...fileTools, ...teamsTools];

export function enabledTools(cfg: Config): ToolDef<any>[] {
  return allTools.filter((t) => !(t.write && cfg.tools.mode === "readonly") && !cfg.tools.disabled.has(t.name));
}
