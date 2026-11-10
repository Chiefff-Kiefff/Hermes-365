import { z } from "zod";

export const top = (dflt: number, max: number) =>
  z.number().int().min(1).max(max).default(dflt).describe(`Maximum results to return (1-${max}, default ${dflt})`);

export const cursor = z
  .string()
  .optional()
  .describe("Opaque pagination cursor returned as nextCursor by a previous call");

export const isoDateTime = (what: string) =>
  z.string().describe(`${what} as ISO 8601 date-time, e.g. 2026-01-31T09:00:00 (local to timeZone) or 2026-01-31T09:00:00Z`);

export const emailList = (what: string) =>
  z.array(z.string().email()).describe(what);

/** Escape a value for use inside an OData single-quoted string literal. */
export const odataString = (v: string) => `'${v.replace(/'/g, "''")}'`;

/** Escape a value for use inside a Graph `$search="..."` expression. */
export const searchString = (v: string) => v.replace(/\\/g, "\\\\").replace(/"/g, '\\"');

/** Encode a Graph id for safe use as a path segment. */
export const seg = (id: string) => encodeURIComponent(id);

export function truncate(text: string | undefined | null, max: number): string {
  if (!text) return "";
  return text.length > max ? `${text.slice(0, max)}\n…[truncated ${text.length - max} characters]` : text;
}

export function htmlToText(html: string | undefined | null): string {
  if (!html) return "";
  return html
    .replace(/<(script|style)[^>]*>[\s\S]*?<\/\1>/gi, "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|li|tr|h[1-6])>/gi, "\n")
    .replace(/<li[^>]*>/gi, "• ")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

export const recipients = (addrs: string[] | undefined) =>
  (addrs ?? []).map((address) => ({ emailAddress: { address } }));

export const fmtAddr = (r: any): string | undefined =>
  r?.emailAddress ? (r.emailAddress.name ? `${r.emailAddress.name} <${r.emailAddress.address}>` : r.emailAddress.address) : undefined;

export const fmtAddrs = (rs: any[] | undefined) => (rs ?? []).map(fmtAddr).filter(Boolean);

export function nextCursor(page: any): string | undefined {
  return page?.["@odata.nextLink"] ?? undefined;
}

/** Strip undefined/empty values so tool output stays compact. */
export function compact<T extends Record<string, unknown>>(o: T): Partial<T> {
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(o)) {
    if (v === undefined || v === null || v === "") continue;
    if (Array.isArray(v) && v.length === 0) continue;
    out[k] = v;
  }
  return out as Partial<T>;
}
