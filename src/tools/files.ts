import { z } from "zod";
import { defineTool, type ToolContext, type ToolDef } from "./types.js";
import { compact, cursor, nextCursor, seg, top, truncate } from "./util.js";
import { extractText, PDF_CONVERTIBLE } from "./extract.js";

const ITEM_SELECT = "id,name,size,webUrl,lastModifiedDateTime,lastModifiedBy,file,folder,parentReference,createdBy";

export function shapeItem(i: any) {
  return compact({
    id: i.id,
    driveId: i.parentReference?.driveId,
    name: i.name,
    type: i.folder ? "folder" : "file",
    mimeType: i.file?.mimeType,
    size: i.size,
    childCount: i.folder?.childCount,
    modified: i.lastModifiedDateTime,
    modifiedBy: i.lastModifiedBy?.user?.displayName,
    path: i.parentReference?.path ? `${i.parentReference.path.replace(/^\/drives?\/[^/]*\/root:?/, "") || "/"}` : undefined,
    webUrl: i.webUrl,
  });
}

const itemRef = {
  driveId: z.string().optional().describe("Drive id (default: the user's OneDrive)"),
  itemId: z.string().optional().describe("Drive item id"),
  path: z.string().optional().describe('Path relative to the drive root, e.g. "Documents/Plan.docx"'),
  url: z.string().url().optional().describe("A OneDrive/SharePoint sharing link or file URL"),
};

/**
 * Resolve a drive item reference into a Graph path, optionally followed by a sub-resource
 * such as "/children" or "/content" (e.g. /me/drive/root:/Docs/a.txt:/content).
 */
export function itemPath(a: { driveId?: string; itemId?: string; path?: string; url?: string }, suffix = ""): string {
  if (a.url) {
    const encoded = "u!" + Buffer.from(a.url).toString("base64").replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
    return `/shares/${encoded}/driveItem${suffix}`;
  }
  const drive = a.driveId ? `/drives/${seg(a.driveId)}` : "/me/drive";
  if (a.itemId) return `${drive}/items/${seg(a.itemId)}${suffix}`;
  const p = (a.path ?? "").replace(/^\/+|\/+$/g, "");
  if (!p) return `${drive}/root${suffix}`;
  const encoded = p.split("/").map(encodeURIComponent).join("/");
  return suffix ? `${drive}/root:/${encoded}:${suffix}` : `${drive}/root:/${encoded}`;
}

export async function searchQuery(ctx: ToolContext, entityTypes: string[], queryString: string, size: number, from: number, fields?: string[]) {
  const res = await ctx.graph.post("/search/query", {
    requests: [compact({ entityTypes, query: { queryString }, from, size, fields })],
  });
  const container = res.value?.[0]?.hitsContainers?.[0] ?? {};
  return {
    hits: (container.hits ?? []) as any[],
    total: container.total as number | undefined,
    more: Boolean(container.moreResultsAvailable),
  };
}

export const fileTools: ToolDef<any>[] = [
  defineTool({
    name: "files_search",
    title: "Search files (OneDrive & SharePoint)",
    description:
      "Search files the user can access across OneDrive and SharePoint (Microsoft Search, KQL supported e.g. " +
      "`budget filetype:xlsx`, `author:\"Jane Doe\"`). Returns file metadata with driveId/itemId for files_read.",
    write: false,
    input: {
      query: z.string().min(1),
      top: top(15, 50),
      offset: z.number().int().min(0).default(0).describe("Result offset for paging"),
    },
    async handler(a, ctx) {
      const r = await searchQuery(ctx, ["driveItem"], a.query, a.top, a.offset);
      return {
        total: r.total,
        nextOffset: r.more ? a.offset + r.hits.length : undefined,
        files: r.hits.map((h) => ({ ...shapeItem(h.resource), summary: h.summary?.replace(/<\/?c0>|<ddd\/>/g, "") || undefined })),
      };
    },
  }),

  defineTool({
    name: "files_list",
    title: "List folder",
    description: "List the contents of a OneDrive/SharePoint folder (default: root of the user's OneDrive).",
    write: false,
    input: { ...itemRef, top: top(50, 200), cursor },
    async handler(a, { graph }) {
      const page = a.cursor
        ? await graph.get(a.cursor)
        : await graph.get(itemPath(a, "/children"), { $top: a.top, $select: ITEM_SELECT, $orderby: "name" });
      return { items: page.value.map(shapeItem), nextCursor: nextCursor(page) };
    },
  }),

  defineTool({
    name: "files_recent",
    title: "Recent files",
    description: "List files the user recently opened or edited.",
    write: false,
    input: { top: top(20, 100) },
    async handler(a, { graph }) {
      const page = await graph.get("/me/drive/recent", { $top: a.top });
      return {
        files: page.value.map((i: any) => shapeItem({ ...i, parentReference: i.remoteItem?.parentReference ?? i.parentReference, id: i.remoteItem?.id ?? i.id })),
      };
    },
  }),

  defineTool({
    name: "files_shared_with_me",
    title: "Files shared with me",
    description: "List files and folders other people have shared with the user.",
    write: false,
    input: { top: top(25, 100) },
    async handler(a, { graph }) {
      const page = await graph.get("/me/drive/sharedWithMe", { $top: a.top });
      return {
        files: page.value.map((i: any) =>
          compact({ ...shapeItem({ ...i, ...(i.remoteItem ?? {}) }), sharedBy: i.remoteItem?.shared?.sharedBy?.user?.displayName }),
        ),
      };
    },
  }),

  defineTool({
    name: "files_read",
    title: "Read file",
    description:
      "Read the text content of a OneDrive/SharePoint file identified by driveId+itemId, path, or URL. Supports Word, " +
      "PowerPoint, Excel (via PDF conversion), PDF, and text formats. Folders return their metadata.",
    write: false,
    input: { ...itemRef, maxChars: z.number().int().min(100).max(1_000_000).optional() },
    async handler(a, { graph, cfg }) {
      if (!a.url && !a.itemId && !a.path) throw new Error("Provide itemId, path, or url");
      const base = itemPath(a);
      const meta = await graph.get(base, { $select: ITEM_SELECT });
      if (meta.folder) return { ...shapeItem(meta), note: "This is a folder; use files_list to see its contents" };
      if (meta.size > cfg.tools.maxDownloadBytes) {
        return { ...shapeItem(meta), note: `File is larger than the ${cfg.tools.maxDownloadBytes}-byte read limit` };
      }
      const contentBase = `/drives/${seg(meta.parentReference.driveId)}/items/${seg(meta.id)}/content`;
      const mime = meta.file?.mimeType ?? "";
      const dl = await graph.request<{ bytes: Uint8Array; contentType: string }>({
        path: contentBase,
        raw: true,
        maxBytes: cfg.tools.maxDownloadBytes,
      });
      let text = await extractText(dl.bytes, mime || dl.contentType, meta.name);
      if (text === undefined && PDF_CONVERTIBLE.test(meta.name)) {
        const pdf = await graph.request<{ bytes: Uint8Array; contentType: string }>({
          path: contentBase,
          query: { format: "pdf" },
          raw: true,
          maxBytes: cfg.tools.maxDownloadBytes,
        });
        text = await extractText(pdf.bytes, "application/pdf", `${meta.name}.pdf`);
      }
      if (text === undefined) {
        return { ...shapeItem(meta), note: "Binary file type; text content could not be extracted" };
      }
      return { ...shapeItem(meta), content: truncate(text, a.maxChars ?? cfg.tools.maxContentChars) };
    },
  }),

  defineTool({
    name: "sharepoint_search_sites",
    title: "Find SharePoint sites",
    description: "Search SharePoint sites the user can access by keyword.",
    write: false,
    input: { query: z.string().min(1), top: top(20, 50) },
    async handler(a, { graph }) {
      const page = await graph.get("/sites", { search: a.query, $top: a.top, $select: "id,displayName,name,webUrl,description" });
      return { sites: page.value.map((s: any) => compact({ id: s.id, name: s.displayName ?? s.name, description: s.description, webUrl: s.webUrl })) };
    },
  }),

  defineTool({
    name: "sharepoint_list_drives",
    title: "List site document libraries",
    description: "List the document libraries (drives) of a SharePoint site. Use the driveId with files_list.",
    write: false,
    input: { siteId: z.string() },
    async handler(a, { graph }) {
      const page = await graph.get(`/sites/${seg(a.siteId)}/drives`, { $select: "id,name,description,webUrl,driveType" });
      return { drives: page.value.map((d: any) => compact({ driveId: d.id, name: d.name, description: d.description, webUrl: d.webUrl })) };
    },
  }),

  // ---------------------------------------------------------------- write tools
  defineTool({
    name: "files_upload_text",
    title: "Upload / overwrite text file",
    description:
      "Create or replace a small (<4 MB) text-based file (txt, md, csv, json, html…) in OneDrive or a SharePoint library.",
    write: true,
    input: {
      driveId: z.string().optional().describe("Drive id (default: the user's OneDrive)"),
      path: z.string().min(1).describe('Destination path including file name, e.g. "Notes/summary.md"'),
      content: z.string().max(4_000_000),
      conflictBehavior: z.enum(["replace", "fail", "rename"]).default("fail"),
    },
    async handler(a, { graph }) {
      const item = await graph.request({
        method: "PUT",
        path: itemPath({ driveId: a.driveId, path: a.path }, "/content"),
        query: { "@microsoft.graph.conflictBehavior": a.conflictBehavior },
        body: new TextEncoder().encode(a.content),
        headers: { "content-type": "text/plain; charset=utf-8" },
      });
      return shapeItem(item);
    },
  }),

  defineTool({
    name: "files_create_folder",
    title: "Create folder",
    description: "Create a folder in OneDrive or a SharePoint library.",
    write: true,
    input: {
      driveId: z.string().optional(),
      parentPath: z.string().default("").describe("Parent folder path (default: drive root)"),
      name: z.string().min(1),
    },
    async handler(a, { graph }) {
      const item = await graph.post(itemPath({ driveId: a.driveId, path: a.parentPath }, "/children"), {
        name: a.name,
        folder: {},
        "@microsoft.graph.conflictBehavior": "fail",
      });
      return shapeItem(item);
    },
  }),
];
