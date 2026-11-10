import type { Logger } from "pino";
import type { Config } from "../config.js";

export class GraphError extends Error {
  constructor(
    public readonly status: number,
    public readonly code: string,
    message: string,
    public readonly requestId?: string,
  ) {
    super(message);
  }
}

export interface GraphRequest {
  method?: "GET" | "POST" | "PATCH" | "PUT" | "DELETE";
  /** Path relative to GRAPH_BASE_URL (e.g. "/me/messages") or an absolute Graph URL (e.g. @odata.nextLink). */
  path: string;
  query?: Record<string, string | number | boolean | undefined>;
  body?: unknown;
  headers?: Record<string, string>;
  /** Return raw bytes instead of JSON. */
  raw?: boolean;
  maxBytes?: number;
}

const RETRYABLE = new Set([429, 502, 503, 504]);
const MAX_ATTEMPTS = 4;

/** Thin Microsoft Graph REST client bound to one user's delegated token. */
export class GraphClient {
  constructor(
    private readonly cfg: Config,
    private readonly getToken: () => Promise<string>,
    private readonly log: Logger,
    private readonly fetchImpl: typeof fetch = fetch,
    /** Called once when Graph rejects the token (401) so a fresh one can be obtained. */
    private readonly onUnauthorized?: () => void,
  ) {}

  url(path: string, query?: GraphRequest["query"]): string {
    let u: URL;
    if (/^https?:\/\//.test(path)) {
      u = new URL(path);
      const base = new URL(this.cfg.graph.baseUrl);
      // Only follow links that point back at the configured Graph host.
      if (u.host !== base.host) throw new GraphError(400, "invalidLink", `Refusing to follow non-Graph URL ${u.host}`);
    } else {
      u = new URL(this.cfg.graph.baseUrl + (path.startsWith("/") ? path : `/${path}`));
    }
    for (const [k, v] of Object.entries(query ?? {})) {
      if (v !== undefined && v !== "") u.searchParams.set(k, String(v));
    }
    // URLSearchParams encodes spaces as "+", which OData parsers can misread; use %20.
    u.search = u.searchParams.toString().replace(/\+/g, "%20");
    return u.toString();
  }

  get<T = any>(path: string, query?: GraphRequest["query"], headers?: Record<string, string>): Promise<T> {
    return this.request<T>({ path, query, headers });
  }
  post<T = any>(path: string, body?: unknown, headers?: Record<string, string>): Promise<T> {
    return this.request<T>({ method: "POST", path, body, headers });
  }
  patch<T = any>(path: string, body: unknown): Promise<T> {
    return this.request<T>({ method: "PATCH", path, body });
  }
  delete(path: string): Promise<void> {
    return this.request<void>({ method: "DELETE", path });
  }

  async request<T = any>(req: GraphRequest): Promise<T> {
    const url = this.url(req.path, req.query);
    const method = req.method ?? "GET";
    const isBinaryBody = req.body instanceof Uint8Array || typeof req.body === "string";

    let reauthed = false;
    for (let attempt = 1; ; attempt++) {
      const token = await this.getToken();
      const headers: Record<string, string> = {
        authorization: `Bearer ${token}`,
        accept: req.raw ? "*/*" : "application/json",
        ...req.headers,
      };
      let body: BodyInit | undefined;
      if (req.body !== undefined) {
        if (isBinaryBody) {
          body = req.body as BodyInit;
          headers["content-type"] ??= "application/octet-stream";
        } else {
          body = JSON.stringify(req.body);
          headers["content-type"] = "application/json";
        }
      }

      let res: Response;
      try {
        res = await this.fetchImpl(url, {
          method,
          headers,
          body,
          signal: AbortSignal.timeout(this.cfg.graph.timeoutMs),
        });
      } catch (err) {
        if (attempt < MAX_ATTEMPTS) {
          await sleep(backoff(attempt));
          continue;
        }
        throw new GraphError(503, "networkError", `Microsoft Graph unreachable: ${(err as Error).message}`);
      }

      if (RETRYABLE.has(res.status) && attempt < MAX_ATTEMPTS) {
        const ra = Number(res.headers.get("retry-after"));
        const wait = Number.isFinite(ra) && ra > 0 ? Math.min(ra * 1000, 30_000) : backoff(attempt);
        this.log.debug({ status: res.status, wait, url: redact(url) }, "Graph throttled; retrying");
        await res.body?.cancel().catch(() => {});
        await sleep(wait);
        continue;
      }

      if (res.status === 401 && this.onUnauthorized && !reauthed) {
        // Cached token revoked/expired early (e.g. continuous access evaluation): re-exchange once.
        reauthed = true;
        this.onUnauthorized();
        await res.body?.cancel().catch(() => {});
        this.log.info({ url: redact(url) }, "Graph returned 401; refreshing On-Behalf-Of token");
        continue;
      }
      const requestId = res.headers.get("request-id") ?? undefined;
      if (!res.ok) {
        const json = (await res.json().catch(() => ({}))) as { error?: { code?: string; message?: string } };
        const code = json.error?.code ?? `http${res.status}`;
        const message = json.error?.message ?? res.statusText;
        this.log.info({ status: res.status, code, requestId, url: redact(url), method }, "Graph request failed");
        throw new GraphError(res.status, code, message, requestId);
      }

      if (req.raw) {
        const len = Number(res.headers.get("content-length") ?? 0);
        const max = req.maxBytes ?? Number.MAX_SAFE_INTEGER;
        if (len > max) {
          await res.body?.cancel().catch(() => {});
          throw new GraphError(413, "tooLarge", `Content is ${len} bytes; limit is ${max}`);
        }
        const buf = new Uint8Array(await res.arrayBuffer());
        if (buf.byteLength > max) throw new GraphError(413, "tooLarge", `Content exceeds ${max} bytes`);
        return { bytes: buf, contentType: res.headers.get("content-type") ?? "" } as T;
      }
      if (res.status === 204 || res.status === 202) return undefined as T;
      const text = await res.text();
      return (text ? JSON.parse(text) : undefined) as T;
    }
  }
}

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));
const backoff = (attempt: number) => Math.min(250 * 2 ** attempt, 8000) + Math.floor(Math.random() * 250);
const redact = (url: string) => url.split("?")[0];
