import { createHash, randomBytes } from "node:crypto";
import type { TokenProvider } from "./auth.js";
import { AppError } from "./errors.js";
import { MAX_LOCAL_FILE_BYTES, UPLOAD_FRAGMENT_BYTES, validLocalFilename, type UploadSource } from "./local-files.js";

const BASE = "https://graph.microsoft.com/v1.0";
export const MAX_FILE_BYTES = 1024 * 1024;
const MAX_JSON_BYTES = 2 * 1024 * 1024;
const MAX_REQUEST_JSON_BYTES = 5 * 1024 * 1024;
const REQUEST_TIMEOUT_MS = 20_000;
const DOWNLOAD_TIMEOUT_MS = 120_000;
const MAX_RETRY_WAIT_MS = 30_000;
const WELL_KNOWN_MAIL_FOLDERS = new Set([
  "archive", "clutter", "conflicts", "conversationhistory", "deleteditems",
  "drafts", "inbox", "junkemail", "localfailures", "msgfolderroot", "outbox",
  "recoverableitemsdeletions", "scheduled", "searchfolders", "sentitems",
  "serverfailures", "syncissues",
]);
const FIXED_COLLECTION_PATHS = new Set([
  "/v1.0/me/messages", "/v1.0/me/calendars", "/v1.0/me/calendar/calendarview",
  "/v1.0/me/drive/root/children", "/v1.0/me/contacts",
]);
type Fetch = typeof globalThis.fetch;
type Method = "GET" | "POST" | "PATCH" | "PUT" | "DELETE";
interface Options {
  method?: Method;
  json?: unknown;
  bytes?: Buffer;
  etag?: string;
  prefer?: string;
  maxResponseBytes?: number;
  signal?: AbortSignal;
}
interface Cursor {
  url: string;
  path: string;
  queryKey: string;
  expires: number;
}

export function graphUrl(input: string): URL {
  let url: URL;
  try { url = new URL(input); } catch { throw new AppError("UNSAFE_GRAPH_URL", "Graph returned an invalid URL."); }
  if (url.origin !== "https://graph.microsoft.com" || url.username || url.password || url.hash
    || !url.pathname.startsWith("/v1.0/") || url.port) {
    throw new AppError("UNSAFE_GRAPH_URL", "Only the official Microsoft Graph v1.0 service is allowed.");
  }
  return url;
}

export function downloadUrl(input: string): URL {
  let url: URL;
  try { url = new URL(input); } catch { throw new AppError("UNSAFE_DOWNLOAD_URL", "Invalid OneDrive download redirect."); }
  // Keep the observed migrated host exact; do not allow arbitrary sibling/subdomains.
  const allowedHost = url.hostname.endsWith(".files.1drv.com")
    || url.hostname === "my.microsoftpersonalcontent.com";
  if (url.protocol !== "https:" || !allowedHost
    || url.username || url.password || url.hash || url.port) {
    throw new AppError("UNSAFE_DOWNLOAD_URL", "Download host is not an allowed personal OneDrive *.files.1drv.com or my.microsoftpersonalcontent.com host. No request was sent to it.");
  }
  return url;
}

export function oneDriveUploadUrl(input: string): URL {
  let url: URL;
  try { url = new URL(input); } catch { throw new AppError("UNSAFE_UPLOAD_URL", "Graph returned an invalid OneDrive upload URL."); }
  const allowed = url.hostname === "my.microsoftpersonalcontent.com"
    || (url.hostname.length > ".up.1drv.com".length && url.hostname.endsWith(".up.1drv.com") && !url.hostname.includes(".."));
  if (url.protocol !== "https:" || !allowed || url.username || url.password || url.port || url.hash) {
    throw new AppError("UNSAFE_UPLOAD_URL", "Graph returned an unapproved OneDrive upload host; no upload request was sent.");
  }
  return url;
}

export function bufferUploadSource(bytes: Buffer): UploadSource {
  return {
    size: bytes.length,
    readChunk: async (start, length) => bytes.subarray(start, start + length),
    verify: async () => {},
  };
}

function mailFolderMessagesKey(pathname: string): string | undefined {
  let parts: string[];
  try {
    parts = pathname.split("/").slice(1).map(decodeURIComponent);
  } catch {
    return undefined;
  }
  if (parts[0]?.toLowerCase() !== "v1.0" || parts[1]?.toLowerCase() !== "me"
    || parts.at(-1)?.toLowerCase() !== "messages") return undefined;
  if (parts.length === 5 && parts[2]?.toLowerCase() === "mailfolders" && parts[3]) {
    return parts[3];
  }
  if (parts.length === 4 && parts[2]) {
    const match = /^mailFolders\('((?:[^']|'')+)'\)$/i.exec(parts[2]);
    if (match?.[1]) return match[1].replace(/''/g, "'");
  }
  return undefined;
}

function sameCollectionPath(current: URL, next: URL): boolean {
  if (current.pathname === next.pathname) return true;
  const firstFolder = mailFolderMessagesKey(current.pathname);
  const nextFolder = mailFolderMessagesKey(next.pathname);
  if (firstFolder !== undefined && nextFolder !== undefined) {
    if (firstFolder === nextFolder) return true;
    const lower = firstFolder.toLowerCase();
    return WELL_KNOWN_MAIL_FOLDERS.has(lower) && nextFolder.toLowerCase() === lower;
  }
  for (const [resource, collection] of [
    ["messages", "attachments"],
    ["contactFolders", "contacts"],
    ["contactFolders", "childFolders"],
  ] as const) {
    const first = parameterizedCollectionKey(current.pathname, resource, collection);
    const second = parameterizedCollectionKey(next.pathname, resource, collection);
    if (first !== undefined && second !== undefined) return first === second;
  }
  const lower = current.pathname.toLowerCase();
  return FIXED_COLLECTION_PATHS.has(lower) && next.pathname.toLowerCase() === lower;
}

function parameterizedCollectionKey(pathname: string, resource: string, collection: string): string | undefined {
  let parts: string[];
  try { parts = pathname.split("/").slice(1).map(decodeURIComponent); } catch { return undefined; }
  if (parts[0]?.toLowerCase() !== "v1.0" || parts[1]?.toLowerCase() !== "me"
    || parts.at(-1)?.toLowerCase() !== collection.toLowerCase()) return undefined;
  if (parts.length === 5 && parts[2]?.toLowerCase() === resource.toLowerCase() && parts[3]) return parts[3];
  if (parts.length === 4 && parts[2]) {
    const match = new RegExp(`^${resource}\\('((?:[^']|'')+)'\\)$`, "i").exec(parts[2]);
    if (match?.[1]) return match[1].replace(/''/g, "'");
  }
  return undefined;
}

async function boundedBody(response: Response, maxBytes: number): Promise<Buffer> {
  const length = response.headers.get("content-length");
  if (length && Number(length) > maxBytes) {
    await response.body?.cancel();
    throw new AppError("RESPONSE_TOO_LARGE", `Response exceeds ${maxBytes} bytes.`);
  }
  if (!response.body) return Buffer.alloc(0);
  const reader = response.body.getReader();
  const chunks: Uint8Array[] = [];
  let size = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      size += value.byteLength;
      if (size > maxBytes) {
        await reader.cancel();
        throw new AppError("RESPONSE_TOO_LARGE", `Response exceeds ${maxBytes} bytes.`);
      }
      chunks.push(value);
    }
    return Buffer.concat(chunks, size);
  } finally {
    reader.releaseLock();
  }
}

function record(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === "object" && !Array.isArray(value);
}

const GRAPH_ERROR_HINTS = new Map([
  ["ErrorInvalidIdMalformed", "Microsoft rejected the resource ID format. List messages again and pass messageRef as messageId. If using a raw ID, copy the full, case-sensitive id, not internetMessageId or a shortened/URL-encoded value."],
  ["ErrorInvalidMailboxItemId", "The item ID is not valid for this mailbox. Read a fresh list with the same signed-in account."],
  ["ErrorItemNotFound", "The item was not found. Outlook IDs can change after an item moves; read a fresh list."],
  ["RequestBroker-ParseUri", "Microsoft could not parse the resource URI."],
  ["Request_BadRequest", "Microsoft rejected the request syntax or parameters."],
  ["BadRequest", "Microsoft rejected the request syntax or parameters."],
  ["badRequest", "Microsoft rejected the request syntax or parameters."],
  ["ErrorInvalidRequest", "Microsoft rejected the Outlook request syntax or parameters."],
  ["ErrorInvalidProperty", "Microsoft rejected a resource property in the request."],
  ["Request_UnsupportedQuery", "Microsoft does not support this query."],
  ["InefficientFilter", "Microsoft rejected this query as too complex."],
  ["ErrorAccessDenied", "Microsoft denied access. Check delegated scopes and consent."],
  ["Authorization_RequestDenied", "Microsoft denied access. Check delegated scopes and consent."],
  ["InvalidAuthenticationToken", "Microsoft rejected the access token."],
  ["MailboxNotEnabledForRESTAPI", "This account's mailbox is not enabled for the Outlook REST API."],
  ["ErrorMailboxNotEnabledForRESTAPI", "This account's mailbox is not enabled for the Outlook REST API."],
  ["ErrorNonExistentMailbox", "Microsoft could not find a mailbox for this account."],
  ["ErrorInvalidUser", "Microsoft could not resolve the mailbox user."],
  ["ResourceNotFound", "Microsoft could not find the requested resource."],
  ["itemNotFound", "Microsoft could not find the requested resource."],
  ["accessDenied", "Microsoft denied access to the requested resource."],
  ["invalidRequest", "Microsoft rejected the request syntax or parameters."],
  ["InvalidRequest", "Microsoft rejected the request syntax or parameters."],
  ["TooManyRequests", "Microsoft throttled this operation."],
  ["throttledRequest", "Microsoft throttled this operation."],
  ["ErrorInternalServerError", "Microsoft reported an internal service error."],
  ["ServiceUnavailable", "Microsoft reported a temporary service failure."],
]);
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

function safeGraphCode(value: unknown): string | undefined {
  if (typeof value !== "string" || !/^[A-Za-z][A-Za-z0-9_-]{0,79}$/.test(value)) return undefined;
  if (!GRAPH_ERROR_HINTS.has(value)
    && /private|secret|password|credential|token|bearer|authorization|apikey|session/i.test(value)) return undefined;
  return value;
}

function safeGraphMessage(value: unknown): string | undefined {
  if (typeof value !== "string") return undefined;
  const message = value.trim();
  if (!message || message.length > 512 || /[\p{C}@\\/?:#=&]/u.test(message)
    || /\b(?:private|secret|password|credential|token|bearer|cookie|authorization|signature)\b/i.test(message)
    || /(?:https?|www)\./i.test(message) || /[A-Za-z0-9_-]{32,}/.test(message)) return undefined;
  return message;
}

function errorMetadata(response: Response, bytes?: Buffer): Record<string, unknown> {
  let graphCode: string | undefined;
  let graphErrorCode: string | undefined;
  let graphErrorCodeWithheld = false;
  let graphMessage: string | undefined;
  let graphMessageWithheld = false;
  let requestId = response.headers.get("request-id") ?? undefined;
  if (bytes?.length) {
    let payload: unknown;
    try { payload = JSON.parse(bytes.toString("utf8")) as unknown; } catch {
      // Non-JSON gateway error pages have no safe structured diagnostics.
      payload = undefined;
    }
    if (record(payload) && record(payload.error)) {
      graphErrorCode = safeGraphCode(payload.error.code);
      graphErrorCodeWithheld = typeof payload.error.code === "string" && graphErrorCode === undefined;
      graphMessage = safeGraphMessage(payload.error.message);
      graphMessageWithheld = typeof payload.error.message === "string" && graphMessage === undefined;
      let current = payload.error;
      for (let depth = 0; depth < 5; depth++) {
        if (typeof current.code === "string" && GRAPH_ERROR_HINTS.has(current.code)) graphCode = current.code;
        if (!requestId && typeof current["request-id"] === "string") requestId = current["request-id"];
        const inner = current.innerError ?? current.innererror;
        if (!record(inner)) break;
        current = inner;
      }
    }
  }
  return {
    ...(graphCode ? { graphCode, diagnostic: GRAPH_ERROR_HINTS.get(graphCode) } : {}),
    ...(graphErrorCode ? { graphErrorCode } : {}),
    ...(graphErrorCodeWithheld ? { graphErrorCodeWithheld: true } : {}),
    ...(graphMessage ? { graphMessage } : {}),
    ...(graphMessageWithheld ? { graphMessageWithheld: true } : {}),
    ...(requestId && UUID.test(requestId) ? { requestId } : {}),
  };
}

export function scrub(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(scrub);
  if (record(value)) return Object.fromEntries(Object.entries(value)
    .filter(([key]) => !["@microsoft.graph.downloadUrl", "@odata.nextLink", "@odata.deltaLink", "uploadUrl"].includes(key))
    .map(([key, item]) => [key, scrub(item)]));
  return value;
}

export function retryDelay(value: string | null, now = Date.now()): number {
  if (value === null) return 1000;
  const milliseconds = /^\d+$/.test(value) ? Number(value) * 1000 : Date.parse(value) - now;
  if (!Number.isFinite(milliseconds)) return 1000;
  return Math.max(0, milliseconds);
}

export class Graph {
  private cursors = new Map<string, Cursor>();

  constructor(
    private readonly auth: TokenProvider,
    private readonly fetcher: Fetch = globalThis.fetch,
    private readonly sleep: (ms: number) => Promise<void> = (ms) => new Promise((resolve) => setTimeout(resolve, ms)),
  ) {}

  private async raw(url: URL, options: Options = {}): Promise<unknown> {
    graphUrl(url.href);
    const method = options.method ?? "GET";
    const token = await this.auth.getToken();
    const body = options.bytes === undefined
      ? (options.json === undefined ? undefined : JSON.stringify(options.json))
      : new Uint8Array(options.bytes).buffer;
    if (body && Buffer.byteLength(body) > MAX_REQUEST_JSON_BYTES) throw new AppError("REQUEST_TOO_LARGE", "Request body exceeds 5 MiB.");
    const headers: Record<string, string> = {
      Authorization: `Bearer ${token}`,
      Accept: "application/json",
      Prefer: 'outlook.body-content-type="text", outlook.timezone="UTC"',
    };
    if (options.json !== undefined) headers["Content-Type"] = "application/json";
    if (options.bytes !== undefined) headers["Content-Type"] = "application/octet-stream";
    if (options.etag !== undefined) headers["If-Match"] = options.etag;
    if (options.prefer !== undefined) headers.Prefer = options.prefer;
    for (let attempt = 0; attempt < 3; attempt++) {
      try {
        const response = await this.fetcher(url, {
          method, headers, ...(body === undefined ? {} : { body }),
          redirect: "manual", signal: options.signal
            ? AbortSignal.any([options.signal, AbortSignal.timeout(REQUEST_TIMEOUT_MS)])
            : AbortSignal.timeout(REQUEST_TIMEOUT_MS),
        });
        if (method === "GET" && [429, 503, 504].includes(response.status) && attempt < 2) {
          const delay = retryDelay(response.headers.get("retry-after"));
          await response.body?.cancel();
          if (delay > MAX_RETRY_WAIT_MS) throw new AppError("THROTTLED", "Microsoft requested a longer wait; retry later.", { retryAfterSeconds: Math.ceil(delay / 1000) });
          await this.sleep(delay);
          continue;
        }
        if (response.status >= 300 && response.status < 400) {
          await response.body?.cancel();
          throw new AppError("UNEXPECTED_REDIRECT", "Graph redirect refused for this endpoint.");
        }
        let bytes: Buffer;
        try {
          bytes = await boundedBody(response, options.maxResponseBytes ?? MAX_JSON_BYTES);
        } catch (error) {
          if (method !== "GET" && response.ok) {
            throw new AppError("WRITE_RESPONSE_UNREADABLE", "The write may have succeeded, but its response could not be read. Inspect account state before retrying.");
          }
          throw error;
        }
        if (!response.ok) {
          throw this.httpError(response, bytes);
        }
        if (response.status === 202) return { accepted: true, deliveryConfirmed: false };
        if (response.status === 204 || bytes.length === 0) return { success: true };
        try { return JSON.parse(bytes.toString("utf8")) as unknown; } catch {
          throw new AppError("INVALID_GRAPH_RESPONSE", "Graph returned invalid JSON.");
        }
      } catch (error) {
        if (error instanceof AppError) throw error;
        throw new AppError("GRAPH_NETWORK_ERROR", method === "GET"
          ? "Graph request failed or timed out."
          : "Write outcome is unknown after a network failure/timeout. Inspect account state before retrying; the write was NOT retried.");
      }
    }
    throw new AppError("GRAPH_RETRY_EXHAUSTED", "Graph retries exhausted.");
  }

  private httpError(response: Response, bytes?: Buffer): AppError {
    const status = response.status;
    const message = status === 401 ? "Access token rejected. Run explicit login again."
      : status === 403 ? "Access denied. Check delegated scopes, consent and personal-account resource availability."
      : status === 404 ? "Resource not found."
      : status === 409 ? "Conflict: resource already exists or was changed."
      : status === 412 ? "Precondition failed: refresh the resource and its eTag."
      : status === 429 ? "Microsoft throttled this operation. Writes are never automatically retried."
      : status >= 500 ? "Microsoft service error. For a write, inspect account state before retrying."
      : "Microsoft Graph rejected the operation. Check the tool parameters.";
    const delay = response.headers.get("retry-after");
    return new AppError(`GRAPH_HTTP_${status}`, message, {
      status,
      ...errorMetadata(response, bytes),
      ...(delay ? { retryAfterSeconds: Math.ceil(retryDelay(delay) / 1000) } : {}),
    });
  }

  async request(path: string, options: Options = {}, query: Record<string, string> = {}): Promise<unknown> {
    const url = this.pathUrl(path, query);
    return scrub(await this.raw(url, options));
  }

  private pathUrl(path: string, query: Record<string, string>): URL {
    if (!path.startsWith("/me/") || path.includes("?") || path.includes("#") || path.includes("\\")) {
      throw new AppError("INVALID_PATH", "Only internally constructed /me resource paths are allowed.");
    }
    const url = graphUrl(`${BASE}${path}`);
    for (const [key, value] of Object.entries(query)) url.searchParams.set(key, value);
    return url;
  }

  async page(path: string, query: Record<string, string>, cursor?: string, cursorContext = "", prefer?: string): Promise<unknown> {
    const initial = this.pathUrl(path, query);
    const queryKey = JSON.stringify([new URLSearchParams(Object.entries(query)
      .filter(([key]) => key !== "$top").sort(([left], [right]) => left.localeCompare(right))).toString(), cursorContext, prefer ?? null]);
    let url = initial;
    const now = Date.now();
    for (const [key, value] of this.cursors) if (value.expires <= now) this.cursors.delete(key);
    if (cursor) {
      const entry = this.cursors.get(cursor);
      if (!entry || entry.expires <= now || entry.path !== initial.pathname || entry.queryKey !== queryKey) {
        throw new AppError("INVALID_CURSOR", "Cursor expired, belongs to another collection/query, or server restarted. Start listing again.");
      }
      url = graphUrl(entry.url);
    }
    const result = await this.raw(url, prefer === undefined ? {} : { prefer });
    if (!record(result) || !Array.isArray(result.value)) throw new AppError("INVALID_GRAPH_RESPONSE", "Expected a Graph collection.");
    let nextCursor: string | undefined;
    if (result["@odata.nextLink"] !== undefined) {
      if (typeof result["@odata.nextLink"] !== "string") throw new AppError("INVALID_GRAPH_RESPONSE", "Invalid Graph nextLink.");
      const next = graphUrl(result["@odata.nextLink"]);
      if (!sameCollectionPath(url, next)) {
        throw new AppError("UNSAFE_NEXT_LINK", "Graph nextLink changed resource collection; refused.");
      }
      if (this.cursors.size >= 200) this.cursors.delete(this.cursors.keys().next().value!);
      nextCursor = randomBytes(24).toString("base64url");
      this.cursors.set(nextCursor, { url: next.href, path: initial.pathname, queryKey, expires: now + 15 * 60_000 });
    }
    return { items: scrub(result.value), ...(nextCursor ? { nextCursor } : {}) };
  }

  async binary(path: string, limit = MAX_LOCAL_FILE_BYTES, signal?: AbortSignal): Promise<Buffer> {
    const url = this.pathUrl(path, {});
    try {
      const response = await this.fetcher(url, {
        headers: {
          Authorization: `Bearer ${await this.auth.getToken()}`,
          Accept: "application/octet-stream",
          "Accept-Encoding": "identity",
        },
        redirect: "manual", signal: signal
          ? AbortSignal.any([signal, AbortSignal.timeout(DOWNLOAD_TIMEOUT_MS)]) : AbortSignal.timeout(DOWNLOAD_TIMEOUT_MS),
      });
      if (response.status !== 200) {
        const bytes = await boundedBody(response, MAX_JSON_BYTES);
        if (!response.ok) throw this.httpError(response, bytes);
        throw new AppError("INVALID_GRAPH_RESPONSE", "Expected a binary Graph response.");
      }
      const bytes = await boundedBody(response, limit);
      const length = response.headers.get("content-length");
      const encoding = response.headers.get("content-encoding")?.trim().toLowerCase();
      // Fetch decodes compressed bodies, whose wire length is not the decoded length.
      if (length !== null && (!encoding || encoding === "identity")) {
        const expected = Number(length);
        if (!/^\d+$/.test(length) || !Number.isSafeInteger(expected)) {
          throw new AppError("INVALID_GRAPH_RESPONSE", "Graph returned an invalid binary Content-Length.");
        }
        if (bytes.length !== expected) {
          throw new AppError("DOWNLOAD_SIZE_MISMATCH", "Graph returned an incomplete binary response. No file was saved.", {
            expected, actual: bytes.length,
          });
        }
      }
      return bytes;
    } catch (error) {
      if (error instanceof AppError) throw error;
      throw new AppError("GRAPH_NETWORK_ERROR", "Graph binary download failed or timed out.");
    }
  }

  async uploadAttachment(
    messagePath: string, name: string, contentType: string, bytes: Buffer, signal?: AbortSignal,
  ): Promise<{ success: true; size: number; id?: string }> {
    if (bytes.length > MAX_LOCAL_FILE_BYTES) throw new AppError("FILE_TOO_LARGE", "Attachment exceeds the 25 MiB limit.");
    if (signal?.aborted) throw new AppError("OPERATION_CANCELLED", "The upload was cancelled before it started.");
    if (bytes.length < 3 * 1024 * 1024) {
      const attachment = await this.request(`${messagePath}/attachments`, {
        method: "POST",
        json: { "@odata.type": "#microsoft.graph.fileAttachment", name, contentType, contentBytes: bytes.toString("base64") },
        maxResponseBytes: MAX_REQUEST_JSON_BYTES,
        ...(signal ? { signal } : {}),
      });
      if (!record(attachment) || typeof attachment.id !== "string" || !attachment.id) {
        throw new AppError("ATTACHMENT_UPLOAD_UNKNOWN", "The attachment may have been added but Graph returned no ID. Inspect the draft before retrying.");
      }
      return { success: true, size: bytes.length, id: attachment.id };
    }
    const session = await this.raw(this.pathUrl(`${messagePath}/attachments/createUploadSession`, {}), {
      method: "POST", json: { AttachmentItem: { attachmentType: "file", name, size: bytes.length, contentType } },
      ...(signal ? { signal } : {}),
    });
    if (!record(session) || typeof session.uploadUrl !== "string") {
      throw new AppError("INVALID_GRAPH_RESPONSE", "Graph did not return an upload session. Check the draft before retrying.");
    }
    let uploadUrl: URL;
    try { uploadUrl = new URL(session.uploadUrl); } catch { throw new AppError("UNSAFE_UPLOAD_URL", "Graph returned an invalid upload URL."); }
    if (uploadUrl.protocol !== "https:" || uploadUrl.hostname !== "outlook.office.com"
      || uploadUrl.username || uploadUrl.password || uploadUrl.port || uploadUrl.hash) {
      throw new AppError("UNSAFE_UPLOAD_URL", "Attachment upload host is not the documented Outlook service; upload refused.");
    }
    const initialRanges = session.nextExpectedRanges ?? session.NextExpectedRanges;
    if (!Array.isArray(initialRanges) || initialRanges.length !== 1
      || !["0", "0-", `0-${bytes.length - 1}`].includes(initialRanges[0])) {
      throw new AppError("ATTACHMENT_UPLOAD_UNKNOWN", "Unexpected initial upload range. Inspect the draft before retrying.");
    }
    const chunkSize = 2 * 1024 * 1024;
    for (let start = 0; start < bytes.length; start += chunkSize) {
      if (signal?.aborted) throw new AppError("ATTACHMENT_UPLOAD_UNKNOWN", "Upload was cancelled. Inspect the draft before retrying.");
      const end = Math.min(start + chunkSize, bytes.length);
      const last = end === bytes.length;
      try {
        const response = await this.fetcher(uploadUrl, {
          method: "PUT",
          headers: {
            "Content-Type": "application/octet-stream",
            "Content-Length": String(end - start),
            "Content-Range": `bytes ${start}-${end - 1}/${bytes.length}`,
          },
          body: new Uint8Array(bytes.subarray(start, end)).buffer,
          redirect: "manual", signal: signal
            ? AbortSignal.any([signal, AbortSignal.timeout(60_000)]) : AbortSignal.timeout(60_000),
        });
        if (last && response.status === 201) {
          await response.body?.cancel();
          return { success: true, size: bytes.length };
        }
        if (!last && response.status === 200) {
          const responseBytes = await boundedBody(response, MAX_JSON_BYTES);
          let part: unknown;
          try { part = JSON.parse(responseBytes.toString("utf8")) as unknown; } catch { part = undefined; }
          const ranges = record(part) ? (part.nextExpectedRanges ?? part.NextExpectedRanges) : undefined;
          if (Array.isArray(ranges) && ranges.length === 1 && typeof ranges[0] === "string"
            && [String(end), `${end}-`, `${end}-${bytes.length - 1}`].includes(ranges[0])) continue;
        } else {
          await response.body?.cancel();
        }
        throw new AppError("ATTACHMENT_UPLOAD_UNKNOWN", "Upload was not confirmed. Inspect the draft before retrying; no chunk was automatically retried.");
      } catch (error) {
        if (error instanceof AppError) throw error;
        throw new AppError("ATTACHMENT_UPLOAD_UNKNOWN", "Upload failed or timed out. Inspect the draft before retrying; no chunk was automatically retried.");
      }
    }
    throw new AppError("ATTACHMENT_UPLOAD_UNKNOWN", "Upload completion was not confirmed. Inspect the draft before retrying.");
  }

  async uploadOneDrive(
    parentPath: string, name: string, source: UploadSource, signal?: AbortSignal,
  ): Promise<{ id: string; name: string; size: number; sha256: string }> {
    if (!validLocalFilename(name)) throw new AppError("INVALID_FILENAME", "Use a single safe OneDrive filename.");
    if (!Number.isSafeInteger(source.size) || source.size < 0) {
      throw new AppError("FILE_SIZE_UNSUPPORTED", "The file size cannot be represented safely by the upload protocol.");
    }
    if (signal?.aborted) throw new AppError("OPERATION_CANCELLED", "The upload was cancelled before it started.");
    await source.verify();
    const hash = createHash("sha256");
    const result = (value: unknown) => {
      if (!record(value) || typeof value.id !== "string" || !value.id || value.name !== name
        || value.size !== source.size || !record(value.file)) {
        throw new AppError("ONEDRIVE_UPLOAD_UNKNOWN", "The upload may have completed, but OneDrive returned unexpected file metadata. Inspect the destination before retrying.");
      }
      return { id: value.id, name, size: source.size, sha256: hash.digest("hex") };
    };
    if (source.size === 0) {
      const created = await this.raw(this.pathUrl(`${parentPath}/children`, {}), {
        method: "POST", json: { name, file: {}, "@microsoft.graph.conflictBehavior": "fail" },
        ...(signal ? { signal } : {}),
      });
      try { await source.verify(); } catch {
        throw new AppError("ONEDRIVE_UPLOAD_UNKNOWN", "An empty file was created, but the local source changed. Inspect the destination before retrying.");
      }
      return result(created);
    }

    const session = await this.raw(this.pathUrl(`${parentPath}:/${encodeURIComponent(name)}:/createUploadSession`, {}), {
      method: "POST", json: { item: { "@microsoft.graph.conflictBehavior": "fail", name } },
      ...(signal ? { signal } : {}),
    });
    if (!record(session) || typeof session.uploadUrl !== "string") {
      throw new AppError("ONEDRIVE_UPLOAD_UNKNOWN", "OneDrive did not provide a usable upload session. Inspect the destination before retrying.");
    }
    const target = oneDriveUploadUrl(session.uploadUrl);
    let finalSent = false;
    let completed = false;
    try {
      if (!Array.isArray(session.nextExpectedRanges) || session.nextExpectedRanges.length !== 1
        || !["0-", `0-${source.size - 1}`].includes(session.nextExpectedRanges[0])) {
        throw new AppError("ONEDRIVE_UPLOAD_FAILED", "OneDrive returned an unexpected initial upload range.");
      }
      for (let start = 0; start < source.size;) {
        if (signal?.aborted) throw new AppError("OPERATION_CANCELLED", "The upload was cancelled.");
        const length = Math.min(UPLOAD_FRAGMENT_BYTES, source.size - start);
        await source.verify();
        const bytes = await source.readChunk(start, length, signal);
        if (bytes.length !== length) throw new AppError("LOCAL_FILE_CHANGED", "The source did not return the expected upload bytes.");
        await source.verify();
        hash.update(bytes);
        const end = start + length;
        const last = end === source.size;
        finalSent = last;
        let response: Response;
        try {
          response = await this.fetcher(target, {
            method: "PUT",
            headers: {
              "Content-Type": "application/octet-stream",
              "Content-Length": String(length),
              "Content-Range": `bytes ${start}-${end - 1}/${source.size}`,
            },
            body: new Uint8Array(bytes).buffer,
            redirect: "manual", signal: signal
              ? AbortSignal.any([signal, AbortSignal.timeout(120_000)]) : AbortSignal.timeout(120_000),
          });
        } catch {
          throw new AppError("ONEDRIVE_UPLOAD_UNKNOWN", "The upload request failed or timed out. Inspect the destination before retrying; no fragment was retried.");
        }
        if (last && (response.status === 200 || response.status === 201)) {
          completed = true;
          let value: unknown;
          try { value = JSON.parse((await boundedBody(response, MAX_JSON_BYTES)).toString("utf8")) as unknown; } catch {
            throw new AppError("ONEDRIVE_UPLOAD_UNKNOWN", "The upload may have completed, but its response could not be read. Inspect the destination before retrying.");
          }
          try { await source.verify(); } catch {
            throw new AppError("ONEDRIVE_UPLOAD_UNKNOWN", "The upload completed, but the source changed. Inspect the destination before retrying.");
          }
          return result(value);
        }
        if (!last && response.status === 202) {
          let part: unknown;
          try { part = JSON.parse((await boundedBody(response, MAX_JSON_BYTES)).toString("utf8")) as unknown; } catch {
            throw new AppError("ONEDRIVE_UPLOAD_FAILED", "OneDrive returned an invalid upload progress response.");
          }
          const ranges = record(part) ? part.nextExpectedRanges : undefined;
          if (Array.isArray(ranges) && ranges.length === 1
            && [`${end}-`, `${end}-${source.size - 1}`].includes(ranges[0])) {
            start = end;
            continue;
          }
          throw new AppError("ONEDRIVE_UPLOAD_FAILED", "OneDrive returned an unexpected next upload range.");
        }
        await response.body?.cancel();
        if (response.status === 409 || response.status === 412) {
          throw new AppError("ONEDRIVE_NAME_CONFLICT", "The destination already exists or changed. It was not overwritten.");
        }
        throw new AppError("ONEDRIVE_UPLOAD_UNKNOWN", "OneDrive did not confirm the upload. Inspect the destination before retrying; no fragment was retried.");
      }
      throw new AppError("ONEDRIVE_UPLOAD_UNKNOWN", "OneDrive did not confirm the upload. Inspect the destination before retrying.");
    } catch (error) {
      if (!completed) {
        let cancelled = false;
        try {
          const response = await this.fetcher(target, {
            method: "DELETE", redirect: "manual", signal: AbortSignal.timeout(30_000),
          });
          cancelled = response.status === 200 || response.status === 202 || response.status === 204;
          await response.body?.cancel();
        } catch {
          cancelled = false;
        }
        if (!cancelled || (finalSent && !(error instanceof AppError && error.code === "ONEDRIVE_NAME_CONFLICT"))) {
          throw new AppError("ONEDRIVE_UPLOAD_UNKNOWN", "The upload may have completed or its session could not be cancelled. Inspect the destination before retrying.");
        }
      }
      if (error instanceof AppError) throw error;
      throw new AppError("ONEDRIVE_UPLOAD_UNKNOWN", "The upload failed unexpectedly. Inspect the destination before retrying.");
    }
  }

  async downloadBytes(itemPath: string, limit = MAX_LOCAL_FILE_BYTES, signal?: AbortSignal): Promise<{ id: unknown; name: unknown; bytes: Buffer }> {
    const metadata = await this.raw(this.pathUrl(itemPath, { $select: "id,name,size,file" }), signal ? { signal } : {});
    if (!record(metadata) || !record(metadata.file) || typeof metadata.size !== "number" || metadata.size < 0) {
      throw new AppError("NOT_A_FILE", "This item is not a downloadable regular file.");
    }
    if (metadata.size > limit) throw new AppError("FILE_TOO_LARGE", `File exceeds the ${limit} byte download limit.`);
    try {
      const response = await this.fetcher(this.pathUrl(`${itemPath}/content`, {}), {
        headers: { Authorization: `Bearer ${await this.auth.getToken()}` },
        redirect: "manual", signal: signal
          ? AbortSignal.any([signal, AbortSignal.timeout(DOWNLOAD_TIMEOUT_MS)]) : AbortSignal.timeout(DOWNLOAD_TIMEOUT_MS),
      });
      if (response.status !== 302) {
        const bytes = await boundedBody(response, MAX_JSON_BYTES);
        if (!response.ok) throw this.httpError(response, bytes);
        throw new AppError("INVALID_DOWNLOAD_RESPONSE", "Expected OneDrive's documented 302 redirect.");
      }
      const location = response.headers.get("location") ?? "";
      await response.body?.cancel();
      const target = downloadUrl(location);
      // Never forward the bearer token; refuse subsequent redirects as well.
      const file = await this.fetcher(target, {
        redirect: "manual", signal: signal
          ? AbortSignal.any([signal, AbortSignal.timeout(DOWNLOAD_TIMEOUT_MS)]) : AbortSignal.timeout(DOWNLOAD_TIMEOUT_MS),
      });
      if (file.status !== 200) {
        await file.body?.cancel();
        throw new AppError("DOWNLOAD_FAILED", "OneDrive download failed or redirected again; request refused.");
      }
      const bytes = await boundedBody(file, limit);
      if (bytes.length !== metadata.size) {
        throw new AppError("DOWNLOAD_SIZE_MISMATCH", "OneDrive returned an incomplete or changed file. No file was saved.", {
          expected: metadata.size, actual: bytes.length,
        });
      }
      return { id: metadata.id, name: metadata.name, bytes };
    } catch (error) {
      if (error instanceof AppError) throw error;
      throw new AppError("DOWNLOAD_NETWORK_ERROR", "OneDrive download failed or timed out.");
    }
  }

  async download(itemPath: string): Promise<unknown> {
    const { id, name, bytes } = await this.downloadBytes(itemPath, MAX_FILE_BYTES);
    return { id, name, size: bytes.length, contentBase64: bytes.toString("base64") };
  }

  async downloadSharedOneDrive(input: string, signal?: AbortSignal): Promise<Buffer> {
    let share: URL;
    try { share = new URL(input); } catch { throw new AppError("INVALID_SHARE_LINK", "Expected a valid OneDrive sharing URL."); }
    if (share.protocol !== "https:" || !["1drv.ms", "onedrive.live.com"].includes(share.hostname)
      || share.username || share.password || share.hash || share.port) {
      throw new AppError("INVALID_SHARE_LINK", "Only personal OneDrive sharing URLs on 1drv.ms or onedrive.live.com are supported.");
    }
    const token = `u!${Buffer.from(share.href, "utf8").toString("base64url")}`;
    const url = graphUrl(`${BASE}/shares/${token}/driveItem`);
    // Graph can omit the download URL instance annotation when $select is used.
    const metadata = await this.raw(url, { prefer: "redeemSharingLinkIfNecessary", ...(signal ? { signal } : {}) });
    if (!record(metadata) || !record(metadata.file) || typeof metadata.size !== "number" || metadata.size < 0
      || typeof metadata["@microsoft.graph.downloadUrl"] !== "string") {
      throw new AppError("SHARED_FILE_UNAVAILABLE", "The OneDrive link did not resolve to an accessible regular file.");
    }
    if (metadata.size > MAX_LOCAL_FILE_BYTES) throw new AppError("FILE_TOO_LARGE", "Shared file exceeds the 25 MiB limit.");
    const target = downloadUrl(metadata["@microsoft.graph.downloadUrl"]);
    try {
      const response = await this.fetcher(target, { redirect: "manual", signal: signal
        ? AbortSignal.any([signal, AbortSignal.timeout(DOWNLOAD_TIMEOUT_MS)]) : AbortSignal.timeout(DOWNLOAD_TIMEOUT_MS) });
      if (response.status !== 200) {
        await response.body?.cancel();
        throw new AppError("DOWNLOAD_FAILED", "OneDrive shared download failed or redirected; request refused.");
      }
      const bytes = await boundedBody(response, MAX_LOCAL_FILE_BYTES);
      if (bytes.length !== metadata.size) {
        throw new AppError("DOWNLOAD_SIZE_MISMATCH", "OneDrive returned an incomplete or changed file. No file was saved.", {
          expected: metadata.size, actual: bytes.length,
        });
      }
      return bytes;
    } catch (error) {
      if (error instanceof AppError) throw error;
      throw new AppError("DOWNLOAD_NETWORK_ERROR", "OneDrive shared download failed or timed out.");
    }
  }
}
