import { lookup } from "node:dns/promises";
import { request } from "node:https";
import { isIP } from "node:net";
import type { IncomingMessage } from "node:http";
import ipaddr from "ipaddr.js";
import { AppError } from "./errors.js";
import { MAX_LOCAL_FILE_BYTES } from "./local-files.js";

const MAX_REDIRECTS = 5;
const DOWNLOAD_TIMEOUT_MS = 120_000;
const CONNECT_TIMEOUT_MS = 10_000;
type Address = { address: string; family: 4 | 6 };
type Dependencies = {
  resolve: (hostname: string) => Promise<{ address: string; family: number }[]>;
  get: (url: URL, address: Address, signal: AbortSignal, connected: () => void) => Promise<IncomingMessage>;
};
type DownloadPolicy = { allowNonPublic?: boolean };

export function externalUrl(value: string, allowNonPublic = false): URL {
  let url: URL;
  try { url = new URL(value); } catch { throw new AppError("UNSAFE_EXTERNAL_URL", "Expected an absolute HTTPS download URL."); }
  if (url.protocol !== "https:" || url.username || url.password || url.hash) {
    throw new AppError("UNSAFE_EXTERNAL_URL", "Only HTTPS URLs without credentials or fragments are allowed.");
  }
  if (!allowNonPublic && (isIP(url.hostname.replace(/^\[|\]$/g, "")) !== 0
    || !url.hostname.includes(".")
    || /(?:^|\.)(?:localhost|local|internal|onion|invalid|test|example)$/i.test(url.hostname))) {
    throw new AppError("UNSAFE_EXTERNAL_URL", "Only public HTTPS domain URLs without credentials or fragments are allowed.");
  }
  return url;
}

function validatedAddresses(addresses: { address: string; family: number }[], allowNonPublic: boolean): Address[] {
  if (!addresses.length) throw new AppError("EXTERNAL_DNS_FAILED", "The download hostname did not resolve.");
  return addresses.map(({ address, family }) => {
    if ((family !== 4 && family !== 6) || address.includes("%") || !ipaddr.isValid(address)) {
      throw new AppError("UNSAFE_EXTERNAL_ADDRESS", "The download hostname resolved to an invalid address.");
    }
    const parsed = ipaddr.parse(address);
    if (parsed.kind() !== (family === 4 ? "ipv4" : "ipv6")
      || (!allowNonPublic && (parsed.range() !== "unicast"
        || (parsed.kind() === "ipv6" && !parsed.match(ipaddr.IPv6.parse("2000::"), 3))))) {
      throw new AppError("UNSAFE_EXTERNAL_ADDRESS", "The download hostname resolved to a non-public or special-purpose address.");
    }
    return { address, family };
  });
}

export function publicAddresses(addresses: { address: string; family: number }[]): Address[] {
  return validatedAddresses(addresses, false);
}

async function getPinned(url: URL, address: Address, signal: AbortSignal, connected: () => void): Promise<IncomingMessage> {
  return new Promise((resolve, reject) => {
    const req = request(url, {
      method: "GET",
      headers: { Accept: "application/octet-stream, */*;q=0.8", "Accept-Encoding": "identity", "User-Agent": "M365-Personal-MCP/0.2" },
      signal,
      agent: false,
      family: address.family,
      lookup: (_hostname, _options, callback) => callback(null, address.address, address.family),
    }, resolve);
    req.once("socket", (socket) => socket.once("secureConnect", connected));
    req.once("error", reject);
    req.end();
  });
}

async function getReachable(
  url: URL, addresses: Address[], signal: AbortSignal, get: Dependencies["get"],
): Promise<IncomingMessage> {
  for (const [index, address] of addresses.entries()) {
    if (signal.aborted) throw new Error("Download cancelled or timed out.");
    const attempt = new AbortController();
    const timer = setTimeout(() => attempt.abort(), CONNECT_TIMEOUT_MS);
    timer.unref();
    let connected = false;
    try {
      return await get(url, address, AbortSignal.any([signal, attempt.signal]), () => {
        connected = true;
        clearTimeout(timer);
      });
    } catch (error) {
      if (signal.aborted || connected || index === addresses.length - 1) throw error;
    } finally {
      clearTimeout(timer);
    }
  }
  throw new AppError("EXTERNAL_DNS_FAILED", "The download hostname did not resolve.");
}

export async function downloadExternal(
  input: string,
  approveOrigin: (origin: string) => Promise<void>,
  dependencies: Dependencies = {
    resolve: (hostname) => lookup(hostname, { all: true, verbatim: true }),
    get: getPinned,
  },
  cancel?: AbortSignal,
  policy: DownloadPolicy = {},
): Promise<Buffer> {
  const allowNonPublic = policy.allowNonPublic === true;
  let url = externalUrl(input, allowNonPublic);
  let approvedOrigin: string | undefined;
  for (let hop = 0; hop <= MAX_REDIRECTS; hop++) {
    if (url.origin !== approvedOrigin) {
      await approveOrigin(url.origin);
      approvedOrigin = url.origin;
    }
    if (cancel?.aborted) throw new AppError("OPERATION_CANCELLED", "The download was cancelled.");
    const timeout = AbortSignal.timeout(DOWNLOAD_TIMEOUT_MS);
    const signal = cancel ? AbortSignal.any([timeout, cancel]) : timeout;
    let response: IncomingMessage;
    try {
      const hostname = url.hostname.replace(/^\[|\]$/g, "");
      const family = isIP(hostname);
      const resolution = family ? Promise.resolve([{ address: hostname, family }]) : dependencies.resolve(hostname);
      const addresses = validatedAddresses(await Promise.race([
        resolution,
        new Promise<never>((_, reject) => signal.addEventListener("abort", () => reject(new Error("DNS timeout")), { once: true })),
      ]), allowNonPublic);
      response = await getReachable(url, addresses, signal, dependencies.get);
    } catch (error) {
      if (error instanceof AppError) throw error;
      if (cancel?.aborted) throw new AppError("OPERATION_CANCELLED", "The download was cancelled.");
      throw new AppError("EXTERNAL_DOWNLOAD_FAILED", "Could not resolve or reach the approved HTTPS host. Check the network and any remaining proxy or DNS settings.");
    }
    const status = response.statusCode ?? 0;
    if ([301, 302, 303, 307, 308].includes(status)) {
      const location = response.headers.location;
      response.destroy();
      if (!location || hop === MAX_REDIRECTS) throw new AppError("EXTERNAL_REDIRECT_FAILED", "Missing redirect target or too many redirects.");
      try { url = externalUrl(new URL(location, url).href, allowNonPublic); } catch (error) {
        if (error instanceof AppError) throw error;
        throw new AppError("EXTERNAL_REDIRECT_FAILED", "The redirect target is invalid.");
      }
      continue;
    }
    if (status !== 200) {
      response.destroy();
      throw new AppError("EXTERNAL_HTTP_ERROR", "The approved site did not return a file.", { status });
    }
    const encoding = response.headers["content-encoding"];
    if (encoding && encoding.trim().toLowerCase() !== "identity") {
      response.destroy();
      throw new AppError("UNSUPPORTED_CONTENT_ENCODING", "The site returned an encoded HTTP response instead of direct file bytes.");
    }
    const type = String(response.headers["content-type"] ?? "").split(";")[0]?.trim().toLowerCase();
    if (type === "text/html" || type === "application/xhtml+xml") {
      response.destroy();
      throw new AppError("EXTERNAL_LANDING_PAGE", "The URL returned an HTML page, not a direct file download. Login, JavaScript and provider-specific share pages are not supported.");
    }
    const length = response.headers["content-length"];
    if (length && (!/^\d+$/.test(length) || !Number.isSafeInteger(Number(length)))) {
      response.destroy();
      throw new AppError("INVALID_EXTERNAL_RESPONSE", "The site returned an invalid file length.");
    }
    if (length && Number(length) > MAX_LOCAL_FILE_BYTES) {
      response.destroy();
      throw new AppError("FILE_TOO_LARGE", "Download exceeds the 25 MiB limit.");
    }
    const chunks: Buffer[] = [];
    let total = 0;
    try {
      for await (const chunk of response) {
        const bytes = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
        total += bytes.length;
        if (total > MAX_LOCAL_FILE_BYTES) {
          response.destroy();
          throw new AppError("FILE_TOO_LARGE", "Download exceeds the 25 MiB limit.");
        }
        chunks.push(bytes);
      }
    } catch (error) {
      if (error instanceof AppError) throw error;
      if (cancel?.aborted) throw new AppError("OPERATION_CANCELLED", "The download was cancelled.");
      throw new AppError("EXTERNAL_DOWNLOAD_FAILED", "The approved download failed or timed out.");
    }
    const content = Buffer.concat(chunks, total);
    if (length && total !== Number(length)) {
      throw new AppError("DOWNLOAD_SIZE_MISMATCH", "The site returned an incomplete file. No file was saved.", {
        expected: Number(length), actual: total,
      });
    }
    const prefix = content.subarray(0, 256).toString("utf8").trimStart().toLowerCase();
    if (prefix.startsWith("<!doctype html") || prefix.startsWith("<html")) {
      throw new AppError("EXTERNAL_LANDING_PAGE", "The URL returned an HTML page, not a direct file download.");
    }
    return content;
  }
  throw new AppError("EXTERNAL_REDIRECT_FAILED", "Too many redirects.");
}
