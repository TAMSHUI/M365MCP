import { randomBytes } from "node:crypto";
import { AppError } from "./errors.js";

const MAX_PAGES = 10;
const MAX_CURSORS = 200;
const MAX_CURSOR_BYTES = 8 * 1024 * 1024;
const MAX_CACHE_BYTES = 16 * 1024 * 1024;
const CURSOR_TTL_MS = 15 * 60_000;

interface SearchCursor {
  key: string;
  pending: unknown[];
  next?: string;
  expires: number;
  bytes: number;
}

export class FilteredSearch {
  private readonly cursors = new Map<string, SearchCursor>();
  private cachedBytes = 0;

  private delete(cursor: string): void {
    const entry = this.cursors.get(cursor);
    if (entry) {
      this.cachedBytes -= entry.bytes;
      this.cursors.delete(cursor);
    }
  }

  async page(
    key: string, pageSize: number, cursor: string | undefined,
    fetchPage: (cursor?: string) => Promise<unknown>, matches: (item: unknown) => boolean,
  ): Promise<{ items: unknown[]; nextCursor?: string }> {
    const now = Date.now();
    for (const [name, entry] of this.cursors) if (entry.expires <= now) this.delete(name);
    let pending: unknown[] = [];
    let next: string | undefined;
    let first = cursor === undefined;
    if (cursor !== undefined) {
      const entry = this.cursors.get(cursor);
      if (!entry || entry.key !== key) {
        throw new AppError("INVALID_CURSOR", "Cursor expired, belongs to another search, or server restarted. Start searching again.");
      }
      pending = [...entry.pending];
      next = entry.next;
    }

    let pages = 0;
    while (pending.length < pageSize && pages < MAX_PAGES && (first || next !== undefined)) {
      const page = await fetchPage(next);
      if (!page || typeof page !== "object" || !("items" in page) || !Array.isArray(page.items)
        || ("nextCursor" in page && (typeof page.nextCursor !== "string"
          || !/^[A-Za-z0-9_-]{32}$/.test(page.nextCursor)))) {
        throw new AppError("INVALID_GRAPH_RESPONSE", "Expected a paginated search collection.");
      }
      pending.push(...page.items.filter(matches));
      next = "nextCursor" in page && typeof page.nextCursor === "string" ? page.nextCursor : undefined;
      first = false;
      pages++;
    }
    const items = pending.slice(0, pageSize);
    const remaining = pending.slice(pageSize);
    if (!remaining.length && next === undefined) return { items };
    const bytes = Buffer.byteLength(JSON.stringify(remaining));
    if (bytes > MAX_CURSOR_BYTES) {
      throw new AppError("SEARCH_RESULT_TOO_LARGE", "Search results exceed the bounded cursor cache. Reduce the page size or narrow the search.");
    }
    while (this.cursors.size >= MAX_CURSORS || this.cachedBytes + bytes > MAX_CACHE_BYTES) {
      const oldest = this.cursors.keys().next().value;
      if (oldest === undefined) break;
      this.delete(oldest);
    }
    let handle: string;
    do { handle = randomBytes(24).toString("base64url"); } while (this.cursors.has(handle));
    this.cursors.set(handle, {
      key, pending: remaining, ...(next === undefined ? {} : { next }),
      expires: Date.now() + CURSOR_TTL_MS, bytes,
    });
    this.cachedBytes += bytes;
    return { items, nextCursor: handle };
  }
}
