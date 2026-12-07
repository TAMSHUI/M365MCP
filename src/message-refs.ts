import { randomBytes } from "node:crypto";
import { AppError } from "./errors.js";

export const MESSAGE_REF_PATTERN = /^mref:[A-Za-z0-9_-]{22}$/;
const REF_TTL_MS = 15 * 60_000;
const MAX_REFERENCES = 2000;

export class MessageReferences {
  private readonly references = new Map<string, { id: string; expires: number }>();

  constructor(private readonly now: () => number = Date.now) {}

  create(id: string): string {
    const now = this.now();
    for (const [ref, entry] of this.references) {
      if (entry.expires <= now) this.references.delete(ref);
    }
    if (this.references.size >= MAX_REFERENCES) {
      const oldest = this.references.keys().next().value;
      if (oldest) this.references.delete(oldest);
    }
    let ref: string;
    do {
      ref = `mref:${randomBytes(16).toString("base64url")}`;
    } while (this.references.has(ref));
    this.references.set(ref, { id, expires: now + REF_TTL_MS });
    return ref;
  }

  resolve(value: string): string {
    if (!value.startsWith("mref:")) return value;
    const entry = this.references.get(value);
    if (!entry || entry.expires <= this.now()) {
      this.references.delete(value);
      throw new AppError("INVALID_MESSAGE_REFERENCE", "Message reference is unknown or expired. List the messages again and use the new messageRef.");
    }
    return entry.id;
  }
}
