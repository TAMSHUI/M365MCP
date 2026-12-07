import { randomBytes } from "node:crypto";
import { AppError } from "./errors.js";

export const ATTACHMENT_REF_PATTERN = /^aref:[A-Za-z0-9_-]{22}$/;

export class AttachmentReferences {
  private readonly references = new Map<string, { messageId: string; attachmentId: string; expires: number }>();

  constructor(private readonly now: () => number = Date.now) {}

  create(messageId: string, attachmentId: string): string {
    const now = this.now();
    for (const [ref, entry] of this.references) if (entry.expires <= now) this.references.delete(ref);
    if (this.references.size >= 2000) this.references.delete(this.references.keys().next().value!);
    let ref: string;
    do { ref = `aref:${randomBytes(16).toString("base64url")}`; } while (this.references.has(ref));
    this.references.set(ref, { messageId, attachmentId, expires: now + 15 * 60_000 });
    return ref;
  }

  resolve(messageId: string, value: string): string {
    if (!value.startsWith("aref:")) return value;
    const entry = this.references.get(value);
    if (!entry || entry.expires <= this.now()) {
      this.references.delete(value);
      throw new AppError("INVALID_ATTACHMENT_REFERENCE", "Attachment reference expired or is unknown. List this message's attachments again.");
    }
    if (entry.messageId !== messageId) {
      throw new AppError("INVALID_ATTACHMENT_REFERENCE", "The attachment reference belongs to a different message.");
    }
    return entry.attachmentId;
  }
}
