export const CORRELATION_FIELD = "personal-gateway/call-correlation";

const validCorrelation = (value) =>
  typeof value === "string" && /^[A-Za-z0-9_-]{20,128}$/.test(value);

const validRequestId = (value) =>
  (typeof value === "string" && value.length > 0 && value.length <= 128)
  || (typeof value === "number" && Number.isSafeInteger(value));

export class CorrelatingTransport {
  #transport;
  #active = new Map();
  #seen = new Set();
  #maximum;
  #closed = false;
  #closePromise;
  #notified = false;

  constructor(transport, { maximumRequests = 65536 } = {}) {
    if (!Number.isSafeInteger(maximumRequests) || maximumRequests < 1) {
      throw new TypeError("Invalid request limit");
    }
    this.#transport = transport;
    this.#maximum = maximumRequests;
  }

  get sessionId() {
    return this.#transport.sessionId;
  }

  setProtocolVersion(version) {
    this.#transport.setProtocolVersion?.(version);
  }

  async start() {
    this.#transport.onmessage = (message, extra) => this.#receive(message, extra);
    this.#transport.onerror = (error) => this.onerror?.(error);
    this.#transport.onclose = () => {
      this.#closed = true;
      this.#active.clear();
      if (!this.#notified) {
        this.#notified = true;
        this.onclose?.();
      }
    };
    await this.#transport.start();
  }

  #receive(message, extra) {
    if (this.#closed) return;
    if (message.method === "tools/call") {
      const id = message.id;
      const correlation = message.params?._meta?.[CORRELATION_FIELD];
      if (
        !validRequestId(id) || !validCorrelation(correlation)
        || this.#seen.has(id) || this.#seen.size >= this.#maximum
      ) {
        this.onerror?.(new Error("Unsafe or duplicate backend tool request"));
        void this.close().catch((error) => this.onerror?.(error));
        return;
      }
      this.#seen.add(id);
      this.#active.set(id, correlation);
    } else if (message.method === "notifications/cancelled") {
      this.#active.delete(message.params?.requestId);
    }
    this.onmessage?.(message, extra);
  }

  async send(message, options) {
    if (this.#closed) throw new Error("Backend transport is closed");
    if (message.method === "elicitation/create") {
      const correlation = this.#active.get(options?.relatedRequestId);
      const metadata = message.params?._meta;
      if (
        !validCorrelation(correlation)
        || (metadata !== undefined && (
          !metadata || typeof metadata !== "object" || Array.isArray(metadata)
          || (Object.hasOwn(metadata, CORRELATION_FIELD)
            && metadata[CORRELATION_FIELD] !== correlation)
        ))
      ) {
        throw new Error("Backend confirmation lacks its originating request");
      }
      return this.#transport.send({
        ...message,
        params: {
          ...message.params,
          _meta: { ...metadata, [CORRELATION_FIELD]: correlation },
        },
      }, options);
    }
    if (
      message.method === undefined && validRequestId(message.id)
      && (Object.hasOwn(message, "result") || Object.hasOwn(message, "error"))
    ) {
      this.#active.delete(message.id);
    }
    return this.#transport.send(message, options);
  }

  async close() {
    if (!this.#closePromise) {
      this.#closed = true;
      this.#active.clear();
      this.#closePromise = this.#transport.close();
    }
    await this.#closePromise;
  }
}
