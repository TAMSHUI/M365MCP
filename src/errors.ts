export class AppError extends Error {
  constructor(
    public readonly code: string,
    message: string,
    public readonly details?: Record<string, unknown>,
  ) {
    super(message);
    this.name = "AppError";
  }
}

export function publicError(error: unknown): Record<string, unknown> {
  if (error instanceof AppError) {
    return { code: error.code, message: error.message, ...error.details };
  }
  // SDK/network exceptions may include tokens, request bodies or signed URLs.
  return {
    code: "INTERNAL_ERROR",
    message: "Operation failed. Check configuration, system secure storage and network; no sensitive exception was logged.",
  };
}
