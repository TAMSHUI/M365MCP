import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import type { RequestHandlerExtra } from "@modelcontextprotocol/sdk/shared/protocol.js";
import type { ServerNotification, ServerRequest } from "@modelcontextprotocol/sdk/types.js";
import { AppError } from "./errors.js";

export type ToolExtra = RequestHandlerExtra<ServerRequest, ServerNotification>;

export function requireApprovalSupport(server: McpServer): void {
  if (!server.server.getClientCapabilities()?.elicitation?.form) {
    throw new AppError("HUMAN_APPROVAL_UNAVAILABLE", "This MCP client does not support form elicitation. The operation requires a real user confirmation and was not performed.");
  }
}

export async function humanApproval(server: McpServer, extra: ToolExtra, message: string): Promise<void> {
  requireApprovalSupport(server);
  let result;
  try {
    result = await server.server.elicitInput({
      mode: "form",
      message,
      requestedSchema: {
        type: "object",
        properties: { approve: { type: "boolean", title: "Approve this operation" } },
        required: ["approve"],
      },
    }, { relatedRequestId: extra.requestId, signal: extra.signal, timeout: 120_000 });
  } catch {
    throw new AppError("HUMAN_APPROVAL_FAILED", "User confirmation failed, was cancelled, or timed out. The operation was not performed.");
  }
  if (result.action !== "accept" || result.content?.approve !== true) {
    throw new AppError("HUMAN_APPROVAL_DECLINED", "The operation was not approved and was not performed.");
  }
}
