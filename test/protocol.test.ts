import assert from "node:assert/strict";
import { test } from "node:test";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import { Auth } from "../src/auth.js";
import { loadConfig, scopesFor, type Config } from "../src/config.js";
import { Graph, MAX_FILE_BYTES } from "../src/graph.js";
import { createMcpServer } from "../src/tools.js";

const readonly: Config = { allowWrite: false, allowExternalSend: false };
const writable: Config = { allowWrite: true, allowExternalSend: true };
const auth = { getToken: async () => "mock-token" };
const sampleMail = { subject: "Example", bodyText: "Text", to: ["someone@example.com"], confirm: true };
function text(result: { content?: unknown }): string {
  assert.ok(Array.isArray(result.content));
  const part = result.content[0];
  assert.equal(part.type, "text");
  return part.text;
}
async function connected(config: Config, graph: Graph) {
  const server = createMcpServer(config, graph);
  const client = new Client({ name: "test-client", version: "1.0.0" });
  const [a, b] = InMemoryTransport.createLinkedPair();
  await server.connect(a);
  await client.connect(b);
  return { client, close: async () => { await client.close(); await server.close(); } };
}

test("official SDK discovers all 50 tools with accurate effect annotations", async () => {
  const { client, close } = await connected(readonly, new Graph(auth));
  try {
    const { tools } = await client.listTools();
    assert.equal(tools.length, 50);
    assert.equal(new Set(tools.map((tool) => tool.name)).size, 50);
    for (const tool of tools) {
      assert.equal(tool.annotations?.openWorldHint, true);
      assert.equal(tool.inputSchema.additionalProperties, false);
    }
    assert.equal(tools.find((tool) => tool.name === "mail_list_messages")?.annotations?.readOnlyHint, true);
    assert.equal(tools.find((tool) => tool.name === "mail_send_message")?.annotations?.readOnlyHint, false);
    assert.equal(tools.find((tool) => tool.name === "mail_send_message")?.annotations?.idempotentHint, false);
    assert.equal(tools.find((tool) => tool.name === "calendar_delete_event")?.annotations?.destructiveHint, true);
    assert.equal(tools.find((tool) => tool.name === "onedrive_put_file")?.annotations?.destructiveHint, true);
    assert.equal(tools.find((tool) => tool.name === "mail_create_draft")?.annotations?.destructiveHint, false);
  } finally { await close(); }
});

test("missing authorization is a tool error, not browser interaction or fake success", async () => {
  const { client, close } = await connected(readonly, new Graph(new Auth(readonly)));
  try {
    const result = await client.callTool({ name: "mail_list_messages", arguments: {} });
    assert.equal(result.isError, true);
    assert.match(text(result), /AUTH_REQUIRED/);
  } finally { await close(); }
});

test("all writes require server enablement, not just model-provided confirm", async () => {
  let calls = 0;
  const graph = new Graph(auth, async () => { calls++; return new Response("{}"); });
  const { client, close } = await connected(readonly, graph);
  try {
    for (const [name, args] of [
      ["mail_create_draft", sampleMail],
      ["contacts_delete", { contactId: "one", confirm: true }],
      ["onedrive_put_file", { name: "x", contentBase64: "", confirm: true }],
      ["calendar_delete_event", { eventId: "one", confirm: true }],
    ] as const) {
      const result = await client.callTool({ name, arguments: args });
      assert.equal(result.isError, true);
      assert.match(text(result), /WRITE_DISABLED/);
    }
    assert.equal(calls, 0);
  } finally { await close(); }
});

test("mail send and every calendar mutation need separate external-send enablement", async () => {
  let calls = 0;
  const { client, close } = await connected({ ...writable, allowExternalSend: false },
    new Graph(auth, async () => { calls++; return new Response("{}"); }));
  try {
    for (const [name, args] of [
      ["mail_send_message", sampleMail],
      ["calendar_create_event", { subject: "Event", start: "2026-11-05T10:00:00Z", end: "2026-11-05T11:00:00Z", confirm: true }],
      ["calendar_update_event", { eventId: "one", subject: "Changed", confirm: true }],
      ["calendar_delete_event", { eventId: "one", confirm: true }],
    ] as const) {
      const result = await client.callTool({ name, arguments: args });
      assert.equal(result.isError, true);
      assert.match(text(result), /EXTERNAL_SEND_DISABLED/);
    }
    assert.equal(calls, 0);
  } finally { await close(); }
});

test("strict schemas reject missing acknowledgement, URL IDs, traversal, invalid names/base64 and oversized uploads", async () => {
  let calls = 0;
  const { client, close } = await connected(writable, new Graph(auth, async () => { calls++; return new Response("{}"); }));
  try {
    const cases: [string, Record<string, unknown>][] = [
      ["contacts_delete", { contactId: "one" }],
      ["contacts_delete", { contactId: "one", confirm: false }],
      ["mail_get_message", { messageId: "../contacts" }],
      ["mail_get_message", { messageId: ".." }],
      ["mail_get_message", { messageId: "https://evil.example" }],
      ["mail_get_message", { messageId: "one", extra: "unexpected" }],
      ["mail_send_message", { ...sampleMail, to: ["not-an-email"] }],
      ["mail_list_messages", { pageSize: 51 }],
      ["mail_list_messages", { cursor: "https://evil.example" }],
      ["onedrive_put_file", { name: "../a", contentBase64: "", confirm: true }],
      ["onedrive_put_file", { name: "a.", contentBase64: "", confirm: true }],
      ["onedrive_put_file", { name: "a", contentBase64: "not base64", confirm: true }],
      ["onedrive_put_file", { name: "a", contentBase64: "Zh==", confirm: true }],
      ["onedrive_put_file", { name: "a", contentBase64: Buffer.alloc(MAX_FILE_BYTES + 1).toString("base64"), confirm: true }],
      ["onedrive_delete_item", { itemId: "one", eTag: "header\r\ninjection", confirm: true }],
      ["calendar_list_events", { start: "2026-11-04T10:00:00", end: "2026-11-04T11:00:00Z" }],
    ];
    for (const [name, args] of cases) {
      const result = await client.callTool({ name, arguments: args });
      assert.equal(result.isError, true, `${name}: expected validation error`);
    }
    assert.equal(calls, 0);
  } finally { await close(); }
});

test("empty patches and calendar invalid ranges never reach Graph", async () => {
  let calls = 0;
  const { client, close } = await connected(writable, new Graph(auth, async () => { calls++; return new Response("{}"); }));
  try {
    for (const [name, args] of [
      ["contacts_update", { contactId: "one", confirm: true }],
      ["mail_update_message", { messageId: "one", confirm: true }],
      ["onedrive_update_item", { itemId: "one", confirm: true }],
      ["calendar_update_event", { eventId: "one", start: "2026-11-04T10:00:00Z", confirm: true }],
      ["calendar_create_event", { subject: "x", start: "2026-11-04T11:00:00Z", end: "2026-11-04T10:00:00Z", confirm: true }],
    ] as const) {
      const result = await client.callTool({ name, arguments: args });
      assert.equal(result.isError, true);
      assert.match(text(result), /INVALID_ARGUMENT/);
    }
    assert.equal(calls, 0);
  } finally { await close(); }
});

test("mail draft, flag update and send produce exact Graph request shapes", async () => {
  const requests: { url: string; method: string; body: unknown }[] = [];
  const { client, close } = await connected(writable, new Graph(auth, async (input, options) => {
    requests.push({ url: String(input), method: options?.method ?? "GET", body: JSON.parse(String(options?.body)) });
    return options?.method === "POST" && String(input).endsWith("sendMail")
      ? new Response(null, { status: 202 }) : new Response('{"id":"one"}');
  }));
  try {
    assert.ok(!(await client.callTool({ name: "mail_create_draft", arguments: sampleMail })).isError);
    assert.ok(!(await client.callTool({ name: "mail_update_message", arguments: { messageId: "one", isRead: false, categories: [], confirm: true } })).isError);
    const sent = await client.callTool({ name: "mail_send_message", arguments: { ...sampleMail, cc: ["cc@example.com"] } });
    assert.deepEqual(JSON.parse(text(sent)), { accepted: true, deliveryConfirmed: false });
    assert.deepEqual(requests[0], {
      url: "https://graph.microsoft.com/v1.0/me/messages", method: "POST",
      body: { subject: "Example", body: { contentType: "Text", content: "Text" }, toRecipients: [{ emailAddress: { address: "someone@example.com" } }] },
    });

    assert.deepEqual(requests[1]?.body, { isRead: false, categories: [] });
    assert.deepEqual(requests[2]?.body, {
      message: { subject: "Example", body: { contentType: "Text", content: "Text" }, toRecipients: [{ emailAddress: { address: "someone@example.com" } }], ccRecipients: [{ emailAddress: { address: "cc@example.com" } }] },
      saveToSentItems: true,
    });
  } finally { await close(); }
});

test("mail draft and move writes return summaries without bodies or attachment bytes", async () => {
  const graphMessage = {
    id: "fixture-message", subject: "[MCP自测] summary",
    toRecipients: [{
      emailAddress: { address: "recipient@example.invalid", name: "Recipient", contentBytes: "PRIVATE_ATTACHMENT_BYTES" },
      body: "PRIVATE_BODY_IN_RECIPIENT",
    }],
    ccRecipients: [], bccRecipients: [], hasAttachments: true, isDraft: true,
    isRead: false, categories: ["fixture"], parentFolderId: "drafts",
    body: { contentType: "html", content: "PRIVATE_BODY_WITH_SAFELINKS" },
    bodyPreview: "PRIVATE_BODY_PREVIEW",
    attachments: [{ name: "fixture.txt", contentBytes: "PRIVATE_ATTACHMENT_BYTES" }],
  };
  const { client, close } = await connected(writable, new Graph(auth, async (_input, options) => {
    if ((options?.method ?? "GET") === "GET") {
      return new Response(JSON.stringify({ ...graphMessage, isDraft: true }));
    }
    return new Response(JSON.stringify(graphMessage));
  }));
  try {
    for (const [name, args] of [
      ["mail_create_draft", {
        ...sampleMail, attachments: [{ name: "fixture.txt", contentBase64: "aGVsbG8=" }],
      }],
      ["mail_update_draft", { messageId: "fixture-message", subject: "Updated", confirm: true }],
      ["mail_create_reply_draft", { messageId: "fixture-message", confirm: true }],
      ["mail_create_forward_draft", { messageId: "fixture-message", confirm: true }],
      ["mail_move_message", { messageId: "fixture-message", destinationFolderId: "drafts", confirm: true }],
    ] as const) {
      const result = await client.callTool({ name, arguments: args });
      assert.equal(result.isError, undefined, name);
      const value = JSON.parse(text(result));
      assert.equal(value.id, "fixture-message");
      assert.match(value.messageRef, /^mref:/);
      assert.equal(value.subject, "[MCP自测] summary");
      assert.equal(value.toRecipients[0].emailAddress.address, "recipient@example.invalid");
      assert.equal(value.hasAttachments, true);
      assert.doesNotMatch(text(result), /PRIVATE_BODY|PRIVATE_ATTACHMENT|contentBytes|bodyPreview/);
    }
  } finally { await close(); }
});

test("mail update returns a reusable messageRef and a compact summary", async () => {
  for (const noContent of [false, true]) {
    const calls: string[] = [];
    const { client, close } = await connected(writable, new Graph(auth, async (input, options) => {
      calls.push(String(input));
      if (options?.method === "PATCH") return noContent
        ? new Response(null, { status: 204 })
        : new Response(JSON.stringify({
          id: "fixture-message", isRead: true, body: { content: "PRIVATE_BODY" },
        }));
      return new Response(JSON.stringify({ id: "fixture-message" }));
    }));
    try {
      const updated = await client.callTool({ name: "mail_update_message", arguments: {
        messageId: "fixture-message", isRead: true, confirm: true,
      } });
      assert.equal(updated.isError, undefined);
      const value = JSON.parse(text(updated));
      assert.equal(value.id, "fixture-message");
      assert.match(value.messageRef, /^mref:/);
      assert.equal(value.isRead, true);
      assert.doesNotMatch(text(updated), /PRIVATE_BODY/);
      const read = await client.callTool({ name: "mail_get_message", arguments: { messageId: value.messageRef } });
      assert.equal(read.isError, undefined);
      assert.equal(calls.length, 2);
      assert.match(calls[1]!, /\/messages\/fixture-message/);
    } finally { await close(); }
  }
});

test("list-to-get preserves opaque message IDs and encodes base64 special characters exactly once", async () => {
  const opaqueId = "AAMk/Ab+C_d-Ef==";
  const requests: string[] = [];
  const { client, close } = await connected(readonly, new Graph(auth, async (input) => {
    const url = new URL(String(input));
    requests.push(url.href);
    if (url.pathname === "/v1.0/me/messages") return new Response(JSON.stringify({ value: [{ id: opaqueId }] }));
    assert.equal(url.pathname, "/v1.0/me/messages/AAMk%2FAb%2BC_d-Ef%3D%3D");
    assert.equal(decodeURIComponent(url.pathname.split("/").at(-1)!), opaqueId);
    return new Response(JSON.stringify({ id: opaqueId, body: { contentType: "text", content: "mock" } }));
  }));
  try {
    const listed = JSON.parse(text(await client.callTool({ name: "mail_list_messages", arguments: {} })));
    const read = await client.callTool({ name: "mail_get_message", arguments: { messageId: listed.items[0].id } });
    assert.ok(!read.isError, text(read));
    assert.equal(JSON.parse(text(read)).id, opaqueId);
    assert.equal(requests.length, 2);
    assert.ok(!requests[1]!.includes("%252F"));
  } finally { await close(); }
});

test("short messageRef resolves to the exact listed ID for reads and guarded writes", async () => {
  const opaqueId = "AAMk/Ab+C_d-Ef==";
  const operations: { path: string; method: string }[] = [];
  const { client, close } = await connected(writable, new Graph(auth, async (input, options) => {
    const url = new URL(String(input));
    operations.push({ path: url.pathname, method: options?.method ?? "GET" });
    if (url.pathname === "/v1.0/me/messages") return new Response(JSON.stringify({ value: [{ id: opaqueId }] }));
    return new Response(JSON.stringify({ id: opaqueId }));
  }));
  try {
    const listed = JSON.parse(text(await client.callTool({ name: "mail_list_messages", arguments: {} })));
    const { messageRef, id: listedId } = listed.items[0];
    assert.equal(listedId, opaqueId);
    assert.match(messageRef, /^mref:[A-Za-z0-9_-]{22}$/);
    for (const [name, extra] of [
      ["mail_get_message", {}],
      ["mail_update_message", { isRead: true, confirm: true }],
      ["mail_delete_message", { confirm: true }],
    ] as const) {
      const result = await client.callTool({ name, arguments: { messageId: messageRef, ...extra } });
      assert.ok(!result.isError, `${name}: ${text(result)}`);
    }
    assert.deepEqual(operations.slice(1), [
      { path: "/v1.0/me/messages/AAMk%2FAb%2BC_d-Ef%3D%3D", method: "GET" },
      { path: "/v1.0/me/messages/AAMk%2FAb%2BC_d-Ef%3D%3D", method: "PATCH" },
      { path: "/v1.0/me/messages/AAMk%2FAb%2BC_d-Ef%3D%3D", method: "DELETE" },
    ]);
  } finally { await close(); }
});

test("unknown messageRef is rejected locally and cannot cause an arbitrary Graph request", async () => {
  let calls = 0;
  const { client, close } = await connected(writable, new Graph(auth, async () => { calls++; return new Response("{}"); }));
  try {
    for (const [name, extra] of [
      ["mail_get_message", {}],
      ["mail_update_message", { isRead: true, confirm: true }],
      ["mail_delete_message", { confirm: true }],
    ] as const) {
      const result = await client.callTool({ name, arguments: { messageId: "mref:AAAAAAAAAAAAAAAAAAAAAA", ...extra } });
      assert.equal(result.isError, true);
      assert.match(text(result), /INVALID_MESSAGE_REFERENCE/);
    }
    assert.equal(calls, 0);
  } finally { await close(); }
});

test("messageRef is server-instance scoped and expires on restart", async () => {
  const one = await connected(readonly, new Graph(auth, async () => new Response(JSON.stringify({ value: [{ id: "one" }] }))));
  const listing = JSON.parse(text(await one.client.callTool({ name: "mail_list_messages", arguments: {} })));
  const ref = listing.items[0].messageRef;
  await one.close();
  let calls = 0;
  const two = await connected(readonly, new Graph(auth, async () => { calls++; return new Response("{}"); }));
  try {
    const result = await two.client.callTool({ name: "mail_get_message", arguments: { messageId: ref } });
    assert.equal(result.isError, true);
    assert.match(text(result), /INVALID_MESSAGE_REFERENCE/);
    assert.equal(calls, 0);
  } finally { await two.close(); }
});

test("mail get forwards safe Graph diagnostics to the agent without suggesting re-login for a bad ID", async () => {
  const { client, close } = await connected(readonly, new Graph(auth, async () => new Response(JSON.stringify({
    error: { code: "ErrorInvalidIdMalformed", message: "private original error" },
  }), { status: 400 })));
  try {
    const result = await client.callTool({ name: "mail_get_message", arguments: { messageId: "example" } });
    assert.equal(result.isError, true);
    const output = JSON.parse(text(result));
    assert.equal(output.graphCode, "ErrorInvalidIdMalformed");
    assert.doesNotMatch(text(result), /private original error|login/i);
  } finally { await close(); }
});

test("calendar response exposes the Graph code and a safe organizer explanation", async () => {
  const { client, close } = await connected(writable, new Graph(auth, async () => new Response(JSON.stringify({
    error: {
      code: "ErrorCalendarCannotRespond",
      message: "The organizer cannot respond to this meeting.",
    },
  }), { status: 400 })));
  try {
    const result = await client.callTool({ name: "calendar_respond_event", arguments: {
      eventId: "self-test-event", response: "accept", sendResponse: false, confirm: true,
    } });
    assert.equal(result.isError, true);
    const resultError = JSON.parse(text(result));
    assert.equal(resultError.code, "GRAPH_HTTP_400");
    assert.equal(resultError.graphErrorCode, "ErrorCalendarCannotRespond");
    assert.equal(resultError.graphMessage, "The organizer cannot respond to this meeting.");
  } finally { await close(); }
});

test("calendar response routes each accepted action with the requested response settings", async () => {
  const requests: { pathname: string; method: string | undefined; body: unknown }[] = [];
  const graph = new Graph(auth, async (input, options) => {
    requests.push({
      pathname: new URL(String(input)).pathname,
      method: options?.method,
      body: JSON.parse(String(options?.body)),
    });
    return new Response(null, { status: 202 });
  });
  const { client, close } = await connected(writable, graph);
  try {
    for (const response of ["accept", "tentativelyAccept", "decline"] as const) {
      const result = await client.callTool({ name: "calendar_respond_event", arguments: {
        eventId: "self-test-event", response, comment: "test response", sendResponse: false, confirm: true,
      } });
      assert.equal(result.isError, undefined);
      assert.deepEqual(JSON.parse(text(result)), { accepted: true, deliveryConfirmed: false });
    }
    assert.deepEqual(requests, ["accept", "tentativelyAccept", "decline"].map((response) => ({
      pathname: `/v1.0/me/events/self-test-event/${response}`,
      method: "POST",
      body: { comment: "test response", sendResponse: false },
    })));
  } finally { await close(); }
});

test("calendar writes preserve the configured timezone and the input instant", async () => {
  let captured: unknown;
  let prefer: string | null = null;
  const { client, close } = await connected(writable, new Graph(auth, async (_input, options) => {
    captured = JSON.parse(String(options?.body));
    prefer = new Headers(options?.headers).get("prefer");
    return new Response('{"id":"event"}');
  }));
  try {
    const result = await client.callTool({ name: "calendar_create_event", arguments: {
      subject: "Example", start: "2026-11-05T10:00:00+08:00", end: "2026-11-05T11:00:00+08:00",
      attendees: ["someone@example.com"], confirm: true,
    } });
    assert.ok(!result.isError);
    assert.match(prefer!, /outlook\.timezone="Asia\/Shanghai"/);
    assert.deepEqual(captured, {
      subject: "Example", body: { contentType: "Text", content: "" },
      start: { dateTime: "2026-11-05T10:00:00.000", timeZone: "Asia/Shanghai" },
      end: { dateTime: "2026-11-05T11:00:00.000", timeZone: "Asia/Shanghai" },
      attendees: [{ emailAddress: { address: "someone@example.com" }, type: "required" }],
    });
  } finally { await close(); }
});

test("calendar reads use the preferred timezone and return all-day dates", async () => {
  const headers: string[] = [];
  const allDay = {
    id: "fixture-allday", subject: "Fixture", isAllDay: true,
    start: { dateTime: "2026-11-04T16:00:00.0000000", timeZone: "UTC" },
    end: { dateTime: "2026-11-05T16:00:00.0000000", timeZone: "UTC" },
  };
  const previous = {
    id: "fixture-previous", subject: "Fixture previous", isAllDay: true,
    start: { dateTime: "2026-11-03T16:00:00.0000000", timeZone: "UTC" },
    end: { dateTime: "2026-11-04T16:00:00.0000000", timeZone: "UTC" },
  };
  const { client, close } = await connected(writable, new Graph(auth, async (input, options) => {
    headers.push(new Headers(options?.headers).get("prefer") ?? "");
    const url = new URL(String(input));
    if (url.pathname.endsWith("/calendarView")) {
      assert.equal(url.searchParams.get("startDateTime"), "2026-11-05T00:00:00+08:00");
      return new Response(JSON.stringify({ value: [previous, allDay] }));
    }
    return new Response(JSON.stringify(allDay));
  }));
  const range = { start: "2026-11-05T00:00:00+08:00", end: "2026-11-06T00:00:00+08:00" };
  try {
    for (const [name, args] of [
      ["calendar_list_events", range],
      ["calendar_search_events", { ...range, query: "fixture" }],
      ["calendar_get_event", { eventId: "fixture-allday" }],
    ] as const) {
      const result = await client.callTool({ name, arguments: args });
      assert.equal(result.isError, undefined, name);
      const value = JSON.parse(text(result));
      const event = value.items ? value.items[0] : value;
      if (value.items) assert.equal(value.items.length, 1, name);
      assert.equal(event.id, "fixture-allday");
      assert.equal(event.start, "2026-11-05");
      assert.equal(event.end, "2026-11-06");
      assert.equal(event.allDayEndIsExclusive, true);
    }
    assert.equal(headers.length, 3);
    for (const header of headers) assert.match(header, /outlook\.timezone="Asia\/Shanghai"/);
  } finally { await close(); }
});

test("custom calendar timezone handles daylight-saving time without changing the instant", async () => {
  const bodies: Record<string, unknown>[] = [];
  const { client, close } = await connected({ ...writable, calendarTimeZone: "America/New_York" }, new Graph(auth, async (_input, options) => {
    assert.match(new Headers(options?.headers).get("prefer")!, /outlook\.timezone="America\/New_York"/);
    bodies.push(JSON.parse(String(options?.body)));
    return new Response('{"id":"event"}');
  }));
  try {
    for (const [start, end] of [
      ["2026-05-01T14:00:00Z", "2026-05-01T15:00:00Z"],
      ["2026-12-01T14:00:00Z", "2026-12-01T15:00:00Z"],
    ]) {
      const result = await client.callTool({ name: "calendar_create_event", arguments: {
        subject: "Fixture", start, end, confirm: true,
      } });
      assert.equal(result.isError, undefined);
    }
    assert.deepEqual(bodies.map((item) => item.start), [
      { dateTime: "2026-05-01T10:00:00.000", timeZone: "America/New_York" },
      { dateTime: "2026-12-01T09:00:00.000", timeZone: "America/New_York" },
    ]);
  } finally { await close(); }
});

test("calendar pagination retains the timezone preference on each Graph request", async () => {
  const headers: string[] = [];
  const graph = new Graph(auth, async (input, options) => {
    headers.push(new Headers(options?.headers).get("prefer") ?? "");
    const url = new URL(String(input));
    return new Response(JSON.stringify(url.searchParams.has("$skiptoken")
      ? { value: [{ id: "second" }] }
      : { value: [{ id: "first" }], "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/calendar/calendarView?$skiptoken=second" }));
  });
  const { client, close } = await connected(writable, graph);
  const range = { start: "2026-11-05T00:00:00+08:00", end: "2026-11-06T00:00:00+08:00" };
  try {
    const first = JSON.parse(text(await client.callTool({ name: "calendar_list_events", arguments: range })));
    const second = JSON.parse(text(await client.callTool({
      name: "calendar_list_events", arguments: { ...range, cursor: first.nextCursor },
    })));
    assert.equal(second.items[0].id, "second");
    assert.equal(headers.length, 2);
    for (const header of headers) assert.match(header, /outlook\.timezone="Asia\/Shanghai"/);
  } finally { await close(); }
});

test("calendar refuses ambiguous daylight-saving writes and unrecognized Graph timezones", async () => {
  let requests = 0;
  const { client, close } = await connected({ ...writable, calendarTimeZone: "America/New_York" }, new Graph(auth, async () => {
    requests++;
    return new Response(JSON.stringify({
      id: "fixture", isAllDay: true,
      start: { dateTime: "2026-11-01T00:00:00", timeZone: "Unknown Windows Time" },
      end: { dateTime: "2026-11-02T00:00:00", timeZone: "Unknown Windows Time" },
    }));
  }));
  try {
    const ambiguous = await client.callTool({ name: "calendar_create_event", arguments: {
      subject: "Fixture", start: "2026-11-01T01:30:00-04:00",
      end: "2026-11-01T02:30:00-05:00", confirm: true,
    } });
    assert.equal(ambiguous.isError, true);
    assert.match(text(ambiguous), /AMBIGUOUS_LOCAL_TIME/);
    assert.equal(requests, 0);
    const unknown = await client.callTool({ name: "calendar_get_event", arguments: { eventId: "fixture" } });
    assert.equal(unknown.isError, true);
    assert.match(text(unknown), /GRAPH_TIMEZONE_UNSUPPORTED/);
  } finally { await close(); }
});

test("an unreadable calendar write response warns that the event was already written", async () => {
  let requests = 0;
  const { client, close } = await connected(writable, new Graph(auth, async () => {
    requests++;
    return new Response(JSON.stringify({
      id: "fixture", isAllDay: true,
      start: { dateTime: "2026-11-05T00:00:00", timeZone: "Unknown Windows Time" },
      end: { dateTime: "2026-11-06T00:00:00", timeZone: "Unknown Windows Time" },
    }), { status: 201 });
  }));
  try {
    const result = await client.callTool({ name: "calendar_update_event", arguments: {
      eventId: "fixture", subject: "Fixture", confirm: true,
    } });
    assert.equal(result.isError, true);
    assert.match(text(result), /CALENDAR_WRITE_RESPONSE_UNUSABLE/);
    assert.match(text(result), /write succeeded/);
    assert.equal(requests, 1);
  } finally { await close(); }
});

test("OneDrive binary uploads encode single names and preserve exactly 1 MiB", async () => {
  const bytes = Buffer.alloc(MAX_FILE_BYTES, 7);
  const { client, close } = await connected(writable, new Graph(auth, async (input, options) => {
    assert.equal(String(input), "https://graph.microsoft.com/v1.0/me/drive/root:/%E6%96%87%E4%BB%B6.txt:/content");
    assert.equal(options?.method, "PUT");
    assert.equal(new Headers(options?.headers).get("content-type"), "application/octet-stream");
    assert.ok(options?.body instanceof ArrayBuffer);
    assert.deepEqual(Buffer.from(options.body), bytes);
    return new Response('{"id":"file"}');
  }));
  try {
    const result = await client.callTool({ name: "onedrive_put_file", arguments: {
      name: "文件.txt", contentBase64: bytes.toString("base64"), confirm: true,
    } });
    assert.ok(!result.isError, text(result));
  } finally { await close(); }
});

test("contact patches and drive eTag preconditions are preserved without confirm leaking into Graph", async () => {
  const requests: RequestInit[] = [];
  const { client, close } = await connected(writable, new Graph(auth, async (_input, options) => {
    requests.push(options!);
    return new Response('{"id":"one"}');
  }));
  try {
    await client.callTool({ name: "contacts_update", arguments: { contactId: "one", mobilePhone: null, emailAddresses: [], confirm: true } });
    await client.callTool({ name: "onedrive_update_item", arguments: { itemId: "one", name: "new.txt", eTag: '"old-tag"', confirm: true } });
    assert.deepEqual(JSON.parse(String(requests[0]?.body)), { mobilePhone: null, emailAddresses: [] });
    assert.equal(new Headers(requests[1]?.headers).get("if-match"), '"old-tag"');
    assert.deepEqual(JSON.parse(String(requests[1]?.body)), { name: "new.txt" });
  } finally { await close(); }
});

test("remaining read/create/delete tools target the documented personal resource routes", async () => {
  const requests: { url: URL; options: RequestInit | undefined }[] = [];
  const { client, close } = await connected(writable, new Graph(auth, async (input, options) => {
    const url = new URL(String(input));
    requests.push({ url, options });
    const isList = ["/messages", "/me/calendars", "/me/contacts"].some((path) => url.pathname.endsWith(path))
      || url.pathname.endsWith("/children") || url.pathname.endsWith("/calendarView");
    return new Response(JSON.stringify(isList && options?.method === "GET" ? { value: [{ id: "one" }] } : { id: "one" }));
  }));
  try {
    const cases: [string, Record<string, unknown>, string, string][] = [
      ["mail_list_messages", { folderId: "inbox" }, "/me/mailFolders/inbox/messages", "GET"],
      ["mail_get_message", { messageId: "one" }, "/me/messages/one", "GET"],
      ["mail_delete_message", { messageId: "one", confirm: true }, "/me/messages/one", "DELETE"],
      ["calendar_list_calendars", {}, "/me/calendars", "GET"],
      ["calendar_list_events", { calendarId: "one", start: "2026-11-05T00:00:00Z", end: "2026-11-06T00:00:00Z" }, "/me/calendars/one/calendarView", "GET"],
      ["calendar_get_event", { eventId: "one" }, "/me/events/one", "GET"],
      ["calendar_update_event", { eventId: "one", subject: "new", confirm: true }, "/me/events/one", "PATCH"],
      ["calendar_delete_event", { eventId: "one", confirm: true }, "/me/events/one", "DELETE"],
      ["onedrive_list_children", {}, "/me/drive/root/children", "GET"],
      ["onedrive_get_item", {}, "/me/drive/root", "GET"],
      ["onedrive_create_folder", { name: "new", confirm: true }, "/me/drive/root/children", "POST"],
      ["onedrive_delete_item", { itemId: "one", eTag: '"v1"', confirm: true }, "/me/drive/items/one", "DELETE"],
      ["contacts_list", {}, "/me/contacts", "GET"],
      ["contacts_get", { contactId: "one" }, "/me/contacts/one", "GET"],
      ["contacts_create", { givenName: "Example", confirm: true }, "/me/contacts", "POST"],
      ["contacts_delete", { contactId: "one", confirm: true }, "/me/contacts/one", "DELETE"],
    ];
    for (const [name, args, suffix, method] of cases) {
      const result = await client.callTool({ name, arguments: args });
      assert.ok(!result.isError, `${name}: ${text(result)}`);
      const request = requests.at(-1)!;
      assert.equal(request.url.pathname, `/v1.0${suffix}`);
      assert.equal(request.options?.method, method);
      if (name === "onedrive_create_folder") {
        assert.deepEqual(JSON.parse(String(request.options?.body)), { name: "new", folder: {}, "@microsoft.graph.conflictBehavior": "fail" });
      }
      if (name === "onedrive_delete_item") assert.equal(new Headers(request.options?.headers).get("if-match"), '"v1"');
    }
  } finally { await close(); }
});

test("mail and contact folder listings target the correct collections", async () => {
  const requests: URL[] = [];
  const { client, close } = await connected(readonly, new Graph(auth, async (input) => {
    requests.push(new URL(String(input)));
    return Response.json({ value: [{ id: "fixture-folder", displayName: "[MCP自测] folder" }] });
  }));
  try {
    for (const [name, args, path] of [
      ["mail_list_folders", { pageSize: 2 }, "/me/mailFolders"],
      ["contacts_list_folders", { pageSize: 2 }, "/me/contactFolders"],
      ["contacts_list_folders", { parentId: "parent", pageSize: 2 }, "/me/contactFolders/parent/childFolders"],
    ] as const) {
      const result = await client.callTool({ name, arguments: args });
      assert.equal(result.isError, undefined, name);
      assert.equal(JSON.parse(text(result)).items[0].id, "fixture-folder");
      assert.equal(requests.at(-1)?.pathname, `/v1.0${path}`);
      assert.equal(requests.at(-1)?.searchParams.get("$top"), "2");
    }
  } finally { await close(); }
});

test("draft attachment deletion checks the parent before deleting", async () => {
  const requests: { path: string; method: string }[] = [];
  const { client, close } = await connected(writable, new Graph(auth, async (input, options) => {
    const path = new URL(String(input)).pathname;
    const method = options?.method ?? "GET";
    requests.push({ path, method });
    if (method === "DELETE") return new Response(null, { status: 204 });
    return Response.json({ id: path.endsWith("/draft") ? "draft" : "received", isDraft: path.endsWith("/draft") });
  }));
  try {
    const deleted = await client.callTool({
      name: "mail_delete_draft_attachment",
      arguments: { messageId: "draft", attachmentId: "file", confirm: true },
    });
    assert.equal(deleted.isError, undefined);
    assert.deepEqual(JSON.parse(text(deleted)), { success: true });
    assert.deepEqual(requests.map(({ path, method }) => [method, path]), [
      ["GET", "/v1.0/me/messages/draft"],
      ["DELETE", "/v1.0/me/messages/draft/attachments/file"],
    ]);

    const refused = await client.callTool({
      name: "mail_delete_draft_attachment",
      arguments: { messageId: "received", attachmentId: "file", confirm: true },
    });
    assert.equal(refused.isError, true);
    assert.equal(JSON.parse(text(refused)).code, "NOT_A_DRAFT");
    assert.equal(requests.filter(({ method }) => method === "DELETE").length, 1);
  } finally { await close(); }
});

test("config is strict and consent scopes follow switches without a client secret", () => {
  assert.deepEqual(loadConfig({}), { ...readonly, allowNonPublicDownloads: true, calendarTimeZone: "Asia/Shanghai" });
  assert.equal(loadConfig({ M365_CALENDAR_TIMEZONE: "America/New_York" }).calendarTimeZone, "America/New_York");
  for (const invalid of ["", "Not/AZone", "UTC\"\r\nX-Injection: bad"]) {
    assert.throws(() => loadConfig({ M365_CALENDAR_TIMEZONE: invalid }));
  }
  assert.throws(() => loadConfig({ M365_ALLOW_WRITE: "yes" }));
  assert.throws(() => loadConfig({ CLIENT_ID: "not-a-client-id" }));
  assert.throws(() => loadConfig({ M365_STATE_DIR: "relative" }));
  assert.throws(() => loadConfig({ M365_STATE_DIR: "" }));
  assert.throws(() => loadConfig({ M365_STATE_DIR: "/" }));
  assert.throws(() => loadConfig({ M365_STATE_DIR: "/tmp/.." }));
  assert.equal(loadConfig({ M365_STATE_DIR: "/tmp/m365/cache" }).stateDir, "/tmp/m365/cache");
  assert.deepEqual(scopesFor(readonly), ["Mail.Read", "Calendars.Read", "Files.Read", "Contacts.Read"]);
  assert.ok(scopesFor(writable).includes("Mail.Send"));
  assert.ok(!scopesFor({ ...writable, allowExternalSend: false }).includes("Mail.Send"));
});

test("real built STDIO server initializes, lists and calls tools without stdout contamination", async () => {
  const transport = new StdioClientTransport({
    command: process.execPath, args: [`${process.env.M365_TEST_DIST ?? "dist"}/cli.js`, "serve"], cwd: process.cwd(),
    env: { CLIENT_ID: "", M365_ALLOW_WRITE: "false", M365_ALLOW_EXTERNAL_SEND: "false" }, stderr: "pipe",
  });
  let stderr = "";
  transport.stderr?.on("data", (chunk) => { stderr += String(chunk); });
  const client = new Client({ name: "stdio-test", version: "1.0.0" });
  try {
    await client.connect(transport);
    assert.equal(client.getServerVersion()?.version, "0.2.0");
    const { tools } = await client.listTools();
    assert.equal(tools.length, 50);
    assert.ok(tools.some((tool) => tool.name === "mail_save_attachment_to_onedrive"));
    assert.ok(tools.some((tool) => tool.name === "onedrive_upload_from_download"));
    assert.match(tools.find((tool) => tool.name === "calendar_list_events")?.description ?? "", /configured calendar timezone/);
    const result = await client.callTool({ name: "contacts_list", arguments: {} }) as CallToolResult;
    assert.equal(result.isError, true);
    assert.match(text(result), /AUTH_REQUIRED/);
    assert.equal(stderr, "");
  } finally { await client.close(); }
});
