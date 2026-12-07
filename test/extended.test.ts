import assert from "node:assert/strict";
import { execFileSync, spawn, spawnSync } from "node:child_process";
import { once } from "node:events";
import { constants } from "node:fs";
import { chmod, mkdtemp, mkdir, open, readFile, readdir, rm, symlink, writeFile } from "node:fs/promises";
import { createRequire, syncBuiltinESMExports } from "node:module";
import { createServer } from "node:https";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { Readable } from "node:stream";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { ElicitRequestSchema } from "@modelcontextprotocol/sdk/types.js";
import { AttachmentReferences } from "../src/attachment-refs.js";
import { loadConfig, type Config } from "../src/config.js";
import { AppError } from "../src/errors.js";
import { downloadExternal, externalUrl, publicAddresses } from "../src/external-download.js";
import { Graph, MAX_FILE_BYTES } from "../src/graph.js";
import { LocalFiles, MAX_LOCAL_FILE_BYTES, validLocalFilename } from "../src/local-files.js";
import { createMcpServer } from "../src/tools.js";
import { pdfFixture } from "./pdf-fixture.js";

const auth = { getToken: async () => "mock-bearer" };
const writable: Config = { allowWrite: true, allowExternalSend: true };
const json = (value: unknown, status = 200) => new Response(JSON.stringify(value), { status });
const code = (expected: string) => (error: unknown) => error instanceof AppError && error.code === expected;
const output = (result: { content?: unknown }) => {
  assert.ok(Array.isArray(result.content));
  return JSON.parse(result.content[0].text);
};
async function connected(config: Config, graph: Graph, response?: "approve" | "decline" | "cancel" | "unapproved") {
  const server = createMcpServer(config, graph);
  const client = new Client({ name: "test-client", version: "1.0.0" },
    response ? { capabilities: { elicitation: { form: {} } } } : {});
  const confirmations: string[] = [];
  if (response) {
    client.setRequestHandler(ElicitRequestSchema, async (request) => {
      confirmations.push(request.params.message);
      if (response === "approve") return { action: "accept", content: { approve: true } };
      if (response === "unapproved") return { action: "accept", content: { approve: false } };
      return { action: response };
    });
  }
  const [a, b] = InMemoryTransport.createLinkedPair();
  await server.connect(a);
  await client.connect(b);
  return { client, confirmations, close: async () => { await client.close(); await server.close(); } };
}
async function temporary(t: { after: (fn: () => Promise<void>) => void }) {
  const root = await mkdtemp(join(tmpdir(), "m365-mcp-test-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  return root;
}

test("attachment references bind to their parent and expire", () => {
  let now = 0;
  const refs = new AttachmentReferences(() => now);
  const ref = refs.create("mail-one", "attach/one+==");
  assert.equal(refs.resolve("mail-one", ref), "attach/one+==");
  assert.throws(() => refs.resolve("mail-two", ref), code("INVALID_ATTACHMENT_REFERENCE"));
  now += 15 * 60_000;
  assert.throws(() => refs.resolve("mail-one", ref), code("INVALID_ATTACHMENT_REFERENCE"));
});

test("attachment list strips content, returns bound refs and reads exact raw bytes", async () => {
  const calls: string[] = [];
  const graph = new Graph(auth, async (input) => {
    const url = new URL(String(input));
    calls.push(url.href);
    if (url.pathname.endsWith("/attachments")) {
      assert.equal(url.searchParams.get("$select"), "id,name,contentType,size,isInline,lastModifiedDateTime");
      return json({ value: [{ id: "A/a+==", name: "a.txt", "@odata.type": "#microsoft.graph.fileAttachment", contentBytes: "must-not-return", sourceUrl: "secret" }] });
    }
    if (url.pathname.endsWith("/$value")) return new Response("hello");
    return json({ id: "A/a+==", "@odata.type": "#microsoft.graph.fileAttachment" });
  });
  const { client, close } = await connected(writable, graph);
  try {
    const result = await client.callTool({ name: "mail_list_attachments", arguments: { messageId: "M/a+==" } });
    const listed = output(result);
    assert.match(listed.items[0].attachmentRef, /^aref:/);
    assert.doesNotMatch(JSON.stringify(listed), /must-not-return|secret/);
    const ref = listed.items[0].attachmentRef;
    const read = await client.callTool({ name: "mail_read_attachment_base64", arguments: { messageId: "M/a+==", attachmentId: ref } });
    assert.equal(output(read).contentBase64, Buffer.from("hello").toString("base64"));
    assert.ok(calls.some((url) => url.includes("M%2Fa%2B%3D%3D/attachments/A%2Fa%2B%3D%3D/$value")));
    const wrong = await client.callTool({ name: "mail_read_attachment_base64", arguments: { messageId: "other", attachmentId: ref } });
    assert.equal(wrong.isError, true);
    assert.equal(output(wrong).code, "INVALID_ATTACHMENT_REFERENCE");
  } finally { await close(); }
});

test("reference attachments are not mistaken for directly downloadable files", async () => {
  let calls = 0;
  const { client, close } = await connected(writable, new Graph(auth, async () => {
    calls++;
    return json({ id: "one", "@odata.type": "#microsoft.graph.referenceAttachment" });
  }));
  try {
    const result = await client.callTool({ name: "mail_read_attachment_base64", arguments: { messageId: "mail", attachmentId: "one" } });
    assert.equal(output(result).code, "REFERENCE_ATTACHMENT");
    assert.equal(calls, 1);
  } finally { await close(); }
});

test("attachment tools use raw payload length, not Graph attachment metadata overhead", async (t) => {
  const root = await temporary(t);
  const fixtures = [
    { name: "sample.txt", bytes: Buffer.from("aGVsbG8gTUNQIHRlc3QK", "base64"), size: 197 },
    { name: "sample.pdf", bytes: pdfFixture(), size: 140_000 },
    { name: "empty.txt", bytes: Buffer.alloc(0), size: 182 },
    { name: "item.eml", bytes: Buffer.from("Subject: MCP self-test\r\n\r\nhello"), size: 1, type: "#microsoft.graph.itemAttachment" },
  ];
  for (const fixture of fixtures) {
    const graph = new Graph(auth, async (input) => String(input).endsWith("/$value")
      ? new Response(new Uint8Array(fixture.bytes), { headers: { "content-length": String(fixture.bytes.length) } })
      : json({ id: "attachment", name: fixture.name, size: fixture.size,
        "@odata.type": fixture.type ?? "#microsoft.graph.fileAttachment" }));
    const { client, close, confirmations } = await connected({ ...writable, downloadDir: root }, graph, "approve");
    try {
      const args = { messageId: "mail", attachmentId: "attachment" };
      const read = await client.callTool({ name: "mail_read_attachment_base64", arguments: args });
      assert.notEqual(read.isError, true, JSON.stringify(output(read)));
      assert.equal(output(read).size, fixture.bytes.length);
      assert.equal(output(read).contentBase64, fixture.bytes.toString("base64"));
      const saved = await client.callTool({ name: "mail_download_attachment", arguments: { ...args, saveAs: fixture.name } });
      assert.notEqual(saved.isError, true, JSON.stringify(output(saved)));
      assert.equal(output(saved).size, fixture.bytes.length);
      assert.deepEqual(await readFile(join(root, fixture.name)), fixture.bytes);
      assert.equal(confirmations.length, 1);
    } finally { await close(); }
  }
});

test("attachment binary transport detects HTTP truncation independently of attachment metadata", async () => {
  for (const length of ["14", "16"]) {
    const graph = new Graph(auth, async () => new Response("hello MCP test\n", { headers: { "content-length": length } }));
    await assert.rejects(graph.binary("/me/messages/mail/attachments/one/$value"), (error: unknown) =>
      error instanceof AppError && error.code === "DOWNLOAD_SIZE_MISMATCH"
      && error.details?.expected === Number(length) && error.details?.actual === 15);
  }
  const compressed = new Graph(auth, async () => new Response("decoded", {
    headers: { "content-length": "3", "content-encoding": "gzip" },
  }));
  assert.equal((await compressed.binary("/me/messages/mail/attachments/one/$value")).toString(), "decoded");
  const broken = new Graph(auth, async () => new Response(new ReadableStream({
    start(controller) { controller.enqueue(new Uint8Array([1])); controller.error(new Error("broken stream")); },
  })));
  await assert.rejects(broken.binary("/me/messages/mail/attachments/one/$value"), code("GRAPH_NETWORK_ERROR"));
  const excessive = new Graph(auth, async () => new Response("hello", { headers: { "content-length": "5" } }));
  await assert.rejects(excessive.binary("/me/messages/mail/attachments/one/$value", 4), code("RESPONSE_TOO_LARGE"));
});

test("truncated attachment is never saved after user approval", async (t) => {
  const root = await temporary(t);
  const graph = new Graph(auth, async (input) => String(input).endsWith("/$value")
    ? new Response("short", { headers: { "content-length": "15" } })
    : json({ id: "one", size: 197, "@odata.type": "#microsoft.graph.fileAttachment" }));
  const { client, close } = await connected({ ...writable, downloadDir: root }, graph, "approve");
  try {
    const result = await client.callTool({ name: "mail_download_attachment", arguments: {
      messageId: "mail", attachmentId: "one", saveAs: "truncated.txt",
    } });
    assert.equal(output(result).code, "DOWNLOAD_SIZE_MISMATCH");
    assert.equal(output(result).expected, 15);
    assert.equal(output(result).actual, 5);
    await assert.rejects(readFile(join(root, "truncated.txt")));
  } finally { await close(); }
});

test("local downloads fail closed if client cannot elicit or user declines", async (t) => {
  const root = join(await temporary(t), "downloads");
  for (const response of [undefined, "decline", "cancel", "unapproved"] as const) {
    let graphCalls = 0;
    const graph = new Graph(auth, async () => { graphCalls++; return json({ id: "one" }); });
    const { client, close } = await connected({ ...writable, downloadDir: root }, graph, response);
    try {
      const result = await client.callTool({
        name: "mail_download_attachment", arguments: { messageId: "mail", attachmentId: "one", saveAs: "a.txt" },
      });
      assert.equal(result.isError, true);
      assert.equal(output(result).code, response ? "HUMAN_APPROVAL_DECLINED" : "HUMAN_APPROVAL_UNAVAILABLE");
      assert.equal(graphCalls, response ? 1 : 0);
      await assert.rejects(readFile(join(root, "a.txt")));
    } finally { await close(); }
  }
});

test("approved attachment download writes only to configured directory and refuses overwrite", async (t) => {
  const root = join(await temporary(t), "downloads");
  const graph = new Graph(auth, async (input) => String(input).includes("/$value")
    ? new Response("attachment") : json({ id: "one", "@odata.type": "#microsoft.graph.fileAttachment" }));
  const { client, confirmations, close } = await connected({ ...writable, downloadDir: root }, graph, "approve");
  try {
    const args = { messageId: "mail", attachmentId: "one", saveAs: "a.txt" };
    const saved = await client.callTool({ name: "mail_download_attachment", arguments: args });
    assert.equal(saved.isError, undefined);
    assert.equal(output(saved).size, 10);
    assert.equal((await readFile(join(root, "a.txt"))).toString(), "attachment");
    assert.match(confirmations[0]!, /a\.txt/);
    const again = await client.callTool({ name: "mail_download_attachment", arguments: args });
    assert.equal(output(again).code, "FILE_EXISTS");
    assert.equal(confirmations.length, 2);
    assert.equal((await readFile(join(root, "a.txt"))).toString(), "attachment");
  } finally { await close(); }
});

test("directory storage rejects traversal, symlinks, non-files, excessive size and overwrites", async (t) => {
  const root = await temporary(t);
  const files = new LocalFiles(root);
  for (const name of ["../x", "/tmp/x", "a\\b", ".", "a.", "a\u202eb.txt", "a\nb", "CON", "nul.txt", "LPT1.txt"]) {
    assert.equal(validLocalFilename(name), false);
    await assert.rejects(files.save(name, Buffer.from("x")), code("INVALID_FILENAME"));
  }
  assert.equal((await files.save("safe.txt", Buffer.from("original"))).size, 8);
  await assert.rejects(files.save("safe.txt", Buffer.from("overwrite")), code("FILE_EXISTS"));
  assert.equal((await files.read("safe.txt")).toString(), "original");
  await symlink(join(root, "safe.txt"), join(root, "link.txt"));
  await assert.rejects(files.read("link.txt"), code("LOCAL_READ_FAILED"));
  await mkdir(join(root, "nested"));
  await assert.rejects(files.read("nested"), code("NOT_A_FILE"));
  const large = await open(join(root, "large.bin"), constants.O_WRONLY | constants.O_CREAT | constants.O_EXCL);
  await large.truncate(MAX_LOCAL_FILE_BYTES + 1);
  await large.close();
  await assert.rejects(files.read("large.bin"), code("FILE_TOO_LARGE"));
  const alias = `${root}-link`;
  await symlink(root, alias);
  t.after(() => rm(alias, { force: true }));
  await assert.rejects(new LocalFiles(alias).save("x", Buffer.from("x")), code("UNSAFE_LOCAL_DIRECTORY"));
});

test("private staging is separate from the synchronized destination and preserves file safety", async (t) => {
  const root = await temporary(t);
  const destination = join(root, "downloads");
  const staging = join(root, "staging");
  await mkdir(destination, { mode: 0o700 });
  await mkdir(staging, { mode: 0o700 });
  const link = join(root, "staging-link");
  await symlink(staging, link);
  await assert.rejects(new LocalFiles(destination, link).save("linked.txt", Buffer.from("fixture")), code("UNSAFE_LOCAL_DIRECTORY"));
  await assert.rejects(readFile(join(destination, "linked.txt")));

  const nested = join(destination, "staging");
  await mkdir(nested, { mode: 0o700 });
  await assert.rejects(new LocalFiles(destination, nested).save("nested.txt", Buffer.from("fixture")), code("UNSAFE_STAGING_DIRECTORY"));
  await assert.rejects(new LocalFiles(destination, destination).save("same.txt", Buffer.from("fixture")), code("UNSAFE_STAGING_DIRECTORY"));
  await assert.rejects(new LocalFiles(destination, join(root, "missing")).save("missing.txt", Buffer.from("fixture")), code("LOCAL_STAGING_DIRECTORY_ERROR"));
  if (process.platform !== "win32") {
    const shared = join(root, "shared");
    await mkdir(shared, { mode: 0o700 });
    await chmod(shared, 0o755);
    await assert.rejects(new LocalFiles(destination, shared).save("shared.txt", Buffer.from("fixture")), code("UNSAFE_STAGING_DIRECTORY"));
  }
  const files = new LocalFiles(destination, staging);
  assert.equal((await files.save("safe.txt", Buffer.from("fixture"))).size, 7);
  assert.equal((await files.read("safe.txt")).toString(), "fixture");
  assert.deepEqual(await readdir(staging), []);
  await assert.rejects(files.save("safe.txt", Buffer.from("replacement")), code("FILE_EXISTS"));
  assert.equal((await files.read("safe.txt")).toString(), "fixture");
  assert.deepEqual(await readdir(staging), []);
});

test("download staging configuration requires an absolute non-root directory", () => {
  assert.equal(loadConfig({ M365_DOWNLOAD_STAGING_DIR: "/tmp/private-stage" }).downloadStagingDir, "/tmp/private-stage");
  for (const invalid of ["", "/", "relative"]) {
    assert.throws(() => loadConfig({ M365_DOWNLOAD_STAGING_DIR: invalid }), code("CONFIG_ERROR"));
  }
});

test("cross-filesystem staging fails without publishing or leaving a partial file", async (t) => {
  const root = await temporary(t);
  const destination = join(root, "downloads");
  const staging = join(root, "staging");
  await mkdir(destination, { mode: 0o700 });
  await mkdir(staging, { mode: 0o700 });
  const fsPromises: typeof import("node:fs/promises") = createRequire(import.meta.url)("node:fs/promises");
  const linkMock = t.mock.method(fsPromises, "link", async () => {
    throw Object.assign(new Error("cross-device link"), { code: "EXDEV" });
  });
  syncBuiltinESMExports();
  try {
    await assert.rejects(new LocalFiles(destination, staging).save("fixture.txt", Buffer.from("fixture")), code("STAGING_CROSS_DEVICE"));
  } finally {
    linkMock.mock.restore();
    syncBuiltinESMExports();
  }
  assert.deepEqual(await readdir(destination), []);
  assert.deepEqual(await readdir(staging), []);
});

test("attachment downloads use the configured private staging directory", async (t) => {
  const root = await temporary(t);
  const destination = join(root, "downloads");
  const staging = join(root, "staging");
  const link = join(root, "staging-link");
  await mkdir(destination, { mode: 0o700 });
  await mkdir(staging, { mode: 0o700 });
  await symlink(staging, link);
  const graph = new Graph(auth, async (input) => {
    const url = new URL(String(input));
    if (url.pathname.endsWith("/$value")) return new Response("fixture");
    return json({ id: "fixture-attachment", "@odata.type": "#microsoft.graph.fileAttachment" });
  });
  const { client, confirmations, close } = await connected({
    ...writable, downloadDir: destination, downloadStagingDir: link,
  }, graph, "approve");
  try {
    const result = await client.callTool({ name: "mail_download_attachment", arguments: {
      messageId: "fixture-mail", attachmentId: "fixture-attachment", saveAs: "fixture.txt",
    } });
    assert.equal(output(result).code, "UNSAFE_LOCAL_DIRECTORY");
    assert.equal(confirmations.length, 1);
    await assert.rejects(readFile(join(destination, "fixture.txt")));
  } finally { await close(); }
});

test("local file attachment requires approval and only uploads a draft", async (t) => {
  const root = await temporary(t);
  await writeFile(join(root, "attach.txt"), "hello");
  const calls: { url: string; method: string; body: unknown }[] = [];
  const graph = new Graph(auth, async (input, options) => {
    calls.push({ url: String(input), method: options?.method ?? "GET", body: options?.body ? JSON.parse(String(options.body)) : undefined });
    return options?.method === "POST" ? json({ id: "attachment" }) : json({ id: "draft", isDraft: true });
  });
  const denied = await connected({ ...writable, downloadDir: root }, graph, "decline");
  try {
    const result = await denied.client.callTool({ name: "mail_add_attachment_from_download", arguments: {
      messageId: "draft", localFileName: "attach.txt", confirm: true,
    } });
    assert.equal(output(result).code, "HUMAN_APPROVAL_DECLINED");
    assert.equal(calls.length, 1);
  } finally { await denied.close(); }
  const approved = await connected({ ...writable, downloadDir: root }, graph, "approve");
  try {
    const result = await approved.client.callTool({ name: "mail_add_attachment_from_download", arguments: {
      messageId: "draft", localFileName: "attach.txt", contentType: "text/plain", confirm: true,
    } });
    assert.equal(output(result).success, true);
    assert.equal(output(result).size, 5);
    assert.equal(output(result).id, "attachment");
    assert.match(output(result).attachmentRef, /^aref:/);
    assert.deepEqual(calls.at(-1)?.body, {
      "@odata.type": "#microsoft.graph.fileAttachment", name: "attach.txt",
      contentType: "text/plain", contentBytes: Buffer.from("hello").toString("base64"),
    });
    assert.match(approved.confirmations[0]!, /upload it to your Microsoft mail draft/);
  } finally { await approved.close(); }
  const notDraft = await connected(writable, new Graph(auth, async () => json({ id: "mail", isDraft: false })), "approve");
  try {
    const result = await notDraft.client.callTool({ name: "mail_add_attachment_base64", arguments: {
      messageId: "mail", name: "a.txt", contentBase64: "aGVsbG8=", confirm: true,
    } });
    assert.equal(output(result).code, "NOT_A_DRAFT");
  } finally { await notDraft.close(); }
});

test("base64 attachment returns an ID and parent-bound reusable attachmentRef", async () => {
  const calls: string[] = [];
  const graph = new Graph(auth, async (input, options) => {
    const url = new URL(String(input));
    calls.push(`${options?.method ?? "GET"} ${url.pathname}`);
    if (options?.method === "POST") return json({
      id: "attachment/A+==", contentBytes: "must-not-return", name: "fixture.txt",
    });
    if (url.pathname.endsWith("/attachments/attachment%2FA%2B%3D%3D")) {
      return json({ id: "attachment/A+==", name: "fixture.txt" });
    }
    return json({ id: "fixture-draft", isDraft: true });
  });
  const { client, close } = await connected(writable, graph);
  try {
    const result = await client.callTool({ name: "mail_add_attachment_base64", arguments: {
      messageId: "fixture-draft", name: "fixture.txt", contentBase64: "aGVsbG8=", confirm: true,
    } });
    assert.equal(result.isError, undefined);
    const added = output(result);
    assert.equal(added.success, true);
    assert.equal(added.size, 5);
    assert.equal(added.id, "attachment/A+==");
    assert.match(added.attachmentRef, /^aref:/);
    assert.doesNotMatch(JSON.stringify(added), /must-not-return|contentBytes/);
    const read = await client.callTool({ name: "mail_get_attachment", arguments: {
      messageId: "fixture-draft", attachmentId: added.attachmentRef,
    } });
    assert.equal(read.isError, undefined);
    assert.equal(output(read).id, "attachment/A+==");
    const before = calls.length;
    const wrong = await client.callTool({ name: "mail_get_attachment", arguments: {
      messageId: "another-draft", attachmentId: added.attachmentRef,
    } });
    assert.equal(output(wrong).code, "INVALID_ATTACHMENT_REFERENCE");
    assert.equal(calls.length, before);
  } finally { await close(); }
});

test("missing attachment ID reports an uncertain write instead of a reusable reference", async () => {
  const graph = new Graph(auth, async (_input, options) =>
    options?.method === "POST" ? json({}) : json({ id: "fixture-draft", isDraft: true }));
  const { client, close } = await connected(writable, graph);
  try {
    const result = await client.callTool({ name: "mail_add_attachment_base64", arguments: {
      messageId: "fixture-draft", name: "fixture.txt", contentBase64: "aGVsbG8=", confirm: true,
    } });
    assert.equal(result.isError, true);
    assert.match(output(result).code, /ATTACHMENT_UPLOAD_UNKNOWN|INVALID_GRAPH_RESPONSE/);
    assert.match(output(result).message, /inspect/i);
  } finally { await close(); }
});

test("large Outlook attachments use sequential documented upload ranges without bearer or retry", async () => {
  const calls: { url: string; init?: RequestInit }[] = [];
  const bytes = Buffer.alloc(3 * 1024 * 1024, 7);
  const graph = new Graph(auth, async (input, init) => {
    const url = String(input);
    calls.push({ url, init });
    if (url.startsWith("https://graph.microsoft.com/")) {
      return json({ uploadUrl: "https://outlook.office.com/api/upload?authtoken=secret", nextExpectedRanges: ["0-"] }, 201);
    }
    const headers = new Headers(init?.headers);
    assert.equal(headers.has("authorization"), false);
    assert.equal(init?.redirect, "manual");
    if (calls.length === 2) {
      assert.equal(headers.get("content-range"), `bytes 0-2097151/${bytes.length}`);
      return json({ nextExpectedRanges: ["2097152"] });
    }
    assert.equal(headers.get("content-range"), `bytes 2097152-${bytes.length - 1}/${bytes.length}`);
    return new Response(null, { status: 201 });
  });
  assert.deepEqual(await graph.uploadAttachment("/me/messages/draft", "big.bin", "application/octet-stream", bytes), { success: true, size: bytes.length });
  assert.equal(calls.length, 3);
});

test("unsafe upload session URL and unexpected chunk state never transmit or retry", async () => {
  const bytes = Buffer.alloc(3 * 1024 * 1024);
  let calls = 0;
  const unsafe = new Graph(auth, async () => { calls++; return json({ uploadUrl: "https://evil.example/?secret=hidden" }, 201); });
  await assert.rejects(unsafe.uploadAttachment("/me/messages/draft", "x", "application/octet-stream", bytes), code("UNSAFE_UPLOAD_URL"));
  assert.equal(calls, 1);
  calls = 0;
  const wrong = new Graph(auth, async () => {
    calls++;
    return calls === 1 ? json({ uploadUrl: "https://outlook.office.com/upload?token=hidden", nextExpectedRanges: ["0-"] }, 201)
      : json({ nextExpectedRanges: ["0-"] });
  });
  await assert.rejects(wrong.uploadAttachment("/me/messages/draft", "x", "application/octet-stream", bytes), code("ATTACHMENT_UPLOAD_UNKNOWN"));
  assert.equal(calls, 2);
});

test("shared OneDrive links use Graph and approved file host without leaking bearer or signed URL", async () => {
  const calls: string[] = [];
  const graph = new Graph(auth, async (input, init) => {
    const url = String(input);
    calls.push(url);
    if (url.startsWith("https://graph.microsoft.com/")) {
      assert.match(url, /^https:\/\/graph\.microsoft\.com\/v1\.0\/shares\/u!/);
      assert.equal(new Headers(init?.headers).get("prefer"), "redeemSharingLinkIfNecessary");
      return json({ id: "one", file: {}, size: 5, "@microsoft.graph.downloadUrl": "https://x.files.1drv.com/signed-secret" });
    }
    assert.equal(new Headers(init?.headers).has("authorization"), false);
    return new Response("hello");
  });
  assert.equal((await graph.downloadSharedOneDrive("https://1drv.ms/u/s!shared-secret")).toString(), "hello");
  assert.equal(calls.length, 2);
  await assert.rejects(graph.downloadSharedOneDrive("https://evil.example/share"), code("INVALID_SHARE_LINK"));
});

test("OneDrive downloads reject truncated content", async () => {
  let calls = 0;
  const graph = new Graph(auth, async () => {
    calls++;
    if (calls === 1) return json({ id: "one", name: "x", size: 10, file: {} });
    if (calls === 2) return new Response(null, { status: 302, headers: { location: "https://x.files.1drv.com/signed" } });
    return new Response("short");
  });
  await assert.rejects(graph.downloadBytes("/me/drive/items/one"), (error: unknown) =>
    error instanceof AppError && error.code === "DOWNLOAD_SIZE_MISMATCH"
    && error.details?.expected === 10 && error.details?.actual === 5);
  const shared = new Graph(auth, async (input) => String(input).startsWith("https://graph.microsoft.com/")
    ? json({ id: "one", file: {}, size: 10, "@microsoft.graph.downloadUrl": "https://x.files.1drv.com/signed" })
    : new Response("short"));
  await assert.rejects(shared.downloadSharedOneDrive("https://1drv.ms/u/s!fixture"), (error: unknown) =>
    error instanceof AppError && error.code === "DOWNLOAD_SIZE_MISMATCH"
    && error.details?.expected === 10 && error.details?.actual === 5);
});

test("both OneDrive tools accept the observed content host without forwarding credentials", async (t) => {
  const root = await temporary(t);
  const bytes = Buffer.from("hello MCP test\n");
  const graph = new Graph(auth, async (input, init) => {
    const url = new URL(String(input));
    assert.equal(init?.redirect, "manual");
    if (url.hostname === "graph.microsoft.com") {
      if (url.pathname.endsWith("/content")) return new Response(null, { status: 302, headers: {
        location: "https://my.microsoftpersonalcontent.com/personal/file?sig=secret",
      } });
      return json({ id: "one", name: "sample.txt", size: bytes.length, file: {} });
    }
    assert.equal(url.hostname, "my.microsoftpersonalcontent.com");
    assert.equal(new Headers(init?.headers).has("authorization"), false);
    assert.equal(new Headers(init?.headers).has("cookie"), false);
    return new Response(new Uint8Array(bytes));
  });
  const { client, close, confirmations } = await connected({ ...writable, downloadDir: root }, graph, "approve");
  try {
    const read = await client.callTool({ name: "onedrive_download_file", arguments: { itemId: "one" } });
    assert.notEqual(read.isError, true, JSON.stringify(output(read)));
    assert.equal(output(read).contentBase64, bytes.toString("base64"));
    const saved = await client.callTool({ name: "onedrive_download_to_file", arguments: { itemId: "one", saveAs: "sample.txt" } });
    assert.notEqual(saved.isError, true, JSON.stringify(output(saved)));
    assert.deepEqual(await readFile(join(root, "sample.txt")), bytes);
    assert.equal(confirmations.length, 1);
    assert.doesNotMatch(JSON.stringify(output(read)), /sig=secret|microsoftpersonalcontent/);
  } finally { await close(); }
});

test("new OneDrive host keeps exact metadata sizes and refuses redirect chains, including shared links", async () => {
  for (const shared of [false, true]) {
    for (const failure of ["none", "truncated", "redirect"]) {
      let downloaded = false;
      const graph = new Graph(auth, async (input, init) => {
        if (new URL(String(input)).hostname === "graph.microsoft.com") {
          if (String(input).endsWith("/content")) return new Response(null, { status: 302, headers: {
            location: "https://my.microsoftpersonalcontent.com/signed?secret=hidden",
          } });
          return json({ id: "one", name: "x", size: 5, file: {},
            "@microsoft.graph.downloadUrl": "https://my.microsoftpersonalcontent.com/signed?secret=hidden" });
        }
        downloaded = true;
        assert.equal(new Headers(init?.headers).has("authorization"), false);
        assert.equal(init?.redirect, "manual");
        return failure === "redirect"
          ? new Response(null, { status: 302, headers: { location: "https://evil.example/a" } })
          : new Response(failure === "truncated" ? "four" : "hello");
      });
      const operation = shared
        ? graph.downloadSharedOneDrive("https://1drv.ms/u/s!fixture")
        : graph.downloadBytes("/me/drive/items/one").then((value) => value.bytes);
      if (failure === "none") assert.equal((await operation).toString(), "hello");
      else await assert.rejects(operation, code(failure === "truncated" ? "DOWNLOAD_SIZE_MISMATCH" : "DOWNLOAD_FAILED"));
      assert.equal(downloaded, true);
    }
  }
});

test("external URL and DNS gates reject local, mapped, reserved and mixed addresses", () => {
  for (const url of ["http://example.com/x", "https://localhost/a", "https://127.0.0.1/a",
    "https://[::1]/a", "https://user:pass@example.com/a", "https://example.com/a#secret",
    "https://myhost.internal/a", "file:///etc/passwd"]) {
    assert.throws(() => externalUrl(url), code("UNSAFE_EXTERNAL_URL"));
  }
  for (const ip of ["127.0.0.1", "10.0.0.1", "169.254.169.254", "100.64.0.1", "198.18.0.1",
    "192.0.2.1", "::1", "fc00::1", "fe80::1", "::ffff:8.8.8.8", "64:ff9b::a00:1", "2002::1"]) {
    assert.throws(() => publicAddresses([{ address: ip, family: ip.includes(":") ? 6 : 4 }]), code("UNSAFE_EXTERNAL_ADDRESS"), ip);
  }
  assert.throws(() => publicAddresses([{ address: "8.8.8.8", family: 4 }, { address: "10.0.0.1", family: 4 }]), code("UNSAFE_EXTERNAL_ADDRESS"));
  assert.equal(publicAddresses([{ address: "8.8.8.8", family: 4 }])[0]?.address, "8.8.8.8");
});

function fakeResponse(statusCode: number, headers: Record<string, string>, data = "") {
  return Object.assign(Readable.from([Buffer.from(data)]), { statusCode, headers });
}

test("non-public download access is enabled by default and can be disabled explicitly", () => {
  assert.equal(loadConfig({}).allowNonPublicDownloads, true);
  assert.equal(loadConfig({ M365_ALLOW_NONPUBLIC_DOWNLOADS: "true" }).allowNonPublicDownloads, true);
  assert.equal(loadConfig({ M365_ALLOW_NONPUBLIC_DOWNLOADS: "false" }).allowNonPublicDownloads, false);
  assert.throws(() => loadConfig({ M365_ALLOW_NONPUBLIC_DOWNLOADS: "yes" }), code("CONFIG_ERROR"));
});

test("approved downloads accept proxy, private and public destinations without depending on a proxy service", async () => {
  const cases = [
    { url: "https://external.example.com/file", addresses: [{ address: "198.18.0.66", family: 4 }], expected: "198.18.0.66" },
    { url: "https://external.example.com/file", addresses: [{ address: "2001:2::42", family: 6 }], expected: "2001:2::42" },
    { url: "https://nas.internal/file", addresses: [{ address: "10.0.0.1", family: 4 }], expected: "10.0.0.1" },
    { url: "https://external.example.com/file", addresses: [{ address: "169.254.1.1", family: 4 }], expected: "169.254.1.1" },
    { url: "https://external.example.com/file", addresses: [{ address: "8.8.8.8", family: 4 }], expected: "8.8.8.8" },
    { url: "https://127.0.0.1/file", addresses: [{ address: "127.0.0.1", family: 4 }], expected: "127.0.0.1" },
    { url: "https://[::1]/file", addresses: [{ address: "::1", family: 6 }], expected: "::1" },
  ];
  for (const fixture of cases) {
    const events: string[] = [];
    const bytes = await downloadExternal(fixture.url, async (origin) => {
      events.push(`approve ${origin}`);
    }, {
      resolve: async () => { events.push("resolve"); return fixture.addresses; },
      get: async (_url, address) => {
        events.push(`connect ${address.address}`);
        return fakeResponse(200, { "content-type": "application/octet-stream" }, "fixture") as never;
      },
    }, undefined, { allowNonPublic: true });
    assert.equal(bytes.toString(), "fixture");
    assert.match(events[0]!, /^approve https:/);
    assert.equal(events.at(-1), `connect ${fixture.expected}`);
  }
});

test("downloads try another resolved address after a connection failure without reapproving the origin", async () => {
  const events: string[] = [];
  const bytes = await downloadExternal("https://external.example.com/file", async (origin) => {
    events.push(`approve ${origin}`);
  }, {
    resolve: async () => [
      { address: "2606:4700:4700::1111", family: 6 },
      { address: "8.8.8.8", family: 4 },
    ],
    get: async (_url, address) => {
      events.push(`connect ${address.address}`);
      if (address.family === 6) throw new Error("IPv6 connection failed");
      return fakeResponse(200, { "content-type": "application/octet-stream" }, "fixture") as never;
    },
  }, undefined, { allowNonPublic: true });
  assert.equal(bytes.toString(), "fixture");
  assert.deepEqual(events, [
    "approve https://external.example.com", "connect 2606:4700:4700::1111", "connect 8.8.8.8",
  ]);
  let calls = 0;
  await assert.rejects(downloadExternal("https://external.example.com/file", async () => {}, {
    resolve: async () => [{ address: "8.8.8.8", family: 4 }, { address: "1.1.1.1", family: 4 }],
    get: async () => { calls++; return fakeResponse(403, {}) as never; },
  }, undefined, { allowNonPublic: true }), code("EXTERNAL_HTTP_ERROR"));
  assert.equal(calls, 1);
  calls = 0;
  await assert.rejects(downloadExternal("https://external.example.com/file", async () => {}, {
    resolve: async () => [{ address: "8.8.8.8", family: 4 }, { address: "1.1.1.1", family: 4 }],
    get: async (_url, _address, _signal, connected) => {
      calls++;
      connected();
      throw new Error("connection lost after TLS handshake");
    },
  }, undefined, { allowNonPublic: true }), code("EXTERNAL_DOWNLOAD_FAILED"));
  assert.equal(calls, 1);
  const cancelled = new AbortController();
  calls = 0;
  await assert.rejects(downloadExternal("https://external.example.com/file", async () => {}, {
    resolve: async () => [{ address: "8.8.8.8", family: 4 }, { address: "1.1.1.1", family: 4 }],
    get: async () => { calls++; cancelled.abort(); throw new Error("cancelled"); },
  }, cancelled.signal, { allowNonPublic: true }), code("OPERATION_CANCELLED"));
  assert.equal(calls, 1);
});

test("a connection attempt times out after ten seconds before trying another address", async (t) => {
  t.mock.timers.enable({ apis: ["setTimeout"] });
  let calls = 0;
  const result = downloadExternal("https://external.example.com/file", async () => {}, {
    resolve: async () => [{ address: "8.8.8.8", family: 4 }, { address: "1.1.1.1", family: 4 }],
    get: async (_url, _address, signal) => {
      calls++;
      if (calls === 1) return new Promise((_resolve, reject) => {
        signal.addEventListener("abort", () => reject(new Error("timed out")), { once: true });
      });
      return fakeResponse(200, { "content-type": "application/octet-stream" }, "fixture") as never;
    },
  }, undefined, { allowNonPublic: true });
  await new Promise<void>((resolve) => setImmediate(resolve));
  assert.equal(calls, 1);
  t.mock.timers.tick(9_999);
  assert.equal(calls, 1);
  t.mock.timers.tick(1);
  assert.equal((await result).toString(), "fixture");
  assert.equal(calls, 2);
});

test("the connection timeout ends after TLS connects, not while waiting for response headers", async (t) => {
  t.mock.timers.enable({ apis: ["setTimeout"] });
  let release!: () => void;
  const headers = new Promise<void>((resolve) => { release = resolve; });
  let attemptSignal: AbortSignal | undefined;
  const result = downloadExternal("https://external.example.com/file", async () => {}, {
    resolve: async () => [{ address: "8.8.8.8", family: 4 }],
    get: async (_url, _address, signal, connected) => {
      attemptSignal = signal;
      connected();
      await headers;
      return fakeResponse(200, { "content-type": "application/octet-stream" }, "fixture") as never;
    },
  }, undefined, { allowNonPublic: true });
  await new Promise<void>((resolve) => setImmediate(resolve));
  assert.ok(attemptSignal);
  t.mock.timers.tick(10_000);
  assert.equal(attemptSignal.aborted, false);
  release();
  assert.equal((await result).toString(), "fixture");
});

test("relaxed downloads still approve redirects and refuse malformed DNS and unsafe URL syntax", async () => {
  const approvals: string[] = [];
  let requests = 0;
  const bytes = await downloadExternal("https://external.example.com/file", async (origin) => { approvals.push(origin); }, {
    resolve: async () => [{ address: "8.8.8.8", family: 4 }],
    get: async (_url, address) => {
      requests++;
      if (requests === 1) return fakeResponse(302, { location: "https://127.0.0.1/private" }) as never;
      assert.equal(address.address, "127.0.0.1");
      return fakeResponse(200, { "content-type": "application/octet-stream" }, "fixture") as never;
    },
  }, undefined, { allowNonPublic: true });
  assert.equal(bytes.toString(), "fixture");
  assert.deepEqual(approvals, ["https://external.example.com", "https://127.0.0.1"]);
  for (const url of ["http://localhost/file", "file:///etc/passwd", "https://user:pass@localhost/a", "https://localhost/a#fragment"]) {
    assert.throws(() => externalUrl(url, true), code("UNSAFE_EXTERNAL_URL"));
  }
  await assert.rejects(downloadExternal("https://external.example.com/file", async () => {}, {
    resolve: async () => [{ address: "not-an-address", family: 4 }],
    get: async () => { throw new Error("must not connect"); },
  }, undefined, { allowNonPublic: true }), code("UNSAFE_EXTERNAL_ADDRESS"));
  await assert.rejects(downloadExternal("https://external.example.com/file", async () => {}, {
    resolve: async () => [{ address: "127.0.0.1", family: 6 }],
    get: async () => { throw new Error("must not connect"); },
  }, undefined, { allowNonPublic: true }), code("UNSAFE_EXTERNAL_ADDRESS"));
  await assert.rejects(downloadExternal("https://external.example.com/file", async () => {}, {
    resolve: async () => [{ address: "8.8.8.8", family: 4 }, { address: "169.254.1.1", family: 4 }],
    get: async () => { throw new Error("must not connect"); },
  }, undefined, { allowNonPublic: false }), code("UNSAFE_EXTERNAL_ADDRESS"));
});

test("local download still needs explicit approval and discloses the relaxed policy", async (t) => {
  const root = await temporary(t);
  const graph = new Graph(auth, async () => { throw new Error("must not use Graph"); });
  const relaxed = await connected({ ...writable, downloadDir: root, allowNonPublicDownloads: true }, graph, "decline");
  try {
    const result = await relaxed.client.callTool({ name: "shared_download_url", arguments: {
      url: "https://127.0.0.1/private", saveAs: "fixture.txt",
    } });
    assert.equal(output(result).code, "HUMAN_APPROVAL_DECLINED");
    assert.match(relaxed.confirmations[0]!, /local|private/i);
    await assert.rejects(readFile(join(root, "fixture.txt")));
  } finally { await relaxed.close(); }
  const strict = await connected({ ...writable, downloadDir: root, allowNonPublicDownloads: false }, graph, "approve");
  try {
    const result = await strict.client.callTool({ name: "shared_download_url", arguments: {
      url: "https://127.0.0.1/private", saveAs: "fixture.txt",
    } });
    assert.equal(output(result).code, "UNSAFE_EXTERNAL_URL");
    assert.equal(strict.confirmations.length, 0);
  } finally { await strict.close(); }
});

test("local HTTPS works without proxy environment and still enforces certificate trust", async (t) => {
  const openssl = spawnSync("openssl", ["version"], { stdio: "ignore" });
  if (openssl.error?.code === "ENOENT") return t.skip("OpenSSL is unavailable");
  assert.equal(openssl.status, 0);
  const root = await temporary(t);
  const key = join(root, "fixture.key");
  const cert = join(root, "fixture.crt");
  const opensslConfig = join(root, "fixture-openssl.cnf");
  await writeFile(opensslConfig, [
    "[req]", "distinguished_name=dn", "x509_extensions=extensions", "[dn]",
    "[extensions]", "subjectAltName=IP:127.0.0.1",
  ].join("\n"));
  execFileSync("openssl", [
    "req", "-x509", "-newkey", "rsa:2048", "-nodes", "-keyout", key, "-out", cert,
    "-days", "1", "-subj", "/CN=localhost", "-config", opensslConfig,
  ], { stdio: "ignore" });
  let observedHeaders: { authorization: string | undefined; cookie: string | undefined } | undefined;
  const server = createServer({ key: await readFile(key), cert: await readFile(cert) }, (request, response) => {
    observedHeaders = { authorization: request.headers.authorization, cookie: request.headers.cookie };
    response.writeHead(200, { "content-type": "application/octet-stream" }).end("MCP self-test");
  });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  t.after(() => new Promise<void>((resolve, reject) => server.close((error) => error ? reject(error) : resolve())));
  const address = server.address();
  assert.ok(address && typeof address === "object");
  const url = `https://127.0.0.1:${address.port}/file`;
  const script = `
    import { downloadExternal } from "./src/external-download.ts";
    import { AppError } from "./src/errors.ts";
    try {
      const bytes = await downloadExternal(process.argv[1], async () => {}, undefined, undefined, { allowNonPublic: true });
      console.log(JSON.stringify({ ok: true, text: bytes.toString("utf8") }));
    } catch (error) {
      console.log(JSON.stringify({ ok: false, code: error instanceof AppError ? error.code : "UNEXPECTED" }));
      process.exitCode = 1;
    }
  `;
  const run = async (trust: boolean) => {
    const env: NodeJS.ProcessEnv = { PATH: process.env.PATH, HOME: root, TMPDIR: root };
    if (trust) env.NODE_EXTRA_CA_CERTS = cert;
    const child = spawn(process.execPath, ["--import", "tsx", "--input-type=module", "-e", script, url], {
      cwd: fileURLToPath(new URL("../", import.meta.url)), env,
    });
    let stdout = "";
    let stderr = "";
    child.stdout.setEncoding("utf8").on("data", (chunk: string) => { stdout += chunk; });
    child.stderr.setEncoding("utf8").on("data", (chunk: string) => { stderr += chunk; });
    const [status] = await once(child, "close");
    assert.ok(stdout.trim(), stderr);
    return { status, result: JSON.parse(stdout) };
  };
  assert.deepEqual(await run(false), {
    status: 1, result: { ok: false, code: "EXTERNAL_DOWNLOAD_FAILED" },
  });
  assert.deepEqual(await run(true), {
    status: 0, result: { ok: true, text: "MCP self-test" },
  });
  assert.deepEqual(observedHeaders, { authorization: undefined, cookie: undefined });
});

test("external download approves before DNS, pins validated addresses, and reapproves cross-origin redirects", async () => {
  const events: string[] = [];
  const bytes = await downloadExternal("https://first.example.com/path?secret=hidden", async (origin) => {
    events.push(`approve ${origin}`);
  }, {
    resolve: async (host) => { events.push(`resolve ${host}`); return [{ address: "8.8.8.8", family: 4 }]; },
    get: async (url, address) => {
      events.push(`get ${url.origin} ${address.address}`);
      return (url.hostname === "first.example.com"
        ? fakeResponse(302, { location: "https://second.example.com/file?sig=secret" })
        : fakeResponse(200, { "content-type": "application/octet-stream" }, "file")) as never;
    },
  });
  assert.equal(bytes.toString(), "file");
  assert.deepEqual(events, [
    "approve https://first.example.com", "resolve first.example.com", "get https://first.example.com 8.8.8.8",
    "approve https://second.example.com", "resolve second.example.com", "get https://second.example.com 8.8.8.8",
  ]);
});

test("external downloader refuses private redirect, unsafe DNS, HTML and oversized responses", async () => {
  let requests = 0;
  const resolve = async () => [{ address: "8.8.8.8", family: 4 }];
  const approve = async () => {};
  await assert.rejects(downloadExternal("https://one.example.com/file", approve, {
    resolve, get: async () => { requests++; return fakeResponse(302, { location: "https://127.0.0.1/private" }) as never; },
  }), code("UNSAFE_EXTERNAL_URL"));
  assert.equal(requests, 1);
  await assert.rejects(downloadExternal("https://one.example.com/file", approve, {
    resolve: async () => [{ address: "10.0.0.1", family: 4 }],
    get: async () => { throw new Error("must not connect"); },
  }), code("UNSAFE_EXTERNAL_ADDRESS"));
  for (const response of [
    fakeResponse(200, { "content-type": "text/html" }, "<html>login</html>"),
    fakeResponse(200, { "content-length": String(MAX_LOCAL_FILE_BYTES + 1) }),
    fakeResponse(200, { "content-type": "application/octet-stream" }, "<!doctype html><html>login</html>"),
  ]) {
    await assert.rejects(downloadExternal("https://one.example.com/file", approve, {
      resolve, get: async () => response as never,
    }), (error) => error instanceof AppError && ["EXTERNAL_LANDING_PAGE", "FILE_TOO_LARGE"].includes(error.code));
  }
  await assert.rejects(downloadExternal("https://one.example.com/file", approve, {
    resolve, get: async () => fakeResponse(200, { "content-encoding": "gzip" }, "encoded") as never,
  }), code("UNSUPPORTED_CONTENT_ENCODING"));
  await assert.rejects(downloadExternal("https://one.example.com/file", approve, {
    resolve, get: async () => fakeResponse(200, { "content-length": "10" }, "short") as never,
  }), (error: unknown) =>
    error instanceof AppError && error.code === "DOWNLOAD_SIZE_MISMATCH"
    && error.details?.expected === 10 && error.details?.actual === 5);
});

test("a declined redirect is never resolved or connected", async () => {
  const resolved: string[] = [];
  await assert.rejects(downloadExternal("https://one.example.com/file", async (origin) => {
    if (origin === "https://two.example.com") throw new AppError("HUMAN_APPROVAL_DECLINED", "declined");
  }, {
    resolve: async (host) => { resolved.push(host); return [{ address: "8.8.8.8", family: 4 }]; },
    get: async () => fakeResponse(302, { location: "https://two.example.com/file" }) as never,
  }), code("HUMAN_APPROVAL_DECLINED"));
  assert.deepEqual(resolved, ["one.example.com"]);
});

test("cancelled file writes and uploads do not create or transmit a new file", async (t) => {
  const root = await temporary(t);
  const signal = AbortSignal.abort();
  await assert.rejects(new LocalFiles(root).save("x", Buffer.from("data"), signal), code("OPERATION_CANCELLED"));
  await assert.rejects(readFile(join(root, "x")));
  let calls = 0;
  const graph = new Graph(auth, async () => { calls++; return json({}); });
  await assert.rejects(graph.uploadAttachment("/me/messages/draft", "x", "application/octet-stream", Buffer.from("data"), signal), code("OPERATION_CANCELLED"));
  assert.equal(calls, 0);
});

test("contact search fills pages across Graph pages without dropping matches", async () => {
  let calls = 0;
  const graph = new Graph(auth, async (input) => {
    calls++;
    const token = new URL(String(input)).searchParams.get("$skiptoken");
    if (token === null) return json({
      value: [{ id: "one", displayName: "Alice One" }, { id: "other", displayName: "Bob" }],
      "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/contacts?$skiptoken=2",
    });
    if (token === "2") return json({
      value: [{ id: "two", displayName: "Alice Two" }, { id: "three", displayName: "Alice Three" }],
      "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/contacts?$skiptoken=3",
    });
    return json({ value: [{ id: "four", displayName: "Alice Four" }] });
  });
  const { client, close } = await connected(writable, graph);
  try {
    const first = output(await client.callTool({ name: "contacts_search", arguments: { query: "alice", pageSize: 2 } }));
    assert.deepEqual(first.items.map((item: { id: string }) => item.id), ["one", "two"]);
    assert.ok(first.nextCursor);
    assert.equal(calls, 2);
    const wrong = await client.callTool({ name: "contacts_search", arguments: { query: "bob", cursor: first.nextCursor } });
    assert.equal(output(wrong).code, "INVALID_CURSOR");
    assert.equal(calls, 2);
    const second = output(await client.callTool({ name: "contacts_search", arguments: { query: "alice", pageSize: 1, cursor: first.nextCursor } }));
    assert.deepEqual(second.items.map((item: { id: string }) => item.id), ["three"]);
    assert.ok(second.nextCursor);
    assert.equal(calls, 2);
    const third = output(await client.callTool({ name: "contacts_search", arguments: { query: "alice", pageSize: 1, cursor: second.nextCursor } }));
    assert.deepEqual(third.items.map((item: { id: string }) => item.id), ["four"]);
    assert.equal(third.nextCursor, undefined);
    assert.equal(calls, 3);
  } finally { await close(); }
});

test("calendar search fills a page across empty Graph pages and binds its cursor to the range", async () => {
  const graph = new Graph(auth, async (input) => {
    const token = new URL(String(input)).searchParams.get("$skiptoken");
    if (token === null) return json({
      value: [{ id: "other", subject: "Unrelated" }],
      "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/calendar/calendarView?$skiptoken=2",
    });
    return json({
      value: [{ id: "one", subject: "Planning" }, { id: "two", location: { displayName: "Planning room" } }],
    });
  });
  const { client, close } = await connected(writable, graph);
  const range = { start: "2026-11-05T00:00:00Z", end: "2026-11-06T00:00:00Z", query: "planning" };
  try {
    const first = output(await client.callTool({ name: "calendar_search_events", arguments: { ...range, pageSize: 1 } }));
    assert.deepEqual(first.items.map((item: { id: string }) => item.id), ["one"]);
    assert.ok(first.nextCursor);
    const wrong = await client.callTool({ name: "calendar_search_events", arguments: {
      ...range, end: "2026-11-07T00:00:00Z", cursor: first.nextCursor,
    } });
    assert.equal(output(wrong).code, "INVALID_CURSOR");
    const second = output(await client.callTool({ name: "calendar_search_events", arguments: {
      ...range, pageSize: 1, cursor: first.nextCursor,
    } }));
    assert.deepEqual(second.items.map((item: { id: string }) => item.id), ["two"]);
    assert.equal(second.nextCursor, undefined);
  } finally { await close(); }
});

test("filtered searches stop after ten Graph pages and return a resumable cursor", async () => {
  let calls = 0;
  const graph = new Graph(auth, async (input) => {
    calls++;
    const index = Number(new URL(String(input)).searchParams.get("$skiptoken") ?? "0");
    return json({
      value: index === 11 ? [{ id: "match", displayName: "Alice" }] : [{ id: `other-${index}`, displayName: "Bob" }],
      ...(index < 11 ? { "@odata.nextLink": `https://graph.microsoft.com/v1.0/me/contacts?$skiptoken=${index + 1}` } : {}),
    });
  });
  const { client, close } = await connected(writable, graph);
  try {
    const first = output(await client.callTool({ name: "contacts_search", arguments: { query: "alice", pageSize: 1 } }));
    assert.deepEqual(first.items, []);
    assert.ok(first.nextCursor);
    assert.equal(calls, 10);
    const second = output(await client.callTool({ name: "contacts_search", arguments: {
      query: "alice", pageSize: 1, cursor: first.nextCursor,
    } }));
    assert.deepEqual(second.items.map((item: { id: string }) => item.id), ["match"]);
    assert.equal(second.nextCursor, undefined);
    assert.equal(calls, 12);
  } finally { await close(); }
});

test("new send and calendar operations honor the external-send gate", async () => {
  let calls = 0;
  const { client, close } = await connected({ ...writable, allowExternalSend: false }, new Graph(auth, async () => {
    calls++;
    return json({});
  }));
  try {
    for (const [name, args] of [
      ["mail_send_draft", { messageId: "draft", confirm: true }],
      ["mail_reply", { messageId: "one", confirm: true }],
      ["mail_forward", { messageId: "one", to: ["a@example.com"], confirm: true }],
      ["calendar_respond_event", { eventId: "one", response: "accept", confirm: true }],
    ] as const) {
      const result = await client.callTool({ name, arguments: args });
      assert.equal(output(result).code, "EXTERNAL_SEND_DISABLED");
    }
    assert.equal(calls, 0);
  } finally { await close(); }
});

test("base64 input is bounded and canonical before Graph is contacted", async () => {
  let calls = 0;
  const { client, close } = await connected(writable, new Graph(auth, async () => { calls++; return json({}); }));
  try {
    for (const contentBase64 of ["Zh==", "not-base64", Buffer.alloc(MAX_FILE_BYTES + 1).toString("base64")]) {
      const result = await client.callTool({ name: "mail_add_attachment_base64", arguments: {
        messageId: "draft", name: "x", contentBase64, confirm: true,
      } });
      assert.equal(result.isError, true);
    }
    assert.equal(calls, 0);
  } finally { await close(); }
});
