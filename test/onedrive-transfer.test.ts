import assert from "node:assert/strict";
import { constants } from "node:fs";
import { mkdtemp, open, rename, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";
import { createHash } from "node:crypto";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { ElicitRequestSchema } from "@modelcontextprotocol/sdk/types.js";
import { AppError } from "../src/errors.js";
import { Graph } from "../src/graph.js";
import { LocalFiles } from "../src/local-files.js";
import { createMcpServer } from "../src/tools.js";

const auth = { getToken: async () => "synthetic-bearer" };
const json = (value: unknown, status = 200) => new Response(JSON.stringify(value), { status });
const code = (expected: string) => (error: unknown) => error instanceof AppError && error.code === expected;
const output = (result: { content?: unknown }) => {
  assert.ok(Array.isArray(result.content));
  return JSON.parse(result.content[0].text);
};
const chunkSize = 10 * 320 * 1024;
const uploadUrl = "https://my.microsoftpersonalcontent.com/upload?sig=secret-never-return";
const memorySource = (bytes: Buffer) => ({
  size: bytes.length,
  readChunk: async (start: number, length: number) => bytes.subarray(start, start + length),
  verify: async () => {},
});

async function temporary(t: { after: (fn: () => Promise<void>) => void }) {
  const root = await mkdtemp(join(tmpdir(), "m365-transfer-test-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  return root;
}

async function connected(root: string, graph: Graph, response?: "approve" | "decline", onApproval?: () => Promise<void>) {
  const server = createMcpServer({ allowWrite: true, allowExternalSend: false, downloadDir: root }, graph);
  const client = new Client({ name: "test-client", version: "1.0.0" },
    response ? { capabilities: { elicitation: { form: {} } } } : {});
  const confirmations: string[] = [];
  if (response) {
    client.setRequestHandler(ElicitRequestSchema, async (request) => {
      confirmations.push(request.params.message);
      if (onApproval) await onApproval();
      return response === "approve" ? { action: "accept", content: { approve: true } } : { action: "decline" };
    });
  }
  const [a, b] = InMemoryTransport.createLinkedPair();
  await server.connect(a);
  await client.connect(b);
  return { client, confirmations, close: async () => { await client.close(); await server.close(); } };
}

test("OneDrive upload session streams ordered bounded fragments without leaking its URL or bearer", async () => {
  const bytes = Buffer.alloc(chunkSize + 23, 0x5a);
  const ranges: string[] = [];
  const uploaded: Buffer[] = [];
  const graph = new Graph(auth, async (input, options) => {
    const url = new URL(String(input));
    if (url.hostname === "graph.microsoft.com") {
      assert.equal(url.pathname, "/v1.0/me/drive/items/folder:/fixture.bin:/createUploadSession");
      assert.equal(options?.method, "POST");
      assert.deepEqual(JSON.parse(String(options?.body)), {
        item: { "@microsoft.graph.conflictBehavior": "fail", name: "fixture.bin" },
      });
      return json({ uploadUrl, nextExpectedRanges: ["0-"] });
    }
    const headers = new Headers(options?.headers);
    assert.equal(url.hostname, "my.microsoftpersonalcontent.com");
    assert.equal(options?.redirect, "manual");
    assert.equal(headers.has("authorization"), false);
    const range = headers.get("content-range");
    assert.ok(range);
    ranges.push(range);
    const sent = Buffer.from(options?.body as ArrayBuffer);
    uploaded.push(sent);
    assert.equal(headers.get("content-length"), String(sent.length));
    assert.ok(sent.length <= chunkSize);
    return ranges.length === 1
      ? json({ nextExpectedRanges: [`${chunkSize}-`] }, 202)
      : json({ id: "fixture-id", name: "fixture.bin", size: bytes.length, file: {} }, 201);
  });
  const result = await graph.uploadOneDrive("/me/drive/items/folder", "fixture.bin", memorySource(bytes));
  assert.deepEqual(ranges, [
    `bytes 0-${chunkSize - 1}/${bytes.length}`,
    `bytes ${chunkSize}-${bytes.length - 1}/${bytes.length}`,
  ]);
  assert.equal(result.size, bytes.length);
  assert.deepEqual(Buffer.concat(uploaded), bytes);
  assert.equal(result.sha256, createHash("sha256").update(bytes).digest("hex"));
  assert.doesNotMatch(JSON.stringify(result), /secret-never-return|synthetic-bearer/);
});

test("empty uploads use conflict-fail item creation and never overwrite", async () => {
  let calls = 0;
  const graph = new Graph(auth, async (input, options) => {
    calls++;
    assert.equal(new URL(String(input)).pathname, "/v1.0/me/drive/root/children");
    assert.equal(options?.method, "POST");
    assert.deepEqual(JSON.parse(String(options?.body)), {
      name: "empty.bin", file: {}, "@microsoft.graph.conflictBehavior": "fail",
    });
    return calls === 1 ? json({ id: "empty", name: "empty.bin", size: 0, file: {} }, 201)
      : json({ error: { code: "nameAlreadyExists" } }, 409);
  });
  const result = await graph.uploadOneDrive("/me/drive/root", "empty.bin", memorySource(Buffer.alloc(0)));
  assert.equal(result.size, 0);
  await assert.rejects(graph.uploadOneDrive("/me/drive/root", "empty.bin", memorySource(Buffer.alloc(0))), code("GRAPH_HTTP_409"));
  assert.equal(calls, 2);
});

test("unsafe upload URLs are refused and failed final chunks are never retried", async () => {
  for (const unsafe of [
    "https://my.microsoftpersonalcontent.com.evil.example/upload",
    "https://evil.example/upload", "http://my.microsoftpersonalcontent.com/upload",
    "https://user@my.microsoftpersonalcontent.com/upload",
    "https://my.microsoftpersonalcontent.com:444/upload",
    "https://.up.1drv.com/upload",
  ]) {
    let calls = 0;
    const graph = new Graph(auth, async () => {
      calls++;
      return json({ uploadUrl: unsafe, nextExpectedRanges: ["0-"] });
    });
    await assert.rejects(graph.uploadOneDrive("/me/drive/root", "fixture.bin", memorySource(Buffer.from("x"))), code("UNSAFE_UPLOAD_URL"));
    assert.equal(calls, 1);
  }
  const methods: string[] = [];
  const graph = new Graph(auth, async (input, options) => {
    const url = new URL(String(input));
    if (url.hostname === "graph.microsoft.com") return json({ uploadUrl, nextExpectedRanges: ["0-"] });
    methods.push(options?.method ?? "GET");
    if (options?.method === "PUT") throw new Error("Synthetic network error with secret-never-return");
    return new Response(null, { status: 204 });
  });
  await assert.rejects(graph.uploadOneDrive("/me/drive/root", "fixture.bin", memorySource(Buffer.from("x"))), code("ONEDRIVE_UPLOAD_UNKNOWN"));
  assert.deepEqual(methods, ["PUT", "DELETE"]);
});

test("a changed file stops further fragments and cancels the private upload session", async () => {
  const bytes = Buffer.alloc(chunkSize + 1, 0x71);
  let uploaded = false;
  const methods: string[] = [];
  const source = {
    ...memorySource(bytes),
    verify: async () => {
      if (uploaded) throw new AppError("LOCAL_FILE_CHANGED", "Fixture changed");
    },
  };
  const graph = new Graph(auth, async (input, options) => {
    const url = new URL(String(input));
    if (url.hostname === "graph.microsoft.com") return json({ uploadUrl, nextExpectedRanges: ["0-"] });
    methods.push(options?.method ?? "GET");
    assert.equal(new Headers(options?.headers).has("authorization"), false);
    if (options?.method === "PUT") {
      uploaded = true;
      return json({ nextExpectedRanges: [`${chunkSize}-`] }, 202);
    }
    return new Response(null, { status: 204 });
  });
  await assert.rejects(graph.uploadOneDrive("/me/drive/root", "fixture.bin", source), code("LOCAL_FILE_CHANGED"));
  assert.deepEqual(methods, ["PUT", "DELETE"]);
});

test("unexpected upload ranges and cancellation stop without retry and clean up the session", async () => {
  for (const cancelled of [false, true]) {
    const controller = new AbortController();
    const methods: string[] = [];
    const graph = new Graph(auth, async (input, options) => {
      if (new URL(String(input)).hostname === "graph.microsoft.com") {
        return json({ uploadUrl, nextExpectedRanges: ["0-"] });
      }
      methods.push(options?.method ?? "GET");
      assert.equal(new Headers(options?.headers).has("authorization"), false);
      if (options?.method === "PUT") {
        if (cancelled) controller.abort();
        return json({ nextExpectedRanges: [cancelled ? `${chunkSize}-` : "99-"] }, 202);
      }
      return new Response(null, { status: 204 });
    });
    await assert.rejects(
      graph.uploadOneDrive("/me/drive/root", "fixture.bin", memorySource(Buffer.alloc(chunkSize + 1)), controller.signal),
      code(cancelled ? "OPERATION_CANCELLED" : "ONEDRIVE_UPLOAD_FAILED"),
    );
    assert.deepEqual(methods, ["PUT", "DELETE"]);
  }
});

test("failed upload-session cleanup reports an uncertain outcome without exposing the URL", async () => {
  const methods: string[] = [];
  const graph = new Graph(auth, async (input, options) => {
    if (new URL(String(input)).hostname === "graph.microsoft.com") {
      return json({ uploadUrl, nextExpectedRanges: ["0-"] });
    }
    methods.push(options?.method ?? "GET");
    if (options?.method === "PUT") return json({ nextExpectedRanges: ["99-"] }, 202);
    throw new Error("private secret-never-return");
  });
  await assert.rejects(
    graph.uploadOneDrive("/me/drive/root", "fixture.bin", memorySource(Buffer.alloc(chunkSize + 1))),
    (error: unknown) => {
      assert.ok(error instanceof AppError);
      assert.equal(error.code, "ONEDRIVE_UPLOAD_UNKNOWN");
      assert.doesNotMatch(error.message, /secret-never-return|https:|synthetic-bearer/);
      return true;
    },
  );
  assert.deepEqual(methods, ["PUT", "DELETE"]);
});

test("local upload sources safely stream files beyond 1 GiB and detect replacement or mutation", async (t) => {
  const root = await temporary(t);
  const file = await open(join(root, "large.bin"), constants.O_WRONLY | constants.O_CREAT | constants.O_EXCL, 0o600);
  await file.truncate(5 * 1024 * 1024 * 1024 + 1);
  await file.close();
  const files = new LocalFiles(root);
  const source = await files.openForUpload("large.bin");
  try {
    assert.equal(source.size, 5 * 1024 * 1024 * 1024 + 1);
    assert.equal((await source.readChunk(source.size - 1, 1)).length, 1);
    await writeFile(join(root, "large.bin"), "changed");
    await assert.rejects(source.verify(), code("LOCAL_FILE_CHANGED"));
  } finally { await source.close(); }
  await symlink(join(root, "large.bin"), join(root, "alias.bin"));
  await assert.rejects(files.openForUpload("alias.bin"), code("LOCAL_READ_FAILED"));
  await assert.rejects(files.openForUpload("../large.bin"), code("INVALID_FILENAME"));
  const replacement = await files.openForUpload("large.bin");
  try {
    await writeFile(join(root, "replacement.bin"), "changed");
    await rename(join(root, "replacement.bin"), join(root, "large.bin"));
    await assert.rejects(replacement.verify(), code("LOCAL_FILE_CHANGED"));
  } finally { await replacement.close(); }
});

test("a local file replaced during approval is never uploaded", async (t) => {
  const root = await temporary(t);
  await writeFile(join(root, "local.txt"), "before");
  const effects: string[] = [];
  const graph = new Graph(auth, async (_input, options) => {
    if (options?.method === "POST") effects.push("write");
    return json({ id: "folder", name: "Fixture folder", folder: {} });
  });
  const { client, close } = await connected(root, graph, "approve", async () => {
    await writeFile(join(root, "replacement.txt"), "after");
    await rename(join(root, "replacement.txt"), join(root, "local.txt"));
  });
  try {
    const result = await client.callTool({ name: "onedrive_upload_from_download", arguments: {
      localFileName: "local.txt", parentId: "folder", confirm: true,
    } });
    assert.equal(result.isError, true);
    assert.equal(output(result).code, "LOCAL_FILE_CHANGED");
    assert.deepEqual(effects, []);
  } finally { await close(); }
});

test("both transfer tools require confirm and real approval before reading bytes or writing OneDrive", async (t) => {
  const root = await temporary(t);
  await writeFile(join(root, "local.txt"), "local fixture");
  const effects: string[] = [];
  const graph = new Graph(auth, async (input, options) => {
    const url = new URL(String(input));
    if (url.hostname !== "graph.microsoft.com") {
      effects.push("upload");
      const body = Buffer.from(options?.body as ArrayBuffer);
      return json({ id: "uploaded", name: "destination.txt", size: body.length, file: {} }, 201);
    }
    if (url.pathname.endsWith("/$value")) {
      effects.push("read-attachment-bytes");
      return new Response("mail fixture");
    }
    if (url.pathname.includes("/attachments/")) {
      return json({ id: "attachment", name: "original.txt", size: 197, "@odata.type": "#microsoft.graph.fileAttachment" });
    }
    if (url.pathname.endsWith("/createUploadSession")) {
      effects.push("create-session");
      return json({ uploadUrl, nextExpectedRanges: ["0-"] });
    }
    return json({ id: "folder", name: "Fixture folder", folder: {} });
  });
  const calls = [
    ["mail_save_attachment_to_onedrive", {
      messageId: "mail", attachmentId: "attachment", parentId: "folder", name: "destination.txt", confirm: true,
    }],
    ["onedrive_upload_from_download", {
      localFileName: "local.txt", parentId: "folder", name: "destination.txt", confirm: true,
    }],
  ] as const;
  for (const response of [undefined, "decline"] as const) {
    const { client, close } = await connected(root, graph, response);
    try {
      for (const [name, args] of calls) {
        const result = await client.callTool({ name, arguments: args });
        assert.equal(result.isError, true);
        assert.match(output(result).code, /HUMAN_APPROVAL_(UNAVAILABLE|DECLINED)/);
      }
      assert.deepEqual(effects, []);
    } finally { await close(); }
  }
  const approved = await connected(root, graph, "approve");
  try {
    for (const [name, args] of calls) {
      const withoutConfirm = { ...args };
      delete (withoutConfirm as { confirm?: boolean }).confirm;
      assert.equal((await approved.client.callTool({ name, arguments: withoutConfirm })).isError, true);
      const result = await approved.client.callTool({ name, arguments: args });
      assert.equal(result.isError, undefined, JSON.stringify(output(result)));
      assert.equal(output(result).name, "destination.txt");
    }
    assert.equal(approved.confirmations.length, 2);
    assert.match(approved.confirmations[0]!, /Fixture folder/);
    assert.match(approved.confirmations[1]!, /local\.txt/);
    assert.deepEqual(effects, ["read-attachment-bytes", "create-session", "upload", "create-session", "upload"]);
  } finally { await approved.close(); }
});
