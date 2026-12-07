import assert from "node:assert/strict";
import { test } from "node:test";
import { Graph, MAX_FILE_BYTES, downloadUrl, graphUrl, retryDelay, scrub } from "../src/graph.js";
import { AppError, publicError } from "../src/errors.js";

const auth = { getToken: async () => "mock-bearer-not-a-real-token" };
const json = (value: unknown, status = 200, headers?: HeadersInit) =>
  new Response(JSON.stringify(value), { status, headers });
const graphBase = "https://graph.microsoft.com/v1.0";
const isCode = (code: string) => (error: unknown) => error instanceof AppError && error.code === code;

test("Graph URL gate refuses foreign services, credentials, non-v1 paths and fragments", () => {
  for (const url of [
    "https://evil.example/v1.0/me/messages", "https://graph.microsoft.com.evil.example/v1.0/me/messages",
    "http://graph.microsoft.com/v1.0/me/messages", "https://token@graph.microsoft.com/v1.0/me/messages",
    "https://graph.microsoft.com:8443/v1.0/me/messages", "https://graph.microsoft.com/beta/me/messages",
    "https://graph.microsoft.com/v1.0/me/messages#fragment", "https://127.0.0.1/v1.0/me/messages",
  ]) assert.throws(() => graphUrl(url), isCode("UNSAFE_GRAPH_URL"));
  assert.equal(graphUrl(`${graphBase}/me/messages`).hostname, "graph.microsoft.com");
});

test("download gate allows only legacy file hosts and the observed personal content host", () => {
  assert.equal(downloadUrl("https://b0mpua-by3301.files.1drv.com/secret").hostname, "b0mpua-by3301.files.1drv.com");
  assert.equal(downloadUrl("https://my.microsoftpersonalcontent.com/personal/file?sig=secret").hostname, "my.microsoftpersonalcontent.com");
  for (const value of [
    "https://files.1drv.com.evil.example/token", "https://127.0.0.1/a", "file:///etc/passwd",
    "http://one.files.1drv.com/a", "https://user@one.files.1drv.com/a",
    "https://one.files.1drv.com:444/a", "https://evil.example/a",
    "https://microsoftpersonalcontent.com/a", "https://other.microsoftpersonalcontent.com/a",
    "https://sub.my.microsoftpersonalcontent.com/a", "https://my.microsoftpersonalcontent.com.evil.example/a",
    "https://my.microsoftpersonalcontent.com@evil.example/a", "https://user:secret@my.microsoftpersonalcontent.com/a",
    "http://my.microsoftpersonalcontent.com/a", "https://my.microsoftpersonalcontent.com:444/a",
    "https://my.microsoftpersonalcontent.com/a#secret", "https://my.microsoftpersonalcontent.com./a",
  ]) assert.throws(() => downloadUrl(value), isCode("UNSAFE_DOWNLOAD_URL"));
});

test("opaque paging preserves nextLink queries without exposing or accepting URLs", async () => {
  const requested: string[] = [];
  const next = `${graphBase}/me/messages?%24skiptoken=opaque%2Btoken&%24top=2`;
  const graph = new Graph(auth, async (input) => {
    requested.push(String(input));
    return requested.length === 1
      ? json({ value: [{ id: "1", "@microsoft.graph.downloadUrl": "secret" }], "@odata.nextLink": next })
      : json({ value: [{ id: "2" }] });
  });
  const first = await graph.page("/me/messages", { $top: "2" }) as { items: unknown[]; nextCursor: string };
  assert.deepEqual(first.items, [{ id: "1" }]);
  assert.match(first.nextCursor, /^[A-Za-z0-9_-]{32}$/);
  assert.deepEqual(await graph.page("/me/messages", {}, first.nextCursor), { items: [{ id: "2" }] });
  assert.equal(requested[1], next);
  await assert.rejects(graph.page("/me/contacts", {}, first.nextCursor), isCode("INVALID_CURSOR"));
  await assert.rejects(graph.page("/me/messages", {}, next), isCode("INVALID_CURSOR"));
  await assert.rejects(new Graph(auth).page("/me/messages", {}, first.nextCursor), isCode("INVALID_CURSOR"));
});

test("paging rejects malicious nextLinks before making a second request", async () => {
  for (const next of [
    "https://evil.example/v1.0/me/messages",
    `${graphBase}/me/contacts`, `${graphBase}/users/another/messages`,
  ]) {
    let calls = 0;
    const graph = new Graph(auth, async () => { calls++; return json({ value: [], "@odata.nextLink": next }); });
    await assert.rejects(graph.page("/me/messages", {}), (error) => error instanceof AppError && /UNSAFE_/.test(error.code));
    assert.equal(calls, 1);
  }
});

test("mail-folder pagination accepts Graph's equivalent OData folder-key path without rewriting nextLink", async () => {
  const requested: string[] = [];
  const next = `${graphBase}/me/mailFolders('inbox')/messages?%24skiptoken=opaque%2Btoken&%24top=1`;
  const graph = new Graph(auth, async (input) => {
    requested.push(String(input));
    return requested.length === 1
      ? json({ value: [{ id: "one" }], "@odata.nextLink": next })
      : json({ value: [{ id: "two" }] });
  });
  const first = await graph.page("/me/mailFolders/inbox/messages", { $top: "1" }) as { nextCursor: string };
  assert.deepEqual(await graph.page("/me/mailFolders/inbox/messages", { $top: "1" }, first.nextCursor), { items: [{ id: "two" }] });
  assert.equal(requested[1], next);
});

test("OData folder aliases do not permit cross-folder, cross-account or case-changed opaque IDs", async () => {
  const scenarios: [string, string][] = [
    ["/me/mailFolders/inbox/messages", `${graphBase}/me/mailFolders('sentitems')/messages`],
    ["/me/mailFolders/inbox/messages", `${graphBase}/me/mailFolders('inbox')/contacts`],
    ["/me/mailFolders/inbox/messages", `${graphBase}/users('someone')/mailFolders('inbox')/messages`],
    ["/me/mailFolders/AbC/messages", `${graphBase}/me/mailFolders('abc')/messages`],
    ["/me/mailFolders/inbox/messages", `https://evil.example/v1.0/me/mailFolders('inbox')/messages`],
  ];
  for (const [path, next] of scenarios) {
    let calls = 0;
    const graph = new Graph(auth, async () => { calls++; return json({ value: [], "@odata.nextLink": next }); });
    await assert.rejects(graph.page(path, {}), (error) => error instanceof AppError && /UNSAFE_/.test(error.code));
    assert.equal(calls, 1);
  }
});

test("calendar cursors cannot silently change the original time range", async () => {
  const graph = new Graph(auth, async () => json({
    value: [], "@odata.nextLink": `${graphBase}/me/calendar/calendarView?$skiptoken=abc`,
  }));
  const query = { startDateTime: "2026-11-05T00:00:00Z", endDateTime: "2026-11-06T00:00:00Z" };
  const first = await graph.page("/me/calendar/calendarView", query) as { nextCursor: string };
  await assert.rejects(graph.page("/me/calendar/calendarView", {
    ...query, endDateTime: "2026-12-01T00:00:00Z",
  }, first.nextCursor), isCode("INVALID_CURSOR"));
});

test("attachment cursors accept equivalent OData keys but reject a different parent", async () => {
  for (const [next, allowed] of [
    [`${graphBase}/me/messages('M%2Fa')/attachments?$skiptoken=1`, true],
    [`${graphBase}/me/messages('other')/attachments?$skiptoken=1`, false],
  ] as const) {
    const graph = new Graph(auth, async () => json({ value: [], "@odata.nextLink": next }));
    if (allowed) {
      const page = await graph.page("/me/messages/M%2Fa/attachments", {}) as { nextCursor: string };
      assert.match(page.nextCursor, /^[A-Za-z0-9_-]{32}$/);
    } else {
      await assert.rejects(graph.page("/me/messages/M%2Fa/attachments", {}), isCode("UNSAFE_NEXT_LINK"));
    }
  }
});

test("collection must actually be an array", async () => {
  const graph = new Graph(auth, async () => json({ value: "invalid" }));
  await assert.rejects(graph.page("/me/contacts", {}), isCode("INVALID_GRAPH_RESPONSE"));
});

test("read retries honor Retry-After; no bearer leaks to error output", async () => {
  let calls = 0;
  const waits: number[] = [];
  const graph = new Graph(auth, async (_input, options) => {
    assert.equal(new Headers(options?.headers).get("authorization"), `Bearer ${await auth.getToken()}`);
    calls++;
    return calls === 1 ? json({ error: "secret" }, 429, { "retry-after": "2" }) : json({ id: "ok" });
  }, async (ms) => { waits.push(ms); });
  assert.deepEqual(await graph.request("/me/messages/one"), { id: "ok" });
  assert.equal(calls, 2);
  assert.deepEqual(waits, [2000]);
});

test("long Retry-After does not retry too early", async () => {
  let calls = 0;
  const graph = new Graph(auth, async () => { calls++; return json({}, 429, { "retry-after": "120" }); });
  await assert.rejects(graph.request("/me/contacts"), isCode("THROTTLED"));
  assert.equal(calls, 1);
});

test("read retries stop at three requests", async () => {
  let calls = 0;
  const graph = new Graph(auth, async () => { calls++; return json({}, 503); }, async () => {});
  await assert.rejects(graph.request("/me/contacts"), isCode("GRAPH_HTTP_503"));
  assert.equal(calls, 3);
});

for (const method of ["POST", "PATCH", "PUT", "DELETE"] as const) {
  test(`${method} is never automatically retried on throttling or network failure`, async () => {
    for (const failure of ["throttle", "network"]) {
      let calls = 0;
      const graph = new Graph(auth, async () => {
        calls++;
        if (failure === "network") throw new Error("sensitive exception with token");
        return json({}, 429, { "retry-after": "1" });
      });
      await assert.rejects(graph.request("/me/contacts", { method, json: {} }), isCode(failure === "network" ? "GRAPH_NETWORK_ERROR" : "GRAPH_HTTP_429"));
      assert.equal(calls, 1);
    }
  });
}

test("redirects on ordinary Graph requests are refused", async () => {
  const graph = new Graph(auth, async (_input, options) => {
    assert.equal(options?.redirect, "manual");
    return new Response(null, { status: 302, headers: { location: "https://evil.example" } });
  });
  await assert.rejects(graph.request("/me/contacts"), isCode("UNEXPECTED_REDIRECT"));
});

test("JSON response byte limits apply even with absent or dishonest length headers", async () => {
  const graph = new Graph(auth, async () => new Response(new Uint8Array(2 * 1024 * 1024 + 1), { headers: { "content-length": "1" } }));
  await assert.rejects(graph.request("/me/contacts"), isCode("RESPONSE_TOO_LARGE"));
});

test("202 accepted never claims mail delivery", async () => {
  const graph = new Graph(auth, async () => new Response(null, { status: 202 }));
  assert.deepEqual(await graph.request("/me/sendMail", { method: "POST", json: {} }), { accepted: true, deliveryConfirmed: false });
});

test("Graph error content and unknown errors never echo sensitive exception/body data", async () => {
  const graph = new Graph(auth, async () => json({ error: { message: "private-message-and-token" } }, 403));
  try { await graph.request("/me/contacts"); assert.fail(); } catch (error) {
    const value = JSON.stringify(publicError(error));
    assert.match(value, /GRAPH_HTTP_403/);
    assert.doesNotMatch(value, /private-message-and-token/);
  }
  assert.doesNotMatch(JSON.stringify(publicError(new Error("private-token"))), /private-token/);
});

test("400 retains allowlisted Graph cause and request ID without exposing raw message or resource IDs", async () => {
  const requestId = "10dd3f58-472b-40ae-9bb4-157d0263ee80";
  const graph = new Graph(auth, async () => json({
    error: {
      code: "ErrorInvalidIdMalformed",
      message: "private-message-and-token",
      innerError: { "request-id": requestId, private: "private-id" },
    },
  }, 400));
  await assert.rejects(graph.request("/me/messages/private-id"), (error) => {
    assert.ok(error instanceof AppError);
    assert.equal(error.code, "GRAPH_HTTP_400");
    const output = publicError(error);
    assert.equal(output.graphCode, "ErrorInvalidIdMalformed");
    assert.equal(output.requestId, requestId);
    assert.match(String(output.diagnostic), /full, case-sensitive id/);
    assert.doesNotMatch(JSON.stringify(output), /private-message-and-token|private-id/);
    return true;
  });
});

test("error diagnostics refuse arbitrary code text and malformed correlation IDs", async () => {
  const graph = new Graph(auth, async () => json({
    error: { code: "private-token", message: "private-mail", innerError: { "request-id": "private-request-id" } },
  }, 400, { "request-id": "https://signed.example/private-url" }));
  await assert.rejects(graph.request("/me/messages/one"), (error) => {
    const output = publicError(error);
    assert.equal(output.graphCode, undefined);
    assert.equal(output.requestId, undefined);
    assert.doesNotMatch(JSON.stringify(output), /private-/);
    return true;
  });
});

test("structured error diagnostics handle inner codes, header IDs and non-JSON failures", async () => {
  const requestId = "10dd3f58-472b-40ae-9bb4-157d0263ee80";
  const graph = new Graph(auth, async () => json({
    error: { code: "BadRequest", innererror: { code: "ErrorInvalidProperty" } },
  }, 400, { "request-id": requestId }));
  await assert.rejects(graph.request("/me/messages/one"), (error) => {
    const output = publicError(error);
    assert.equal(output.graphCode, "ErrorInvalidProperty");
    assert.equal(output.requestId, requestId);
    return true;
  });
  const html = new Graph(auth, async () => new Response("<html>private gateway detail</html>", { status: 400 }));
  await assert.rejects(html.request("/me/messages/one"), isCode("GRAPH_HTTP_400"));
});

test("Graph diagnostics keep safe root error fields without exposing sensitive text", async () => {
  const safe = new Graph(auth, async () => json({
    error: {
      code: "ErrorCalendarCannotRespond",
      message: "The organizer cannot respond to this meeting.",
      innerError: { code: "ErrorInvalidProperty" },
    },
  }, 400));
  await assert.rejects(safe.request("/me/events/example/accept", { method: "POST" }), (error) => {
    const output = publicError(error);
    assert.equal(output.graphErrorCode, "ErrorCalendarCannotRespond");
    assert.equal(output.graphCode, "ErrorInvalidProperty");
    assert.equal(output.graphMessage, "The organizer cannot respond to this meeting.");
    return true;
  });
  for (const message of [
    "Authorization: Bearer fixture-credential",
    "Download https://example.invalid/file?sig=fixture-signature",
    "Contact someone@example.invalid",
    "private original error",
    "token fixturesecret",
    "ordinary\ninjected line",
    "x".repeat(513),
  ]) {
    const graph = new Graph(auth, async () => json({ error: { code: "BadRequest", message } }, 400));
    await assert.rejects(graph.request("/me/messages/one"), (error) => {
      const output = publicError(error);
      assert.equal(output.graphMessage, undefined);
      assert.equal(output.graphMessageWithheld, true);
      assert.doesNotMatch(JSON.stringify(output), /fixture-credential|fixture-signature|example\.invalid|private original|fixturesecret/);
      return true;
    });
  }
  const unsafeCode = new Graph(auth, async () => json({
    error: { code: "mock-bearer-not-a-real-token", message: "Graph rejected the operation." },
  }, 400));
  await assert.rejects(unsafeCode.request("/me/messages/one"), (error) => {
    const output = publicError(error);
    assert.equal(output.graphErrorCode, undefined);
    assert.equal(output.graphErrorCodeWithheld, true);
    assert.doesNotMatch(JSON.stringify(output), /mock-bearer-not-a-real-token/);
    return true;
  });
});

test("download follows exactly one allowed redirect without Authorization", async () => {
  const calls: string[] = [];
  const graph = new Graph(auth, async (input, options) => {
    calls.push(String(input));
    assert.equal(options?.redirect, "manual");
    if (calls.length === 1) return json({ id: "one", name: "file.txt", size: 5, file: {} });
    if (calls.length === 2) {
      assert.match(new Headers(options?.headers).get("authorization")!, /^Bearer /);
      return new Response(null, { status: 302, headers: { location: "https://one.files.1drv.com/signed" } });
    }
    assert.equal(new Headers(options?.headers).has("authorization"), false);
    return new Response("hello");
  });
  assert.deepEqual(await graph.download("/me/drive/items/one"), {
    id: "one", name: "file.txt", size: 5, contentBase64: Buffer.from("hello").toString("base64"),
  });
  assert.equal(calls.length, 3);
});

test("download size gate runs before fetching content", async () => {
  let calls = 0;
  const graph = new Graph(auth, async () => { calls++; return json({ id: "one", name: "large", size: MAX_FILE_BYTES + 1, file: {} }); });
  await assert.rejects(graph.download("/me/drive/items/one"), isCode("FILE_TOO_LARGE"));
  assert.equal(calls, 1);
});

test("download rejects foreign redirect, chained redirect and size growth", async () => {
  for (const failure of ["foreign", "chain", "growth"]) {
    let calls = 0;
    const graph = new Graph(auth, async () => {
      calls++;
      if (calls === 1) return json({ id: "one", name: "one", size: 1, file: {} });
      if (calls === 2) return new Response(null, { status: 302, headers: {
        location: failure === "foreign" ? "https://evil.example/signed" : "https://one.files.1drv.com/signed",
      } });
      return failure === "chain" ? new Response(null, { status: 302, headers: { location: "https://evil.example" } })
        : new Response(new Uint8Array(MAX_FILE_BYTES + 1));
    });
    await assert.rejects(graph.download("/me/drive/items/one"), isCode(
      failure === "foreign" ? "UNSAFE_DOWNLOAD_URL" : failure === "chain" ? "DOWNLOAD_FAILED" : "RESPONSE_TOO_LARGE",
    ));
    assert.equal(calls, failure === "foreign" ? 2 : 3);
  }
});

test("retry date parsing and recursive secret URL scrub", () => {
  assert.equal(retryDelay("2"), 2000);
  assert.equal(retryDelay("Thu, 01 Jan 1970 00:00:10 GMT", 5000), 5000);
  assert.equal(retryDelay("bad"), 1000);
  assert.deepEqual(scrub({ a: [{ "@microsoft.graph.downloadUrl": "secret", id: "one" }], "@odata.nextLink": "hidden" }), { a: [{ id: "one" }] });
});
