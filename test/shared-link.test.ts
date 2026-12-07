import assert from "node:assert/strict";
import { test } from "node:test";
import { Graph } from "../src/graph.js";

test("shared OneDrive downloads retrieve the instance annotation omitted by Graph $select", async () => {
  const methods: string[] = [];
  const graph = new Graph({ getToken: async () => "synthetic-bearer" }, async (input, options) => {
    const url = new URL(String(input));
    methods.push(url.hostname);
    if (url.hostname === "graph.microsoft.com") {
      assert.equal(new Headers(options?.headers).get("prefer"), "redeemSharingLinkIfNecessary");
      const metadata = { id: "fixture", name: "fixture.txt", file: {}, size: 5 };
      return Response.json(url.searchParams.has("$select")
        ? metadata
        : { ...metadata, "@microsoft.graph.downloadUrl": "https://my.microsoftpersonalcontent.com/signed-secret" });
    }
    assert.equal(url.hostname, "my.microsoftpersonalcontent.com");
    assert.equal(new Headers(options?.headers).has("authorization"), false);
    assert.equal(options?.redirect, "manual");
    return new Response("hello");
  });

  assert.equal((await graph.downloadSharedOneDrive("https://1drv.ms/u/s!fixture")).toString(), "hello");
  assert.deepEqual(methods, ["graph.microsoft.com", "my.microsoftpersonalcontent.com"]);
});
