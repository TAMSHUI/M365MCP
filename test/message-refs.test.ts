import assert from "node:assert/strict";
import { test } from "node:test";
import { AppError } from "../src/errors.js";
import { MESSAGE_REF_PATTERN, MessageReferences } from "../src/message-refs.js";

test("message references expire after 15 minutes without exposing the original ID", () => {
  let now = 0;
  const refs = new MessageReferences(() => now);
  const ref = refs.create("an-original/opaque+id==");
  assert.match(ref, MESSAGE_REF_PATTERN);
  assert.ok(!ref.includes("original"));
  assert.equal(refs.resolve(ref), "an-original/opaque+id==");
  assert.equal(refs.resolve("a-raw-id"), "a-raw-id");
  now = 15 * 60_000 - 1;
  assert.equal(refs.resolve(ref), "an-original/opaque+id==");
  now += 1;
  assert.throws(() => refs.resolve(ref), (error) => error instanceof AppError && error.code === "INVALID_MESSAGE_REFERENCE");
});

test("message reference storage is bounded and evicts the oldest entry", () => {
  const refs = new MessageReferences(() => 0);
  const oldest = refs.create("oldest");
  let newest = "";
  for (let i = 0; i < 2000; i++) newest = refs.create(`id${i}`);
  assert.throws(() => refs.resolve(oldest), (error) => error instanceof AppError && error.code === "INVALID_MESSAGE_REFERENCE");
  assert.equal(refs.resolve(newest), "id1999");
});
