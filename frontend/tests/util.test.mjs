// util.ts: small helpers used everywhere.

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadApp } from "./helpers.mjs";

const app = loadApp();
const { util } = app;

test("deepParse turns JSON text into objects, at any depth", () => {
  assert.deepEqual(util.deepParse('{"a":1}'), { a: 1 });
  // Boomi replies arrive as JSON inside JSON.
  assert.deepEqual(util.deepParse(JSON.stringify({ body: JSON.stringify({ id: "x" }) })), { body: { id: "x" } });
  assert.deepEqual(util.deepParse([{ a: '{"b":[1,2]}' }]), [{ a: { b: [1, 2] } }]);
});

test("deepParse leaves ordinary text and non-text values alone", () => {
  assert.equal(util.deepParse("<xml/>"), "<xml/>");
  assert.equal(util.deepParse("plain words"), "plain words");
  assert.equal(util.deepParse(null), null);
  assert.equal(util.deepParse(undefined), undefined);
  assert.equal(util.deepParse(true), true);
});

test("deepParse reads text that is a JSON number or boolean as that value", () => {
  // Worth knowing: a component id or token made only of digits comes back as a number.
  assert.equal(util.deepParse("123"), 123);
  assert.equal(util.deepParse("true"), true);
});

test("chunkArray splits a list into groups of the given size", () => {
  assert.deepEqual(util.chunkArray([1, 2, 3, 4, 5], 2), [[1, 2], [3, 4], [5]]);
  assert.deepEqual(util.chunkArray([1, 2], 5), [[1, 2]]);
  assert.deepEqual(util.chunkArray([], 3), []);
});

test("runSequentially runs one item at a time, in order", async () => {
  const events = [];
  await util.runSequentially(["a", "b", "c"], async (item, index) => {
    events.push(`start ${item} ${index}`);
    await new Promise((resolve) => setImmediate(resolve));
    events.push(`end ${item}`);
  });
  assert.deepEqual(events, ["start a 0", "end a", "start b 1", "end b", "start c 2", "end c"]);
});

test("runSequentially stops at the first failure", async () => {
  const ran = [];
  await assert.rejects(
    util.runSequentially([1, 2, 3], async (item) => {
      ran.push(item);
      if (item === 2) {
        throw new Error("second failed");
      }
    }),
    /second failed/
  );
  assert.deepEqual(ran, [1, 2], "the third item is never started");
});

test("parseBoomiTime reads a Boomi date and gives 0 for anything else", () => {
  assert.equal(util.parseBoomiTime("2026-05-29T07:44:03Z"), Date.UTC(2026, 4, 29, 7, 44, 3));
  assert.equal(util.parseBoomiTime(""), 0);
  assert.equal(util.parseBoomiTime("not a date"), 0);
});

test("formatAgo describes recent times in words", () => {
  const ago = (ms) => new Date(Date.now() - ms).toISOString();
  assert.equal(util.formatAgo(ago(10 * 1000)), "just now");
  assert.equal(util.formatAgo(ago(5 * 60 * 1000)), "5 min ago");
  assert.equal(util.formatAgo(ago(3 * 60 * 60 * 1000)), "3 h ago");
});

test("formatAgo gives nothing for a bad or future date", () => {
  assert.equal(util.formatAgo("not a date"), "");
  assert.equal(util.formatAgo(new Date(Date.now() + 60 * 60 * 1000).toISOString()), "");
});

test("formatAgo switches to the date itself after two days", () => {
  const old = new Date(Date.now() - 3 * 24 * 60 * 60 * 1000).toISOString();
  assert.equal(util.formatAgo(old), util.formatSavedAt(old));
  assert.notEqual(util.formatSavedAt(old), "");
});

test("formatSavedAt gives nothing for an empty or bad date", () => {
  assert.equal(util.formatSavedAt(""), "");
  assert.equal(util.formatSavedAt("not a date"), "");
});

test("generateUuid gives a different, well-formed id each time", () => {
  const first = util.generateUuid();
  assert.match(first, /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/);
  assert.notEqual(first, util.generateUuid());
});

test("wait resolves after the delay it was asked for", async () => {
  await util.wait(1234);
  assert.equal(app.waits.at(-1), 1234);
});

test("SilentAbort is an Error with its own name", () => {
  const error = new util.SilentAbort();
  assert.ok(error instanceof Error);
  assert.equal(error.name, "SilentAbort");
});

test("logInfo and logError write a tagged, timestamped entry", () => {
  util.logInfo("stage.one", { a: 1 });
  util.logError("stage.two", null);
  const [info, error] = app.logs.slice(-2);
  assert.deepEqual([info[0], info[1], info[2].stage, info[2].details], ["log", "[custom-ui-dev]", "stage.one", { a: 1 }]);
  assert.deepEqual([error[0], error[2].stage, error[2].details], ["error", "stage.two", null]);
  assert.match(info[2].time, /^\d{4}-\d{2}-\d{2}T/);
});
