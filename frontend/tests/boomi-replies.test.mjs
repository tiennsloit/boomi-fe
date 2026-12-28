// boomi-replies.ts: reading what the Boomi platform API sends back.

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadApp } from "./helpers.mjs";

const { replies } = loadApp();
const NS = 'xmlns:bns="http://api.platform.boomi.com/"';

test("getDownstreamFailure: a 4xx or 5xx inside the job result is a failure", () => {
  assert.deepEqual(replies.getDownstreamFailure({ status: 200, body: { statusCode: 404, body: "Component not found" } }), {
    statusCode: 404,
    message: "Component not found",
    raw: { statusCode: 404, body: "Component not found" }
  });
  assert.equal(replies.getDownstreamFailure({ body: { statusCode: 500, body: "" } }).message, "Downstream request failed.");
});

test("getDownstreamFailure: anything below 400, or with no status code, is not a failure", () => {
  assert.equal(replies.getDownstreamFailure({ body: { statusCode: 200, body: "ok" } }), null);
  assert.equal(replies.getDownstreamFailure({ body: { statusCode: 399 } }), null);
  assert.equal(replies.getDownstreamFailure({ body: "text" }), null);
  assert.equal(replies.getDownstreamFailure(null), null);
});

test("extractJobBody unwraps the reply and parses JSON", () => {
  assert.deepEqual(replies.extractJobBody({ body: { statusCode: 200, body: '{"id":"x"}' } }), { id: "x" });
  assert.equal(replies.extractJobBody({ body: { statusCode: 200, body: "<xml/>" } }), "<xml/>");
  assert.deepEqual(replies.extractJobBody({ body: '{"plain":true}' }), { plain: true }, "a body with no status wrapper is returned parsed");
  assert.equal(replies.extractJobBody(null), null);
});

test("getPayloadRequestSection finds the request in either payload shape", () => {
  assert.deepEqual(replies.getPayloadRequestSection({ body: { request: { url: "a" } } }), { url: "a" });
  assert.deepEqual(replies.getPayloadRequestSection({ body: { parameters: { send: { url: "b" } } } }), { url: "b" });
  assert.equal(replies.getPayloadRequestSection({ body: {} }), null);
  assert.equal(replies.getPayloadRequestSection("text"), null);
});

test("extractFolderId reads a created folder or the first query result", () => {
  assert.equal(replies.extractFolderId({ id: "f1" }), "f1");
  assert.equal(replies.extractFolderId('{"id":"f1"}'), "f1", "JSON text is parsed first");
  assert.equal(replies.extractFolderId({ result: [{ name: "no id" }, { id: "f2" }] }), "f2");
  assert.equal(replies.extractFolderId({ result: [] }), null);
  assert.equal(replies.extractFolderId("<xml/>"), null);
});

test("extractFolderId can skip deleted folders", () => {
  const result = { result: [{ id: "old", deleted: true }, { id: "live", deleted: false }] };
  assert.equal(replies.extractFolderId(result), "old", "deleted folders count by default");
  assert.equal(replies.extractFolderId(result, false), "live");
  assert.equal(replies.extractFolderId({ id: "gone", deleted: true }, false), null);
});

test("collectLiveFolders keeps named, non-deleted folders", () => {
  const source = { result: [{ id: "a", name: "A" }, { id: "b", name: "B", deleted: true }, { id: "", name: "no id" }, { id: "c" }, null] };
  assert.deepEqual(replies.collectLiveFolders(source), [{ id: "a", name: "A" }]);
  assert.deepEqual(replies.collectLiveFolders(JSON.stringify(source)), [{ id: "a", name: "A" }]);
  assert.deepEqual(replies.collectLiveFolders("<xml/>"), []);
});

test("collectEnvironments keeps entries that have an id", () => {
  const source = { result: [{ id: "e1", name: "Test", classification: "TEST" }, { name: "no id" }, { id: "e2" }] };
  assert.deepEqual(replies.collectEnvironments(source), [
    { id: "e1", name: "Test", classification: "TEST" },
    { id: "e2", name: "", classification: "" }
  ]);
  assert.deepEqual(replies.collectEnvironments({}), []);
});

test("collectQueryResultValues gathers one property, without repeats or blanks", () => {
  const source = { result: [{ atomId: "a1" }, { atomId: "a1" }, { atomId: "" }, { other: "x" }, { atomId: "a2" }] };
  assert.deepEqual(replies.collectQueryResultValues(source, "atomId"), ["a1", "a2"]);
  assert.deepEqual(replies.collectQueryResultValues(null, "atomId"), []);
});

test("requireQueryResult accepts a query result, even an empty one", () => {
  assert.deepEqual(replies.requireQueryResult({ result: [] }, "things"), { result: [] });
  assert.deepEqual(replies.requireQueryResult('{"numberOfResults":0}', "things"), { numberOfResults: 0 });
});

test("requireQueryResult turns anything else into an error that says what was being looked up", () => {
  assert.throws(() => replies.requireQueryResult({ message: "Access denied" }, "the account's environments"), {
    message: "Could not look up the account's environments: Access denied"
  });
  assert.throws(() => replies.requireQueryResult("<error><message>Bad   token</message></error>", "things"), {
    message: "Could not look up things: Bad token"
  });
  assert.throws(() => replies.requireQueryResult(null, "things"), { message: "Could not look up things: no answer" });
});

test("pickCloudId: Test goes to a test cloud, Production to a non-test one", () => {
  const clouds = { result: [{ id: "c-prod", name: "Singapore Integration Cloud" }, { id: "c-test", name: "Singapore Integration Test Cloud" }] };
  assert.equal(replies.pickCloudId(clouds, "TEST"), "c-test");
  assert.equal(replies.pickCloudId(clouds, "PROD"), "c-prod");
});

test("pickCloudId never picks a Hub cloud while a runtime cloud exists", () => {
  const clouds = { result: [{ id: "c-hub", name: "Singapore Hub Cloud" }, { id: "c-int", name: "Singapore Integration Cloud" }] };
  assert.equal(replies.pickCloudId(clouds, "PROD"), "c-int");
  assert.equal(replies.pickCloudId(clouds, "TEST"), "c-int", "with no test cloud, the first runtime cloud is used");
});

test("pickCloudId falls back to whatever exists, and fails clearly when nothing does", () => {
  assert.equal(replies.pickCloudId({ result: [{ id: "c-hub", name: "Hub Cloud" }] }, "PROD"), "c-hub");
  assert.throws(() => replies.pickCloudId({ result: [] }, "TEST"), /No runtime cloud is available/);
});

test("describeBoomiError prefers Boomi's own message, with its status code", () => {
  assert.equal(replies.describeBoomiError({ message: "outer", downstreamFailure: { statusCode: 403, message: "Forbidden" } }), "403: Forbidden");
  assert.equal(replies.describeBoomiError({ message: "outer", downstreamFailure: { message: "no code" } }), "no code");
  assert.equal(replies.describeBoomiError(new Error("plain error")), "plain error");
  assert.equal(replies.describeBoomiError("just text"), "just text");
});

test("describeDeployOutcome: an id means deployed, under either name", () => {
  assert.deepEqual(replies.describeDeployOutcome({ deploymentId: "d1" }), { deployed: true });
  assert.deepEqual(replies.describeDeployOutcome({ id: "d1" }), { deployed: true });
  assert.deepEqual(replies.describeDeployOutcome({ message: "No license" }), { deployed: false, message: "No license" });
  assert.deepEqual(replies.describeDeployOutcome(null), { deployed: false, message: undefined });
});

test("extractPackageId reads the package id or fails", () => {
  assert.equal(replies.extractPackageId('{"packageId":"p1"}'), "p1");
  assert.throws(() => replies.extractPackageId({}), /Package ID not found/);
});

test("providers come from the OpenAPI tags, once each, with a capitalised label", () => {
  const spec = { openapi: "3.0.1", tags: [{ name: "salesforce" }, { name: " xero " }, { name: "Salesforce" }, { name: "" }, { nope: 1 }] };
  assert.deepEqual(replies.collectProviderTags(spec), [
    { tag: "salesforce", label: "Salesforce" },
    { tag: "xero", label: "Xero" }
  ]);
  assert.deepEqual(replies.collectProviderTags({}), []);
  assert.deepEqual(replies.collectProviderTags(null), []);
});

test("isServedOpenApiSpec recognises a real spec", () => {
  assert.equal(replies.isServedOpenApiSpec({ openapi: "3.0.1" }), true);
  assert.equal(replies.isServedOpenApiSpec({ message: "Unauthorized" }), false);
  assert.equal(replies.isServedOpenApiSpec("<html/>"), false);
});

test("template names: recognised by the word, numbered by the trailing digits", () => {
  assert.equal(replies.isTemplateProcess("Salesforce Template 3"), true);
  assert.equal(replies.isTemplateProcess("Salesforce Upload 3"), false);
  assert.equal(replies.templateNumber("Salesforce Template 12 "), 12);
  assert.equal(replies.templateNumber("Template 2 copy"), 0);
});

test("collectXeroProcessItems lists processes by component id, once each", () => {
  const source = {
    result: [
      { "@type": "Process", componentId: "p1", name: "Upload 1" },
      { "@type": "Process", componentId: "p1", name: "Upload 1 again" },
      { id: "p2", name: "Upload 2", "@type": "Process" },
      { name: "nameless id" }
    ]
  };
  assert.deepEqual(replies.collectXeroProcessItems(source), [
    { id: "p1", name: "Upload 1", type: "Process" },
    { id: "p2", name: "Upload 2", type: "Process" }
  ]);
  assert.deepEqual(replies.collectXeroProcessItems(null), []);
});

test("collectApiRoutes reads each route of the API service, skipping ones with no process", () => {
  const webservice =
    `<bns:Component ${NS}><bns:object><webservice urlPath="acme"><restApi>` +
    '<route processId="p1"><overrides urlPath="salesforce/upload" objectName="upload"/></route>' +
    '<route processId=""><overrides urlPath="ignored"/></route>' +
    '<route processId="p2"/>' +
    "</restApi></webservice></bns:object></bns:Component>";
  assert.deepEqual(replies.collectApiRoutes(webservice), [
    { processId: "p1", urlPath: "salesforce/upload", objectName: "upload" },
    { processId: "p2", urlPath: "", objectName: "" }
  ]);
  assert.deepEqual(replies.collectApiRoutes("<a/>"), []);
});

test("collectApiServiceCandidates matches the account's URL path and ignores deleted services", () => {
  const bulk =
    `<bns:BulkResult ${NS}>` +
    '<bns:response><bns:Result componentId="ws-live" createdDate="2026-01-01" deleted="false"><webservice urlPath="ACME-abc123"><route/><route/></webservice></bns:Result></bns:response>' +
    '<bns:response><bns:Result componentId="ws-deleted" deleted="true"><webservice urlPath="acme-ABC123"/></bns:Result></bns:response>' +
    '<bns:response><bns:Result componentId="ws-other"><webservice urlPath="someone-else"/></bns:Result></bns:response>' +
    "</bns:BulkResult>";
  assert.deepEqual(replies.collectApiServiceCandidates(bulk, " acme-ABC123 "), [{ componentId: "ws-live", routeCount: 2, createdDate: "2026-01-01" }]);
});
