// components.ts: reading, copying and looking up Boomi components.

import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { loadApp, fakeClient, ok, httpError, queryResult, bodyOf } from "./helpers.mjs";

const BASE = "https://api.boomi.com/api/rest/v1/acme-ABC123";
const NS = 'xmlns:bns="http://api.platform.boomi.com/"';

let app;
let client;

function start(respond) {
  app = loadApp();
  app.state.currentUser = { mail: "user@acme-ABC123.XYZ789" };
  app.state.currentBoomiAuthHeader = "Basic account-login";
  client = fakeClient(respond);
  app.boomiApi.setMessagingClient(client);
}

beforeEach(() => start(() => queryResult([])));

// --- the Create Template form's Microsoft fields ---

const TENANT = "11111111-2222-3333-4444-555555555555";
const CLIENT = "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee";

test("Microsoft settings: valid ids are accepted and tidied", () => {
  assert.deepEqual(app.components.readMicrosoftTemplateSettings("dynamics365graph", ` ${TENANT} `, ` ${CLIENT} `, ""), {
    tenantId: TENANT,
    clientId: CLIENT,
    orgUrl: ""
  });
  assert.deepEqual(app.components.readMicrosoftTemplateSettings("dynamics365dataverse", "contoso.onmicrosoft.com", CLIENT, "https://contoso.crm5.dynamics.com//"), {
    tenantId: "contoso.onmicrosoft.com",
    clientId: CLIENT,
    orgUrl: "https://contoso.crm5.dynamics.com"
  });
});

test("Microsoft settings: each wrong field gets its own message", () => {
  assert.match(app.components.readMicrosoftTemplateSettings("dynamics365graph", "not a tenant", CLIENT, ""), /^Enter the Microsoft tenant ID/);
  assert.match(app.components.readMicrosoftTemplateSettings("dynamics365graph", TENANT, "not-a-guid", ""), /^Enter the app's client ID/);
  assert.match(app.components.readMicrosoftTemplateSettings("dynamics365dataverse", TENANT, CLIENT, ""), /^Enter the Dynamics org URL/);
  assert.match(app.components.readMicrosoftTemplateSettings("dynamics365dataverse", TENANT, CLIENT, "http://contoso.crm.dynamics.com"), /^Enter the Dynamics org URL/, "https only");
  assert.match(app.components.readMicrosoftTemplateSettings("dynamics365dataverse", TENANT, CLIENT, "https://contoso.crm.dynamics.com/path"), /^Enter the Dynamics org URL/, "no path");
});

test("Microsoft settings: the org URL is only required for Dataverse", () => {
  assert.equal(typeof app.components.readMicrosoftTemplateSettings("dynamics365graph", TENANT, CLIENT, "anything"), "object");
});

// --- folders ---

test("ensureFolder returns an existing folder without creating one", async () => {
  start((send) => (send.url.endsWith("/Folder/query") ? queryResult([{ id: "f-1", name: "Salesforce" }]) : ok({ id: "should-not-happen" })));
  assert.equal(await app.components.ensureFolder("Salesforce", "parent-1", "step", ""), "f-1");
  assert.equal(client.sent.length, 1);
});

test("ensureFolder creates the folder when it is missing, under the given parent", async () => {
  start((send) => (send.url.endsWith("/Folder/query") ? queryResult([]) : ok({ id: "f-new", name: "Salesforce" })));
  assert.equal(await app.components.ensureFolder("Salesforce", "parent-1", "step", ""), "f-new");
  assert.equal(client.sent[1].url, `${BASE}/Folder`);
  assert.deepEqual(bodyOf(client.sent[1]), { name: "Salesforce", parentId: "parent-1" });
});

test("ensureFolder does not reuse a deleted folder", async () => {
  start((send) => (send.url.endsWith("/Folder/query") ? queryResult([{ id: "f-old", name: "Salesforce", deleted: true }]) : ok({ id: "f-new" })));
  assert.equal(await app.components.ensureFolder("Salesforce", "", "step", ""), "f-new");
});

test("ensureFolder fails when Boomi creates a folder but returns no id", async () => {
  start((send) => (send.url.endsWith("/Folder/query") ? queryResult([]) : ok({ message: "created?" })));
  await assert.rejects(app.components.ensureFolder("Salesforce", "", "step", ""), /Folder "Salesforce" was created but returned no id/);
});

// --- reading one component ---

test("getComponentXml returns the component's XML", async () => {
  start(() => ok(`<bns:Component ${NS} componentId="c-1"/>`));
  assert.match(await app.components.getComponentXml("step", "c-1"), /componentId="c-1"/);
  assert.equal(client.sent[0].url, `${BASE}/Component/c-1`);
  assert.equal(client.sent[0].method, "GET");
});

test("getComponentXml fails when the reply is not a component", async () => {
  start(() => ok({ message: "not xml" }));
  await assert.rejects(app.components.getComponentXml("step", "c-1"), /Component c-1 could not be read/);
  start(() => ok("<bns:Error><bns:message>gone</bns:message></bns:Error>"));
  await assert.rejects(app.components.getComponentXml("step", "c-1"), /Component c-1 could not be read/);
});

test("fetchComponentSavedAt asks for the current version and returns when it was saved", async () => {
  start(() => queryResult([{ componentId: "c-1", modifiedDate: "2026-08-03T07:32:11Z" }]));
  assert.equal(await app.components.fetchComponentSavedAt("c-1"), "2026-08-03T07:32:11Z");
  const filters = bodyOf(client.sent[0]).QueryFilter.expression.nestedExpression;
  assert.deepEqual(filters.map((f) => `${f.property}=${f.argument[0]}`), ["componentId=c-1", "currentVersion=true"]);
});

test("fetchComponentSavedAt gives nothing when Boomi knows no date", async () => {
  assert.equal(await app.components.fetchComponentSavedAt("c-1"), "");
});

// --- copying a process's connection ---

const PROCESS_XML = `<bns:Component ${NS} componentId="proc-1"><bns:object><process xmlns=""><connectoraction connectionId="conn-1"/></process></bns:object></bns:Component>`;
const CONNECTION_XML =
  `<bns:Component ${NS} componentId="conn-1" name="Template Connection">` +
  '<bns:encryptedValues><bns:encryptedValue path="//HttpSettings/OAuth2Settings/credentials/@accessToken" isSet="true"/></bns:encryptedValues>' +
  '<bns:object><HttpSettings xmlns="" url="https://x"><OAuth2Settings><credentials accessToken="enc-token" clientId="c1" clientSecret="enc-secret"/></OAuth2Settings></HttpSettings></bns:object></bns:Component>';

test("copyProcessConnection reads the process's connection and creates a copy without its secrets", async () => {
  start((send) => (send.method === "GET" ? ok(CONNECTION_XML) : ok(`<bns:Component ${NS} componentId="conn-new"/>`)));
  const result = await app.components.copyProcessConnection(PROCESS_XML, "Acme Upload");
  assert.deepEqual(result, { sourceConnectionId: "conn-1", newConnectionId: "conn-new", sourceConnectionXml: CONNECTION_XML });

  const [get, create] = client.sent;
  assert.equal(get.url, `${BASE}/Component/conn-1`);
  assert.equal(create.url, `${BASE}/Component`);
  assert.equal(create.method, "POST");
  assert.match(create.body, /name="Acme Upload Connection"/);
  assert.ok(!create.body.includes("enc-token") && !create.body.includes("enc-secret"), "saved secrets are not sent to the copy");
  assert.ok(!create.body.includes('componentId="conn-1"'), "the copy does not carry the original's id");
  assert.match(create.body, /clientId="c1"/);
});

test("copyProcessConnection on a process with no connector copies nothing", async () => {
  const result = await app.components.copyProcessConnection(`<bns:Component ${NS}><bns:object><process/></bns:object></bns:Component>`, "Acme Upload");
  assert.deepEqual(result, { sourceConnectionId: null, newConnectionId: null, sourceConnectionXml: null });
  assert.equal(client.sent.length, 0);
});

test("copyProcessConnection fails clearly on unexpected replies", async () => {
  start(() => ok({ not: "xml" }));
  await assert.rejects(app.components.copyProcessConnection(PROCESS_XML, "Acme Upload"), /Unexpected connection response format/);
  start((send) => (send.method === "GET" ? ok(CONNECTION_XML) : ok({ not: "xml" })));
  await assert.rejects(app.components.copyProcessConnection(PROCESS_XML, "Acme Upload"), /Unexpected create-connection response format/);
});

// --- bulk reads ---

const bulkXml = (ids) =>
  `<bns:BulkResult ${NS}>` +
  ids
    .map(
      (id) =>
        `<bns:response statusCode="200"><bns:Result componentId="${id}" name="Process ${id}" type="process">` +
        `<bns:description>made from Template 1</bns:description><bns:object><process xmlns=""><connectoraction operationId="op-${id}"/><connectoraction operationId="op-shared"/></process></bns:object>` +
        "</bns:Result></bns:response>"
    )
    .join("") +
  "</bns:BulkResult>";

test("bulkGetComponentDetails asks in groups of five and merges the answers", async () => {
  start((send) => ok(bulkXml(bodyOf(send).request.map((entry) => entry.id))));
  const ids = ["a", "b", "c", "d", "e", "f", "g"];
  const details = await app.components.bulkGetComponentDetails(ids, "step", "");
  assert.deepEqual(client.sent.map((send) => bodyOf(send).request.length), [5, 2]);
  assert.deepEqual([...details.keys()], ids);
  assert.equal(details.get("f").description, "made from Template 1");
  assert.deepEqual([...details.get("f").operationIds], ["op-f", "op-shared"]);
});

test("bulkGetComponentDetails with nothing to read sends nothing", async () => {
  assert.equal((await app.components.bulkGetComponentDetails([], "step", "")).size, 0);
  assert.equal(client.sent.length, 0);
});

test("collectBulkComponentItems lists each live component once", () => {
  const text =
    `<bns:BulkResult ${NS}>` +
    '<bns:response><bns:Result componentId="a" name="A" type="process"/></bns:response>' +
    '<bns:response><bns:Result componentId="a" name="A again" type="process"/></bns:response>' +
    '<bns:response><bns:Result componentId="b" name="B" type="process" deleted="true"/></bns:response>' +
    '<bns:response><bns:Result componentId="c" name="C"/></bns:response>' +
    "</bns:BulkResult>";
  assert.deepEqual(app.replies.collectBulkComponentItems(text), [
    { id: "a", name: "A", type: "process" },
    { id: "c", name: "C", type: "process" }
  ]);
});

// --- template lookup, remembered for the session ---

const templateList = queryResult([
  { componentId: "t1", name: "Salesforce Template 1", version: 2, currentVersion: true, deleted: false },
  { componentId: "p1", name: "Salesforce Upload 1", version: 1, currentVersion: true, deleted: false },
  { componentId: "t-old", name: "Xero Template 1", version: 3, currentVersion: true, deleted: true }
]);

test("loadTemplateOperations lists live templates with the operations they use", async () => {
  start((send) => (send.url.endsWith("/ComponentMetadata/query") ? templateList : ok(bulkXml(bodyOf(send).request.map((e) => e.id)))));
  const templates = await app.components.loadTemplateOperations("");
  assert.equal(templates.length, 1, "ordinary processes and deleted templates are left out");
  assert.equal(templates[0].name, "Salesforce Template 1");
  assert.deepEqual([...templates[0].operationIds], ["op-t1", "op-shared"]);
});

test("loadTemplateOperations asks Boomi once and remembers the answer", async () => {
  start((send) => (send.url.endsWith("/ComponentMetadata/query") ? templateList : ok(bulkXml(["t1"]))));
  await app.components.loadTemplateOperations("");
  const requestsAfterFirst = client.sent.length;
  await app.components.loadTemplateOperations("");
  assert.equal(client.sent.length, requestsAfterFirst);
});

test("loadTemplateOperations does not remember a failure: the next call tries again", async () => {
  let failing = true;
  start((send) => {
    if (failing) return httpError(500, "Boomi is down");
    return send.url.endsWith("/ComponentMetadata/query") ? templateList : ok(bulkXml(["t1"]));
  });
  await assert.rejects(app.components.loadTemplateOperations(""), /Boomi is down/);
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(app.state.templateOperationsCache, null);
  failing = false;
  assert.equal((await app.components.loadTemplateOperations("")).length, 1);
});

// --- process dates ---

test("attachProcessDates fills in created and modified dates for the processes Boomi knows", async () => {
  start(() =>
    queryResult([
      { componentId: "p1", name: "Upload 1", version: 2, currentVersion: true, deleted: false, createdDate: "2026-01-01T00:00:00Z", modifiedDate: "2026-02-02T00:00:00Z" },
      { componentId: "p1", name: "Upload 1", version: 1, currentVersion: false, deleted: false, createdDate: "2025-01-01T00:00:00Z", modifiedDate: "2025-02-02T00:00:00Z" }
    ])
  );
  const items = [{ id: "p1", name: "Upload 1", type: "process" }, { id: "p2", name: "Upload 2", type: "process" }];
  await app.components.attachProcessDates(items, "");
  assert.equal(items[0].createdDate, "2026-01-01T00:00:00Z", "the current version's dates, not an older version's");
  assert.equal(items[0].modifiedDate, "2026-02-02T00:00:00Z");
  assert.equal(items[1].createdDate, undefined);
});

test("attachProcessDates asks in groups of twenty", async () => {
  const items = Array.from({ length: 45 }, (_, i) => ({ id: `p${i}`, name: `Upload ${i}`, type: "process" }));
  await app.components.attachProcessDates(items, "");
  assert.equal(client.sent.length, 3);
});

test("attachProcessDates never fails the list: an error only costs the dates", async () => {
  start(() => httpError(500, "Boomi is down"));
  const items = [{ id: "p1", name: "Upload 1", type: "process" }];
  await app.components.attachProcessDates(items, "");
  assert.equal(items[0].createdDate, undefined);
  assert.ok(app.logs.some((entry) => entry[2] && entry[2].stage === "load-processes.dates_failed"));
});

test("collectNewestProcessMetadataIds keeps a component only while it has a live current version", () => {
  const items = app.replies.collectNewestProcessMetadataIds({
    result: [
      { componentId: "live", name: "Old name", version: 1, currentVersion: false, deleted: false, folderId: "f-old" },
      { componentId: "live", name: "New name", version: 2, currentVersion: true, deleted: false, folderId: "f-new", createdDate: "c", modifiedDate: "m" },
      { componentId: "deleted", name: "Gone", version: 5, currentVersion: true, deleted: true },
      { componentId: "stale", name: "Only old rows", version: 1, currentVersion: false, deleted: false },
      { name: "no id" }
    ]
  });
  assert.deepEqual(items, [{ componentId: "live", name: "New name", folderId: "f-new", createdDate: "c", modifiedDate: "m" }]);
  assert.deepEqual(app.replies.collectNewestProcessMetadataIds(null), []);
});

test("collectNewestProcessMetadataIds accepts Boomi's text booleans and version numbers", () => {
  const items = app.replies.collectNewestProcessMetadataIds({ result: [{ componentId: "a", name: "A", version: "3", currentVersion: "true", deleted: "false" }] });
  assert.equal(items.length, 1);
});
