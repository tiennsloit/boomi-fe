// api-gateway.ts: the routes of the account's API Service (the gateway).
// A wrong route here means an upload URL that answers 404, or that runs the
// wrong process, so adding and renaming routes is pinned down.

import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { loadApp } from "./helpers.mjs";

const NS = 'xmlns:bns="http://api.platform.boomi.com/"';

let app;
beforeEach(() => {
  app = loadApp();
  app.state.currentUser = { mail: "user@acme-ABC123.XYZ789" };
});

const route = (processId, urlPath, extra = "") =>
  `<route processId="${processId}"><overrides exactMatch="true" httpMethod="GET" objectName="salesforce" urlPath="${urlPath}"${extra}/><name>_</name><description/></route>`;

function webserviceXml(routes, options = {}) {
  const { metaInfo = '<metaInfo title="Acme API" version="2.0"/>', name = "API Service acme-ABC123" } = options;
  return (
    `<bns:Component ${NS} name="${name}" type="webservice" componentId="ws-1">` +
    `<bns:object><webservice xmlns="" urlPath="acme-ABC123"><restApi><routes>${routes.join("")}</routes></restApi>${metaInfo}</webservice></bns:object>` +
    "</bns:Component>"
  );
}

const routesOf = (xmlText) => app.replies.collectApiRoutes(xmlText);

test("adding a route clones the source route for the new process and path", () => {
  const before = webserviceXml([route("tmpl-1", "upload"), route("other-1", "other")]);
  const after = app.apiGateway.buildAddApiRouteXml(before, "tmpl-1", "proc-new", "upload-acme");
  assert.deepEqual(routesOf(after), [
    { processId: "tmpl-1", urlPath: "upload", objectName: "salesforce" },
    { processId: "proc-new", urlPath: "upload-acme", objectName: "salesforce" },
    { processId: "other-1", urlPath: "other", objectName: "salesforce" }
  ]);
});

test("the new route sits next to the one it was cloned from, inside the same container", () => {
  // Appended straight under <restApi>, Boomi silently discards it.
  const after = app.apiGateway.buildAddApiRouteXml(webserviceXml([route("tmpl-1", "upload")]), "tmpl-1", "proc-new", "upload-acme");
  const doc = app.xml.parseXmlDocument(after);
  const added = app.xml.collectElementsByLocalName(doc, "route").find((el) => el.getAttribute("processId") === "proc-new");
  assert.equal(added.parentNode.nodeName, "routes");
  assert.equal(added.previousSibling.getAttribute("processId"), "tmpl-1");
});

test("the new route accepts POST even though the cloned one was GET", () => {
  const after = app.apiGateway.buildAddApiRouteXml(webserviceXml([route("tmpl-1", "upload")]), "tmpl-1", "proc-new", "upload-acme");
  const doc = app.xml.parseXmlDocument(after);
  const overrides = app.xml.collectElementsByLocalName(doc, "overrides");
  assert.equal(overrides[0].getAttribute("httpMethod"), "GET", "the source route is unchanged");
  assert.equal(overrides[1].getAttribute("httpMethod"), "POST");
  assert.equal(app.apiGateway.ROUTE_HTTP_METHOD, "POST");
});

test("with no route to clone, a new one is made from scratch for the provider", () => {
  const after = app.apiGateway.buildAddApiRouteXml(webserviceXml([route("other-1", "other")]), "tmpl-missing", "proc-new", "upload-acme", "xero");
  assert.deepEqual(routesOf(after).at(-1), { processId: "proc-new", urlPath: "upload-acme", objectName: "xero" });
  const doc = app.xml.parseXmlDocument(after);
  const added = app.xml.collectElementsByLocalName(doc, "route").find((el) => el.getAttribute("processId") === "proc-new");
  assert.equal(added.parentNode.nodeName, "routes", "beside the existing routes");
  assert.equal(app.xml.findElementByLocalNames(added, ["overrides"]).getAttribute("httpMethod"), "POST");
});

test("the first route of an empty API Service goes straight into restApi", () => {
  const empty = `<bns:Component ${NS} name="API Service acme-ABC123"><bns:object><webservice xmlns="" urlPath="acme-ABC123"><restApi/></webservice></bns:object></bns:Component>`;
  const after = app.apiGateway.buildAddApiRouteXml(empty, "tmpl-1", "proc-new", "upload-acme", "salesforce");
  assert.deepEqual(routesOf(after), [{ processId: "proc-new", urlPath: "upload-acme", objectName: "salesforce" }]);
});

test("adding a route fails clearly when the XML is not an API Service", () => {
  assert.throws(() => app.apiGateway.buildAddApiRouteXml("<a/>", "tmpl-1", "p", "x"), /restApi element not found/);
});

test("renaming changes one route's path and nothing else", () => {
  const before = webserviceXml([route("proc-1", "upload"), route("proc-2", "other")]);
  const after = app.apiGateway.buildRenameApiRouteXml(before, "proc-1", "upload", "upload-v2");
  assert.deepEqual(routesOf(after), [
    { processId: "proc-1", urlPath: "upload-v2", objectName: "salesforce" },
    { processId: "proc-2", urlPath: "other", objectName: "salesforce" }
  ]);
});

test("when one process has two routes, the current path says which to rename", () => {
  const before = webserviceXml([route("proc-1", "first"), route("proc-1", "second")]);
  const after = app.apiGateway.buildRenameApiRouteXml(before, "proc-1", "second", "renamed");
  assert.deepEqual(routesOf(after).map((r) => r.urlPath), ["first", "renamed"]);
});

test("renaming a route that does not exist fails and says which", () => {
  const before = webserviceXml([route("proc-1", "upload")]);
  assert.throws(() => app.apiGateway.buildRenameApiRouteXml(before, "proc-1", "wrong-path", "x"), /No route "wrong-path" found for process proc-1/);
  assert.throws(() => app.apiGateway.buildRenameApiRouteXml(before, "proc-9", "upload", "x"), /No route "upload" found for process proc-9/);
});

// Without a title and a version the gateway serves nothing (404 everywhere).
const metaInfoOf = (xmlText) => app.xml.findElementByLocalNames(app.xml.parseXmlDocument(xmlText), ["metaInfo"]);

test("every save makes sure the API Service has a title and a version", () => {
  const after = app.apiGateway.buildRenameApiRouteXml(webserviceXml([route("proc-1", "upload")], { metaInfo: "" }), "proc-1", "upload", "x");
  const metaInfo = metaInfoOf(after);
  assert.equal(metaInfo.getAttribute("title"), "API Service acme-ABC123", "taken from the component's name");
  assert.equal(metaInfo.getAttribute("version"), "1.0");
  assert.equal(metaInfo.previousSibling.nodeName, "restApi", "placed after restApi, where the schema wants it");
});

test("an existing title and version are kept", () => {
  const after = app.apiGateway.buildRenameApiRouteXml(webserviceXml([route("proc-1", "upload")]), "proc-1", "upload", "x");
  assert.equal(metaInfoOf(after).getAttribute("title"), "Acme API");
  assert.equal(metaInfoOf(after).getAttribute("version"), "2.0");
});

test("a blank title or version is filled in, and a nameless component gets the default name", () => {
  const blank = webserviceXml([route("proc-1", "upload")], { metaInfo: '<metaInfo title="  " version=""/>', name: "" });
  const metaInfo = metaInfoOf(app.apiGateway.buildRenameApiRouteXml(blank, "proc-1", "upload", "x"));
  assert.equal(metaInfo.getAttribute("title"), "API Service acme-ABC123");
  assert.equal(metaInfo.getAttribute("version"), "1.0");
});

const SPEC = {
  openapi: "3.0.1",
  servers: [{ url: "https://gw.example.com/ws/rest" }],
  paths: {
    "/acme-ABC123/salesforce/upload": { post: { tags: ["Salesforce"], summary: " Salesforce Upload 1 " } },
    "/acme-ABC123/xero/send": { post: { tags: ["xero"], summary: "Xero Upload 1" } }
  }
};

test("a route's public path follows the shape the OpenAPI spec publishes for that provider", () => {
  app.state.openApiSpec = SPEC;
  assert.equal(app.apiGateway.buildApiPathForRoute({ processId: "p", urlPath: "upload", objectName: "salesforce" }, "salesforce"), "/acme-ABC123/salesforce/upload");
  assert.equal(
    app.apiGateway.buildApiPathForRoute({ processId: "p", urlPath: "brand-new", objectName: "salesforce" }, "salesforce"),
    "/acme-ABC123/salesforce/brand-new",
    "a route the spec has not caught up with uses the same prefix"
  );
});

test("with no spec, the path is built from the route's own object name", () => {
  assert.equal(app.apiGateway.buildApiPathForRoute({ processId: "p", urlPath: "upload", objectName: "salesforce" }, "salesforce"), "/salesforce/upload");
  assert.equal(app.apiGateway.buildApiPathForRoute({ processId: "p", urlPath: "upload", objectName: "" }, "salesforce"), "");
  assert.equal(app.apiGateway.buildApiPathForRoute({ processId: "p", urlPath: "", objectName: "salesforce" }, "salesforce"), "");
});

test("the full URL joins the spec's server and the path", () => {
  app.state.openApiSpec = SPEC;
  const context = { tag: "salesforce", routes: [] };
  assert.equal(
    app.apiGateway.buildApiUrlForRoute({ processId: "p", urlPath: "upload", objectName: "salesforce" }, context),
    "https://gw.example.com/ws/rest/acme-ABC123/salesforce/upload"
  );
  app.state.openApiSpec = null;
  assert.equal(app.apiGateway.buildApiUrlForRoute({ processId: "p", urlPath: "upload", objectName: "salesforce" }, context), "", "no server known, no URL");
});

test("one API URL row per route that has a path", () => {
  app.state.openApiSpec = SPEC;
  const rows = app.apiGateway.buildRouteOperations(
    [
      { processId: "p1", urlPath: "upload", objectName: "salesforce" },
      { processId: "p2", urlPath: "", objectName: "salesforce" }
    ],
    "salesforce"
  );
  assert.deepEqual(rows, [{ label: "upload", path: "/acme-ABC123/salesforce/upload", summary: "" }]);
});

test("the suggested path for a new endpoint comes from the process's route, then the spec, then its name", () => {
  app.state.openApiSpec = SPEC;
  const routes = [{ processId: "proc-1", urlPath: "from-route", objectName: "salesforce" }];
  assert.equal(app.apiGateway.getOriginalUrlPathSegment({ id: "proc-1", name: "Anything", type: "process" }, { tag: "salesforce", routes }), "from-route");
  assert.equal(
    app.apiGateway.getOriginalUrlPathSegment({ id: "proc-2", name: "salesforce upload 1", type: "process" }, { tag: "salesforce", routes }),
    "upload",
    "matched to the spec by process name, ignoring case and spaces"
  );
  assert.equal(app.apiGateway.getOriginalUrlPathSegment({ id: "proc-3", name: "Unknown", type: "process" }, { tag: "salesforce", routes }), "Unknown");
});

test("collectProviderOperations lists a provider's operations, matching the tag in any case", () => {
  assert.deepEqual(app.replies.collectProviderOperations(SPEC, "SALESFORCE"), [
    { label: "upload", path: "/acme-ABC123/salesforce/upload", summary: "Salesforce Upload 1" }
  ]);
  assert.deepEqual(app.replies.collectProviderOperations(SPEC, "unknown"), []);
  assert.deepEqual(app.replies.collectProviderOperations(SPEC, ""), []);
  assert.deepEqual(app.replies.collectProviderOperations(null, "salesforce"), []);
});
