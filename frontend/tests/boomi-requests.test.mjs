// boomi-requests.ts: which account a user belongs to, and the requests sent
// to the Boomi platform API for it.

import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { loadApp } from "./helpers.mjs";

let app;
beforeEach(() => {
  app = loadApp();
});

function loginAs(mail) {
  app.state.currentUser = { mail };
}

test("the account id comes from the domain of the logged-in user's mail", () => {
  loginAs("user@customer1.com");
  assert.equal(app.requests.getBoomiAccountId(), "customer1.com");
});

test("a trailing atom segment (six capitals or digits) is dropped from the domain", () => {
  loginAs("user@acme-ABC123.XYZ789");
  assert.equal(app.requests.getBoomiAccountId(), "acme-ABC123");
});

test("only a segment of exactly six capitals/digits counts as an atom segment", () => {
  loginAs("user@acme-ABC123.abc789");
  assert.equal(app.requests.getBoomiAccountId(), "acme-ABC123.abc789", "lowercase is an ordinary domain");
  loginAs("user@acme-ABC123.XYZ78");
  assert.equal(app.requests.getBoomiAccountId(), "acme-ABC123.XYZ78", "five characters is an ordinary domain");
});

test("a user id without @ stops at the first dot", () => {
  loginAs("acme-ABC123.XYZ789");
  assert.equal(app.requests.getBoomiAccountId(), "acme-ABC123");
});

test("no logged-in user means no account id", () => {
  assert.equal(app.requests.getBoomiAccountId(), "");
});

test("an account id typed on the setup form wins over the mail", () => {
  loginAs("user@customer1.com");
  app.state.accountIdOverride = "other-ACC999";
  assert.equal(app.requests.getBoomiAccountId(), "other-ACC999");
});

test("requests go to the platform API under the current account", () => {
  loginAs("user@acme-ABC123.XYZ789");
  assert.equal(app.requests.getBoomiBaseUrl(), "https://api.boomi.com/api/rest/v1/acme-ABC123");
  assert.equal(app.requests.getBoomiComponentMetadataUrl(), "https://api.boomi.com/api/rest/v1/acme-ABC123/ComponentMetadata");
  assert.equal(app.requests.getBoomiFolderQueryUrl(), "https://api.boomi.com/api/rest/v1/acme-ABC123/Folder/query");
});

test("the template folder and the API service are named after the account", () => {
  loginAs("user@acme-ABC123.XYZ789");
  assert.equal(app.requests.getBoomiTemplateRootFolderName(), "acme-ABC123");
  assert.equal(app.requests.getBoomiApiServiceName(), "API Service acme-ABC123");
});

test("an account request before the token is known fails and names the account", () => {
  loginAs("user@acme-ABC123.XYZ789");
  assert.throws(() => app.requests.getBoomiDefaultHeaders("application/json"), /No Boomi API token for account "acme-ABC123" yet/);
  assert.throws(() => app.requests.buildComponentGetRequest("c1"), /No Boomi API token/);
});

test("once the token is known, requests carry it", () => {
  loginAs("user@acme-ABC123.XYZ789");
  app.state.currentBoomiAuthHeader = "Basic abc";
  assert.deepEqual(app.requests.getBoomiDefaultHeaders("application/xml"), { Authorization: "Basic abc", Accept: "application/xml" });
});

test("buildAccountAuthHeader adds the BOOMI_TOKEN. prefix exactly once", () => {
  const decode = (header) => atob(header.replace(/^Basic /, ""));
  assert.equal(decode(app.requests.buildAccountAuthHeader("admin@acme.com", "tok")), "BOOMI_TOKEN.admin@acme.com:tok");
  assert.equal(decode(app.requests.buildAccountAuthHeader("BOOMI_TOKEN.admin@acme.com", "tok")), "BOOMI_TOKEN.admin@acme.com:tok");
});

test("component requests escape the id and ask for XML", () => {
  loginAs("user@acme-ABC123.XYZ789");
  app.state.currentBoomiAuthHeader = "Basic abc";
  const get = app.requests.buildComponentGetRequest("id with/slash");
  assert.equal(get.method, "GET");
  assert.equal(get.url, "https://api.boomi.com/api/rest/v1/acme-ABC123/Component/id%20with%2Fslash");
  assert.equal(get.headers.Accept, "application/xml");

  const post = app.requests.buildComponentPostRequest("c1", "<xml/>");
  assert.equal(post.method, "POST");
  assert.equal(post.body, "<xml/>");
  assert.equal(post.contentType, "application/xml");
  assert.equal(post.headers["Content-Type"], "application/xml");
});

test("a folder query filters by name, and by parent when one is given", () => {
  loginAs("user@acme-ABC123.XYZ789");
  app.state.currentBoomiAuthHeader = "Basic abc";
  const byName = JSON.parse(app.requests.buildFolderQueryRequest("Salesforce").body);
  assert.deepEqual(byName, { QueryFilter: { expression: { argument: ["Salesforce"], operator: "EQUALS", property: "name" } } });

  const inParent = JSON.parse(app.requests.buildFolderQueryRequest("Salesforce", "parent-1").body);
  assert.equal(inParent.QueryFilter.expression.operator, "and");
  assert.deepEqual(inParent.QueryFilter.expression.nestedExpression[1], { argument: ["parent-1"], operator: "EQUALS", property: "parentId" });
});

test("a bulk get lists every id asked for", () => {
  loginAs("user@acme-ABC123.XYZ789");
  app.state.currentBoomiAuthHeader = "Basic abc";
  const request = app.requests.buildComponentBulkGetRequest(["a", "b"]);
  assert.equal(request.url, "https://api.boomi.com/api/rest/v1/acme-ABC123/Component/bulk");
  assert.deepEqual(JSON.parse(request.body), { type: "GET", request: [{ id: "a" }, { id: "b" }] });
});

test("the gateway URL needs the Shared Web Server's base URL", () => {
  loginAs("user@acme-ABC123.XYZ789");
  assert.throws(() => app.requests.getApiGatewayAccountUrl(), /API gateway base URL is unknown/);
  app.state.currentApiGatewayBaseUrl = "https://gw.example.com///";
  assert.equal(app.requests.getApiGatewayAccountUrl(), "https://gw.example.com/ws/rest/acme-ABC123", "trailing slashes are trimmed");
  assert.equal(app.requests.getOpenApiSpecUrl(), "https://gw.example.com/ws/rest/acme-ABC123/openapi.json");
});

test("the gateway login needs both the username and the token", () => {
  assert.equal(app.requests.buildApiGatewayAuthHeader(), null);
  app.state.currentBoomiUsername = "user@acme";
  assert.equal(app.requests.buildApiGatewayAuthHeader(), null);
  app.state.currentBoomiToken = "tok";
  assert.equal(atob(app.requests.buildApiGatewayAuthHeader().replace(/^Basic /, "")), "user@acme:tok");
});
