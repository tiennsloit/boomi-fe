// deployments.ts: deploying, undeploying and redeploying processes.
// The real code runs against an in-memory list of deployments.

import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { loadApp, fakeClient, ok, httpError, queryResult, bodyOf } from "./helpers.mjs";

const BASE = "https://api.boomi.com/api/rest/v1/acme-ABC123";

// Answers the DeployedPackage and PackagedComponent APIs.
function deploymentStore(initial = [], options = {}) {
  const deployments = initial.map((d) => ({ active: "true", componentType: "process", environmentId: "env-test", ...d }));
  const pageSize = options.pageSize || 100;
  const pages = new Map();
  let counter = 0;
  const matches = (record, expression) =>
    expression.operator === "and"
      ? expression.nestedExpression.every((nested) => matches(record, nested))
      : String(record[expression.property]) === expression.argument[0];
  const page = (records) => {
    const head = records.slice(0, pageSize);
    const rest = records.slice(pageSize);
    const reply = { "@type": "QueryResult", numberOfResults: records.length, result: head };
    if (rest.length) {
      reply.queryToken = "token-" + ++counter;
      pages.set(reply.queryToken, rest);
    }
    return ok(reply);
  };
  const respond = (send) => {
    if (options.respond) {
      const custom = options.respond(send, deployments);
      if (custom) return custom;
    }
    if (send.url === `${BASE}/DeployedPackage/query`) {
      return page(deployments.filter((d) => matches(d, bodyOf(send).QueryFilter.expression)));
    }
    if (send.url === `${BASE}/DeployedPackage/queryMore`) {
      return page(pages.get(send.body) || []);
    }
    if (send.method === "DELETE" && send.url.startsWith(`${BASE}/DeployedPackage/`)) {
      const id = decodeURIComponent(send.url.slice(`${BASE}/DeployedPackage/`.length));
      const index = deployments.findIndex((d) => d.deploymentId === id);
      if (index >= 0) deployments.splice(index, 1);
      return ok("true");
    }
    if (send.url === `${BASE}/PackagedComponent`) {
      return ok({ packageId: "pkg-" + bodyOf(send).componentId });
    }
    if (send.url === `${BASE}/DeployedPackage`) {
      const body = bodyOf(send);
      const created = { deploymentId: "dep-" + ++counter, packageId: body.packageId, environmentId: body.environmentId, componentId: body.packageId.replace(/^pkg-/, ""), active: "true", componentType: "process" };
      deployments.push(created);
      return ok(created);
    }
    throw new Error("deploymentStore: unexpected request " + send.method + " " + send.url);
  };
  return { deployments, respond };
}

let app;
let client;
let store;

function start(initial, options) {
  app = loadApp();
  app.state.currentUser = { mail: "user@acme-ABC123.XYZ789" };
  app.state.currentBoomiAuthHeader = "Basic account-login";
  app.state.currentEnvironment = { id: "env-test", name: "Test", classification: "TEST" };
  store = deploymentStore(initial, options);
  client = fakeClient(store.respond);
  app.boomiApi.setMessagingClient(client);
}

beforeEach(() => start([]));

test("packageAndDeployComponent packages the component, then deploys that package", async () => {
  const result = await app.deployments.packageAndDeployComponent("step", "proc-1", "env-test", "my notes", "Deploying...");
  assert.equal(result.packageId, "pkg-proc-1");
  assert.equal(result.deployResult.deploymentId, "dep-1");
  assert.deepEqual(client.sent.map((s) => s.url.replace(BASE, "")), ["/PackagedComponent", "/DeployedPackage"]);
  assert.deepEqual(bodyOf(client.sent[0]), { componentId: "proc-1", notes: "Package via API" });
  assert.deepEqual(bodyOf(client.sent[1]), { environmentId: "env-test", packageId: "pkg-proc-1", notes: "my notes" });
});

test("packageAndDeployComponent passes a package version on, with matching notes", async () => {
  await app.deployments.packageAndDeployComponent("step", "proc-1", "env-test", "n", "", "1.0.0");
  assert.deepEqual(bodyOf(client.sent[0]), { componentId: "proc-1", packageVersion: "1.0.0", notes: "Initial release package via API" });
  await app.deployments.packageAndDeployComponent("step", "proc-1", "env-test", "n", "", "2.1.0");
  assert.equal(bodyOf(client.sent[2]).notes, "Package 2.1.0 via API");
});

test("packageAndDeployComponent does not deploy when packaging gave no package id", async () => {
  start([], { respond: (send) => (send.url.endsWith("/PackagedComponent") ? ok({ message: "nope" }) : null) });
  await assert.rejects(app.deployments.packageAndDeployComponent("step", "proc-1", "env-test", "n", ""), /Package ID not found/);
  assert.equal(client.sent.length, 1);
});

test("loadDeployedProcessIds lists active processes of the current environment only", async () => {
  start([
    { deploymentId: "d1", componentId: "proc-1" },
    { deploymentId: "d2", componentId: "proc-2", environmentId: "env-prod" },
    { deploymentId: "d3", componentId: "proc-3", active: "false" },
    { deploymentId: "d4", componentId: "ws-1", componentType: "webservice" },
    { deploymentId: "d5", componentId: "proc-1" }
  ]);
  assert.deepEqual([...(await app.deployments.loadDeployedProcessIds())], ["proc-1"]);
});

test("loadDeployedProcessIds follows queryMore until there are no more pages", async () => {
  start(
    Array.from({ length: 7 }, (_, i) => ({ deploymentId: `d${i}`, componentId: `proc-${i}` })),
    { pageSize: 3 }
  );
  const ids = await app.deployments.loadDeployedProcessIds();
  assert.equal(ids.size, 7);
  assert.deepEqual(client.sent.map((s) => s.url.replace(BASE, "")), ["/DeployedPackage/query", "/DeployedPackage/queryMore", "/DeployedPackage/queryMore"]);
  assert.equal(client.sent[1].contentType, "text/plain", "the token is sent as plain text");
});

test("loadDeployedProcessIds without a chosen environment asks across all of them", async () => {
  start([{ deploymentId: "d1", componentId: "proc-1" }, { deploymentId: "d2", componentId: "proc-2", environmentId: "env-prod" }]);
  app.state.currentEnvironment = null;
  assert.deepEqual([...(await app.deployments.loadDeployedProcessIds())].sort(), ["proc-1", "proc-2"]);
});

test("loadDeployedProcessIds fails clearly on a reply that is not a query result", async () => {
  start([], { respond: () => ok({ message: "Access denied" }) });
  await assert.rejects(app.deployments.loadDeployedProcessIds(), /Unexpected DeployedPackage query response/);
});

test("findActiveDeploymentIds returns the deployments of one process", async () => {
  start([
    { deploymentId: "d1", componentId: "proc-1" },
    { deploymentId: "d2", componentId: "proc-2" },
    { deploymentId: "d3", componentId: "proc-1" }
  ]);
  assert.deepEqual(await app.deployments.findActiveDeploymentIds("proc-1", "step"), ["d1", "d3"]);
  assert.deepEqual(await app.deployments.findActiveDeploymentIds("proc-9", "step"), []);
});

test("undeployProcess removes every deployment of the process and reports how many", async () => {
  start([
    { deploymentId: "d1", componentId: "proc-1" },
    { deploymentId: "d2", componentId: "proc-2" },
    { deploymentId: "d/3", componentId: "proc-1" }
  ]);
  assert.equal(await app.deployments.undeployProcess({ id: "proc-1", name: "Upload 1" }), 2);
  assert.deepEqual(store.deployments.map((d) => d.deploymentId), ["d2"], "the other process is untouched");
  const deletes = client.sent.filter((s) => s.method === "DELETE").map((s) => s.url.replace(BASE, ""));
  assert.deepEqual(deletes, ["/DeployedPackage/d1", "/DeployedPackage/d%2F3"]);
});

test("undeployProcess on a process that is not deployed removes nothing", async () => {
  assert.equal(await app.deployments.undeployProcess({ id: "proc-1", name: "Upload 1" }), 0);
  assert.equal(client.sent.filter((s) => s.method === "DELETE").length, 0);
});

test("undeployProcess stops at the first deployment Boomi refuses to remove", async () => {
  start([{ deploymentId: "d1", componentId: "proc-1" }, { deploymentId: "d2", componentId: "proc-1" }], {
    respond: (send) => (send.method === "DELETE" ? ok({ "@type": "Error", message: "Deployment is locked" }) : null)
  });
  await assert.rejects(app.deployments.undeployProcess({ id: "proc-1", name: "Upload 1" }), /Deployment is locked/);
  assert.equal(client.sent.filter((s) => s.method === "DELETE").length, 1, "the second delete is never sent");
});

test("undeployProcess checks afterwards and fails if Boomi still lists a deployment", async () => {
  start([{ deploymentId: "d1", componentId: "proc-1" }], {
    // Boomi says yes to the delete but the deployment stays.
    respond: (send) => (send.method === "DELETE" ? ok("true") : null)
  });
  await assert.rejects(app.deployments.undeployProcess({ id: "proc-1", name: "Upload 1" }), /Boomi still lists 1 deployment\(s\) of "Upload 1"/);
});

test("redeployLiveProcesses redeploys only the processes that are live now", async () => {
  start([{ deploymentId: "d1", componentId: "proc-1" }, { deploymentId: "d2", componentId: "proc-3" }]);
  const progress = [];
  const result = await app.deployments.redeployLiveProcesses(
    [{ id: "proc-1", name: "Upload 1" }, { id: "proc-2", name: "Upload 2" }, { id: "proc-3", name: "Upload 3" }],
    (message) => progress.push(message)
  );
  assert.deepEqual(result, { redeployed: ["Upload 1", "Upload 3"], failed: [] });
  assert.deepEqual(progress, ['Redeploying "Upload 1" (1 of 2)...', 'Redeploying "Upload 3" (2 of 2)...']);
  const packaged = client.sent.filter((s) => s.url.endsWith("/PackagedComponent")).map((s) => bodyOf(s).componentId);
  assert.deepEqual(packaged, ["proc-1", "proc-3"], "the process that is not deployed is left alone");
});

test("redeployLiveProcesses carries on after one failure and reports it", async () => {
  start([{ deploymentId: "d1", componentId: "proc-1" }, { deploymentId: "d2", componentId: "proc-2" }], {
    respond: (send) => (send.url.endsWith("/PackagedComponent") && bodyOf(send).componentId === "proc-1" ? httpError(400, "No free license") : null)
  });
  const result = await app.deployments.redeployLiveProcesses([{ id: "proc-1", name: "Upload 1" }, { id: "proc-2", name: "Upload 2" }], () => {});
  assert.deepEqual(result, { redeployed: ["Upload 2"], failed: ['"Upload 1" (400: No free license)'] });
});

test("redeployLiveProcesses reports a deploy that Boomi answered without a deployment id", async () => {
  start([{ deploymentId: "d1", componentId: "proc-1" }], {
    respond: (send) => (send.url.endsWith("/DeployedPackage") && send.method === "POST" ? ok({ message: "Environment is full" }) : null)
  });
  const result = await app.deployments.redeployLiveProcesses([{ id: "proc-1", name: "Upload 1" }], () => {});
  assert.deepEqual(result, { redeployed: [], failed: ['"Upload 1" (Environment is full)'] });
});

test("redeployLiveProcesses does nothing without an environment or without processes", async () => {
  assert.deepEqual(await app.deployments.redeployLiveProcesses([], () => {}), { redeployed: [], failed: [] });
  app.state.currentEnvironment = null;
  assert.deepEqual(await app.deployments.redeployLiveProcesses([{ id: "proc-1", name: "Upload 1" }], () => {}), { redeployed: [], failed: [] });
  assert.equal(client.sent.length, 0, "Boomi is not asked anything");
});
