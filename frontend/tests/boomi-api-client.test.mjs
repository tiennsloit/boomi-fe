// Checks boomi-api.ts as it ships: the real module is bundled with esbuild and
// run against a fake messaging client, so the path every Boomi call takes
// (schedule, wait for the job, read the reply, report failures) is tested
// without a browser or a network.

import { buildSync } from "esbuild";
import { fileURLToPath } from "node:url";

const bundled = buildSync({
  entryPoints: [fileURLToPath(new URL("../boomi-api.ts", import.meta.url))],
  bundle: true,
  write: false,
  format: "cjs",
  platform: "neutral",
  // No VITE_* values: no corporate proxy, as on a device.
  define: { "import.meta.env": "{}" },
  logLevel: "silent"
}).outputFiles[0].text;

// A fresh copy of the module per test, so the client set in one test does not
// leak into the next. The module only needs window.location and timers.
function loadModule(hostname) {
  const module = { exports: {} };
  const quietConsole = { log() {}, info() {}, warn() {}, error() {} };
  const fastTimeout = (fn) => setTimeout(fn, 0);
  new Function("module", "exports", "window", "console", "setTimeout", bundled)(
    module,
    module.exports,
    { location: { hostname } },
    quietConsole,
    fastTimeout
  );
  return module.exports;
}

let failed = false;

function assert(condition, message) {
  if (!condition) {
    failed = true;
    console.error("FAILED: " + message);
    return;
  }
  console.log("PASSED: " + message);
}

// A messaging client that answers getJobResult from a list of replies.
function fakeClient(scheduleReply, jobReplies) {
  const calls = { executeFlow: [], getJobResult: [] };
  return {
    calls,
    getLoggedinUser: () => Promise.resolve({}),
    executeFlow: (request) => {
      calls.executeFlow.push(request);
      return Promise.resolve(scheduleReply);
    },
    getJobResult: (request) => {
      calls.getJobResult.push(request);
      return Promise.resolve(jobReplies.shift());
    }
  };
}

const send = { url: "https://api.boomi.com/api/rest/v1/acme/Component/1", method: "GET" };

async function run() {
  {
    const api = loadModule("device.example");
    assert(api.hasMessagingClient() === false, "No client is set before index.ts sets one");

    const statuses = [];
    api.setStatusReporter((value) => statuses.push(value));
    let message = "";
    try {
      await api.executeBoomiRequest(send, "Loading...");
    } catch (error) {
      message = error.message;
    }
    assert(message === "Messaging library is not initialized.", "A request without a client fails with a clear message");
    assert(statuses[0] === message, "That message is also shown through the status reporter");
  }

  {
    const api = loadModule("localhost");
    let message = "";
    try {
      await api.executeBoomiRequest(send, "");
    } catch (error) {
      message = error.message;
    }
    assert(/Start custom-messaging-api/.test(message), "On localhost the message says to start the local server");
    assert(api.isLocalDevHost === true && api.enableProxy === false, "localhost is local dev; no proxy without VITE_CORPORATE_PROXY_URL");
  }

  {
    const api = loadModule("device.example");
    const statuses = [];
    api.setStatusReporter((value) => statuses.push(value));
    const client = fakeClient({ jobId: "job-1" }, [
      { status: 102 },
      { status: 200, body: { statusCode: 200, body: JSON.stringify({ name: "My process" }) } }
    ]);
    api.setMessagingClient(client);
    assert(api.hasMessagingClient() === true, "The client is set after setMessagingClient");

    const result = await api.executeBoomiRequest(send, "Loading...");
    const flow = client.calls.executeFlow[0];
    assert(flow.name === "exec_flow", "The request is sent as the exec_flow flow");
    assert(
      flow.body.parameters.send.url === send.url && flow.body.parameters.send.method === "GET",
      "The flow carries the url and method asked for"
    );
    assert(
      flow.body.parameters.send.enableProxy === false && flow.body.parameters.send.proxy === null,
      "No proxy is sent on a device"
    );
    assert(client.calls.getJobResult.length === 2, "A job still running (102) is asked for again");
    assert(client.calls.getJobResult[0].jobId === "job-1", "The job is polled by the id the schedule call returned");
    assert(result && result.name === "My process", "The reply body comes back parsed");
    assert(statuses.length === 1 && statuses[0] === "Loading...", "The pending message is shown once");
  }

  {
    const api = loadModule("device.example");
    const statuses = [];
    api.setStatusReporter((value) => statuses.push(value));
    api.setMessagingClient(fakeClient({ jobId: "job-2" }, [{ status: 200, body: { statusCode: 200, body: "{}" } }]));
    await api.executeBoomiRequest(send, "");
    assert(statuses.length === 0, "An empty pending message leaves the status alone");
  }

  {
    const api = loadModule("device.example");
    api.setMessagingClient(
      fakeClient({ jobId: "job-3" }, [{ status: 200, body: { statusCode: 404, body: "Component not found" } }])
    );
    let caught = null;
    try {
      await api.executeBoomiRequestLogged("load", send, "");
    } catch (error) {
      caught = error;
    }
    assert(caught && caught.message === "Component not found", "A 4xx from Boomi is thrown with Boomi's own message");
    assert(
      caught && caught.downstreamFailure && caught.downstreamFailure.statusCode === 404,
      "The thrown error carries the status code"
    );
  }

  {
    const api = loadModule("device.example");
    api.setMessagingClient(fakeClient({ jobId: "job-4" }, [{ status: 102 }, { status: 102 }]));
    let message = "";
    try {
      await api.executeBoomiRequest({ ...send, waitSeconds: 2 }, "");
    } catch (error) {
      message = error.message;
    }
    assert(message === "Timed out waiting for scheduled job completion.", "A job that never finishes times out after waitSeconds polls");
  }

  {
    const api = loadModule("device.example");
    api.setMessagingClient(fakeClient({ jobId: "job-5" }, [{ unexpected: true }]));
    let message = "";
    try {
      await api.executeBoomiRequest(send, "");
    } catch (error) {
      message = error.message;
    }
    assert(message === "Unexpected getJobResult response shape.", "A job reply with no status is reported, not swallowed");
  }

  if (failed) {
    process.exit(1);
  }
  console.log("\nAll tests passed successfully!");
}

run().catch((error) => {
  console.error(error);
  process.exit(1);
});
