// Device flow (RFC 8628) checks. Unlike the other test files here, this one
// does not mirror the implementation — it slices the real functions out of
// index.ts, transpiles them with esbuild and runs them against stubs, so the
// polling state machine is tested as it actually ships.

import { readFileSync } from "node:fs";
import { transformSync } from "esbuild";

const source = readFileSync(new URL("../index.ts", import.meta.url), "utf8");

function slice(startMarker, endMarker) {
  const start = source.indexOf(startMarker);
  const end = source.indexOf(endMarker, start);

  if (start < 0 || end < 0) {
    throw new Error(`index.ts no longer contains ${JSON.stringify(startMarker)} .. ${JSON.stringify(endMarker)}`);
  }

  return source.slice(start, end);
}

const deviceConstants = slice("  // Device flow (RFC 8628).", "  interface OAuthCallbackMessage");
const deviceFunctions = slice("  // OAuth failures reach this code", "  // The Component object has no delete");
// deepParse lives in util.ts; take the whole function, without its "export".
const utilSource = readFileSync(new URL("../util.ts", import.meta.url), "utf8");
const deepParseStart = utilSource.indexOf("export function deepParse(value: any): any {");
const deepParseEnd = utilSource.indexOf("\n}", deepParseStart);
if (deepParseStart < 0 || deepParseEnd < 0) {
  throw new Error("util.ts no longer contains deepParse");
}
const deepParseFn = utilSource.slice(deepParseStart + "export ".length, deepParseEnd + 2);

// Everything the sliced code reaches for that lives elsewhere in index.ts.
const harness = `
  const enableProxy = false;
  class SilentAbort extends Error {
    constructor() {
      super("aborted");
      this.name = "SilentAbort";
    }
  }
  // Timers fire immediately so the tests do not actually wait out the poll
  // interval; the delay asked for is recorded instead.
  const waits = [];
  const window = {
    setTimeout: (fn, ms) => {
      waits.push(ms);
      return setTimeout(fn, 0);
    }
  };
  let sendRequest = () => Promise.reject(new Error("no responder set"));
  const sent = [];
  function executeBoomiRequest(send) {
    sent.push(send);
    return Promise.resolve().then(() => sendRequest(send, sent.length - 1));
  }
  function executeBoomiRequestLogged(_label, send) {
    return executeBoomiRequest(send);
  }
`;

const exports = `
  module.exports = {
    readOAuthPayload,
    readOAuthErrorPayload,
    describeOAuthPayloadError,
    buildDeviceCodeRequest,
    buildDeviceTokenRequest,
    extractDeviceAuthorization,
    requestDeviceAuthorization,
    pollDeviceAccessToken,
    SilentAbort,
    waits,
    sent,
    setResponder: (fn) => {
      sendRequest = fn;
    }
  };
`;

const compiled = transformSync(
  `${harness}\n${deviceConstants}\n${deepParseFn}\n${deviceFunctions}\n${exports}`,
  { loader: "ts", format: "cjs" }
).code;

function loadModule() {
  const module = { exports: {} };
  new Function("module", "exports", "setTimeout", compiled)(module, module.exports, setTimeout);
  return module.exports;
}

function assert(condition, message) {
  if (!condition) throw new Error("FAILED: " + message);
  console.log("PASSED: " + message);
}

// How executeBoomiRequest treats a downstream response: the parsed body on a
// 2xx, a thrown downstreamFailure carrying the body on a 4xx.
function ok(body) {
  return Promise.resolve(body);
}

function httpError(statusCode, body) {
  const text = JSON.stringify(body);
  return Promise.reject(
    Object.assign(new Error(text), {
      downstreamFailure: { statusCode, message: text, raw: { statusCode, body: text } }
    })
  );
}

const failures = [];

function test(name, run) {
  return Promise.resolve()
    .then(run)
    .then(() => assert(true, name))
    .catch((error) => {
      failures.push(name);
      console.log(`FAILED: ${name} — ${error && error.message}`);
    });
}

function expectEqual(actual, expected, what) {
  if (actual !== expected) {
    throw new Error(`${what}: expected ${JSON.stringify(expected)}, got ${JSON.stringify(actual)}`);
  }
}

const deviceCodeBody = {
  device_code: "DEV-1",
  user_code: "ABCD-1234",
  verification_uri: "https://example.my.salesforce.com/setup/connect",
  interval: 5
};

const run = [
  () =>
    test("Second-based interval is read as seconds", () => {
      const mod = loadModule();
      const device = mod.extractDeviceAuthorization(deviceCodeBody);
      expectEqual(device.intervalMs, 5000, "intervalMs");
      expectEqual(device.deviceCode, "DEV-1", "deviceCode");
      expectEqual(device.userCode, "ABCD-1234", "userCode");
    }),

  () =>
    test("A millisecond interval is not multiplied again", () => {
      const mod = loadModule();
      expectEqual(
        mod.extractDeviceAuthorization({ ...deviceCodeBody, interval: 5000 }).intervalMs,
        5000,
        "intervalMs"
      );
    }),

  () =>
    test("A missing interval falls back to the default", () => {
      const mod = loadModule();
      expectEqual(mod.extractDeviceAuthorization({ ...deviceCodeBody, interval: undefined }).intervalMs, 5000, "intervalMs");
    }),

  () =>
    test("A JSON string body parses the same as an object", () => {
      const mod = loadModule();
      expectEqual(mod.extractDeviceAuthorization(JSON.stringify(deviceCodeBody)).userCode, "ABCD-1234", "userCode");
    }),

  () =>
    test("A response with no device code reports the provider's own message", () => {
      const mod = loadModule();
      let message = "";

      try {
        mod.extractDeviceAuthorization({ error: "invalid_client_id", error_description: "client identifier invalid" });
      } catch (error) {
        message = error.message;
      }

      expectEqual(message, "invalid_client_id — client identifier invalid", "message");
    }),

  () =>
    test("A 4xx on the device-code request becomes a plain error with its body", () => {
      const mod = loadModule();
      mod.setResponder(() => httpError(400, { error: "unsupported_response_type", error_description: "device flow disabled" }));

      return mod.requestDeviceAuthorization("https://token", "client-id", "refresh_token api").then(
        () => {
          throw new Error("expected a rejection");
        },
        (error) => {
          expectEqual(error.message, "unsupported_response_type — device flow disabled", "message");
          expectEqual(error.downstreamFailure, undefined, "downstreamFailure is not re-thrown");
        }
      );
    }),

  () =>
    test("The device-code request sends no redirect_uri and no client secret", () => {
      const mod = loadModule();
      const request = mod.buildDeviceCodeRequest("https://token", "client id", "refresh_token api");

      assert2(request.body.includes("response_type=device_code"), "response_type is sent");
      assert2(request.body.includes("client_id=client%20id"), "client_id is url-encoded");
      assert2(request.body.includes("scope=refresh_token%20api"), "scope is sent");
      assert2(!/redirect_uri/.test(request.body), "no redirect_uri");
      assert2(!/client_secret/.test(request.body), "no client_secret");
      expectEqual(request.contentType, "application/x-www-form-urlencoded", "contentType");
      expectEqual(request.headers["Content-Type"], undefined, "Content-Type is not duplicated into headers");
    }),

  () =>
    test("Scope is omitted entirely when the connection has none", () => {
      const mod = loadModule();
      assert2(!/scope/.test(mod.buildDeviceCodeRequest("https://token", "id", "").body), "no empty scope parameter");
    }),

  () =>
    test("Polling keeps going through authorization_pending and returns the token", () => {
      const mod = loadModule();
      const device = mod.extractDeviceAuthorization(deviceCodeBody);
      mod.setResponder((_send, index) =>
        index < 2
          ? httpError(400, { error: "authorization_pending", error_description: "waiting" })
          : ok({ access_token: "TOKEN", instance_url: "https://example.my.salesforce.com" })
      );

      return mod.pollDeviceAccessToken("https://token", "id", device, () => false).then((result) => {
        expectEqual(result.access_token, "TOKEN", "access_token");
        expectEqual(mod.sent.length, 3, "request count");
        expectEqual(mod.waits.join(","), "5000,5000", "waited the provider's interval between tries");
      });
    }),

  () =>
    test("slow_down backs the interval off", () => {
      const mod = loadModule();
      const device = mod.extractDeviceAuthorization(deviceCodeBody);
      mod.setResponder((_send, index) =>
        index === 0
          ? httpError(400, { error: "slow_down" })
          : index === 1
            ? httpError(400, { error: "authorization_pending" })
            : ok({ access_token: "TOKEN" })
      );

      return mod.pollDeviceAccessToken("https://token", "id", device, () => false).then(() => {
        expectEqual(mod.waits.join(","), "10000,10000", "interval grew by the backoff and stayed there");
      });
    }),

  () =>
    test("unsupported_grant_type retries at once with the RFC 8628 grant name", () => {
      const mod = loadModule();
      const device = mod.extractDeviceAuthorization(deviceCodeBody);
      mod.setResponder((_send, index) =>
        index === 0 ? httpError(400, { error: "unsupported_grant_type" }) : ok({ access_token: "TOKEN" })
      );

      return mod.pollDeviceAccessToken("https://token", "id", device, () => false).then(() => {
        expectEqual(mod.sent.length, 2, "request count");
        expectEqual(mod.waits.length, 0, "no wait before swapping the grant name");
        assert2(mod.sent[0].body.includes("grant_type=device&"), "first try uses the Salesforce grant name");
        assert2(
          mod.sent[1].body.includes("grant_type=urn%3Aietf%3Aparams%3Aoauth%3Agrant-type%3Adevice_code"),
          "second try uses the URN grant name"
        );
      });
    }),

  () =>
    test("A refused approval stops the poll and reports why", () => {
      const mod = loadModule();
      const device = mod.extractDeviceAuthorization(deviceCodeBody);
      mod.setResponder(() => httpError(400, { error: "access_denied", error_description: "end-user denied authorization" }));

      return mod.pollDeviceAccessToken("https://token", "id", device, () => false).then(
        () => {
          throw new Error("expected a rejection");
        },
        (error) => {
          expectEqual(error.message, "access_denied — end-user denied authorization", "message");
          expectEqual(mod.sent.length, 1, "request count");
        }
      );
    }),

  () =>
    test("A transport failure is not mistaken for a pending approval", () => {
      const mod = loadModule();
      const device = mod.extractDeviceAuthorization(deviceCodeBody);
      mod.setResponder(() => Promise.reject(new Error("Messaging library is not initialized.")));

      return mod.pollDeviceAccessToken("https://token", "id", device, () => false).then(
        () => {
          throw new Error("expected a rejection");
        },
        (error) => {
          expectEqual(error.message, "Messaging library is not initialized.", "message");
          expectEqual(mod.sent.length, 1, "it stops instead of retrying");
        }
      );
    }),

  () =>
    test("Cancelling stops the poll with a SilentAbort", () => {
      const mod = loadModule();
      const device = mod.extractDeviceAuthorization(deviceCodeBody);
      let cancelled = false;
      mod.setResponder(() => {
        cancelled = true;
        return httpError(400, { error: "authorization_pending" });
      });

      return mod.pollDeviceAccessToken("https://token", "id", device, () => cancelled).then(
        () => {
          throw new Error("expected a rejection");
        },
        (error) => {
          expectEqual(error.name, "SilentAbort", "error name");
          expectEqual(mod.sent.length, 1, "no further requests after the cancel");
        }
      );
    })
];

// Used inside the test bodies above, where a thrown error is what marks a
// failure rather than a printed line.
function assert2(condition, message) {
  if (!condition) throw new Error(message);
}

run
  .reduce((chain, step) => chain.then(step), Promise.resolve())
  .then(() => {
    if (failures.length) {
      console.log(`\n${failures.length} test(s) failed.`);
      process.exit(1);
    }

    console.log("\nAll tests passed successfully!");
  });
