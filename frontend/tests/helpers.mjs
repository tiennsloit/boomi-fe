// Shared by the tests in this folder (run with: npm test).
//
// The tests exercise the real modules, not copies: loadApp() bundles them
// with esbuild and runs the bundle in a small stand-in for the browser
// (window.location, timers, an XML parser). Nothing here reaches the network.

import { buildSync } from "esbuild";
import { DOMParser as XmlDomParser, XMLSerializer } from "@xmldom/xmldom";
import { fileURLToPath } from "node:url";

const frontendDir = fileURLToPath(new URL("..", import.meta.url));

// Values the app reads from .env / .env.secrets. Made up: no real account.
export const TEST_ENV = {
  VITE_BOOMI_MASTER_ACCOUNT_ID: "master-ACC001",
  VITE_BOOMI_MASTER_USER_EMAIL: "BOOMI_TOKEN.master@example.com",
  VITE_BOOMI_MASTER_API_TOKEN: "master-token-for-tests",
  VITE_RECORD_ENCRYPTION_KEY: "encryption-key-for-tests",
  VITE_PRODUCTION_SETUP_USER_EMAIL: "prod-setup@example.com",
  VITE_TEST_ONLY_SETUP_USER_EMAIL: "test-setup@example.com"
};

// Every module a test may want, bundled once so they share one `state`.
const ENTRY = `
  export * as accountSetup from "./account-setup";
  export * as apiGateway from "./api-gateway";
  export * as boomiApi from "./boomi-api";
  export * as replies from "./boomi-replies";
  export * as requests from "./boomi-requests";
  export * as xml from "./boomi-xml";
  export * as components from "./components";
  export * as constants from "./constants";
  export * as deployments from "./deployments";
  export * as masterRecords from "./master-records";
  export * as oauth from "./oauth";
  export * as recordCrypto from "./record-crypto";
  export * as sharedWebServerUsers from "./shared-web-server-users";
  export * as stateModule from "./state";
  export * as templates from "./templates";
  export * as uploadResults from "./upload-results";
  export * as util from "./util";
`;

const bundles = new Map();

function bundle(env) {
  const key = JSON.stringify(env);
  if (!bundles.has(key)) {
    bundles.set(
      key,
      buildSync({
        stdin: { contents: ENTRY, resolveDir: frontendDir, loader: "ts" },
        bundle: true,
        write: false,
        format: "cjs",
        platform: "neutral",
        define: { "import.meta.env": JSON.stringify(env) },
        logLevel: "silent"
      }).outputFiles[0].text
    );
  }
  return bundles.get(key);
}

// Browsers give every element a `children` list (child elements only); xmldom
// has only childNodes. Added once to xmldom's own Element, for the tests only.
{
  const elementPrototype = Object.getPrototypeOf(new XmlDomParser().parseFromString("<a/>", "application/xml").documentElement);
  if (!("children" in elementPrototype)) {
    Object.defineProperty(elementPrototype, "children", {
      get() {
        return Array.from(this.childNodes).filter((node) => node.nodeType === 1);
      }
    });
  }
}

// A browser reports broken XML as a <parsererror> element in the document;
// xmldom reports it through callbacks. This makes the two behave alike, which
// is what parseXmlDocument() in boomi-xml.ts relies on.
class BrowserLikeDomParser {
  parseFromString(text, mimeType) {
    let failed = false;
    const fail = () => {
      failed = true;
    };
    let doc = null;
    try {
      // xmldom only warns about an unclosed tag; a browser refuses it.
      doc = new XmlDomParser({ errorHandler: { warning: fail, error: fail, fatalError: fail } }).parseFromString(text, mimeType);
    } catch (_error) {
      failed = true;
    }
    if (failed || !doc || !doc.documentElement) {
      return new XmlDomParser().parseFromString("<parsererror>invalid XML</parsererror>", "application/xml");
    }
    return doc;
  }
}

// A fresh copy of the app's modules. Options:
//   hostname  what window.location.hostname reports (default: a device, not localhost)
//   env       VITE_* values (default TEST_ENV)
// Console output from the app is collected in `logs` instead of printed.
export function loadApp(options = {}) {
  const logs = [];
  const quietConsole = {
    log: (...args) => logs.push(["log", ...args]),
    info: (...args) => logs.push(["info", ...args]),
    warn: (...args) => logs.push(["warn", ...args]),
    error: (...args) => logs.push(["error", ...args])
  };
  const window = { location: { hostname: options.hostname || "device.example" } };
  // Waiting is instant in tests; the delay asked for is recorded.
  const waits = [];
  const fastTimeout = (fn, ms) => {
    waits.push(ms);
    return setTimeout(fn, 0);
  };
  const module = { exports: {} };
  new Function("module", "exports", "window", "console", "setTimeout", "DOMParser", "XMLSerializer", bundle(options.env || TEST_ENV))(
    module,
    module.exports,
    window,
    quietConsole,
    fastTimeout,
    BrowserLikeDomParser,
    XMLSerializer
  );
  return { ...module.exports, state: module.exports.stateModule.state, els: module.exports.stateModule.els, logs, waits };
}

// A stand-in for the device's messaging client. `respond(send, index)` gets
// each request the app sends and returns what Boomi would: use ok() / httpError()
// below. Every request is kept in `sent`.
export function fakeClient(respond) {
  const sent = [];
  return {
    sent,
    getLoggedinUser: () => Promise.resolve({}),
    executeFlow: (request) => {
      const send = request.body.parameters.send;
      sent.push(send);
      return Promise.resolve(respond(send, sent.length - 1));
    },
    getJobResult: () => Promise.reject(new Error("no job expected: fakeClient answers directly"))
  };
}

// What the messaging library hands back for a finished request.
export function ok(body) {
  return { status: 200, body: { statusCode: 200, body: typeof body === "string" ? body : JSON.stringify(body) } };
}

export function httpError(statusCode, body) {
  return { status: 200, body: { statusCode, body: typeof body === "string" ? body : JSON.stringify(body) } };
}

export function queryResult(records) {
  return ok({ "@type": "QueryResult", numberOfResults: records.length, result: records });
}

// The JSON a request carried, or null.
export function bodyOf(send) {
  try {
    return JSON.parse(send.body);
  } catch (_error) {
    return null;
  }
}
