"use strict";
// The browser version of the app ("Use web instead"). Serves the same page as
// the window and answers the same calls, through the handlers in main.js.
//
// Local only: it listens on 127.0.0.1, accepts requests only for its own
// host name, and every call needs the random key that is in the address the
// app opens. Other web pages in the browser therefore cannot use it.

const http = require("node:http");
const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");

// Page calls (window.syncApi.*) -> handler names in main.js.
const API_NAMES = {
  defaults: "defaults",
  pickFolder: "pick-folder",
  compare: "compare",
  exportBundle: "export",
  reveal: "reveal",
  templateInfo: "template-info",
  templatePublish: "template-publish",
  templateLoad: "template-load",
  newRecordKey: "new-record-key",
  envFromFolder: "env-from-folder",
  envCopyClear: "env-copy-clear",
  createCustomer: "customer-create",
  testStart: "customer-test-start",
  testStatus: "customer-test-status",
  openWeb: "web-open"
};

function browserShim() {
  return `<script>
(() => {
  const params = new URLSearchParams(location.search);
  if (params.get("key")) {
    sessionStorage.setItem("syncKey", params.get("key"));
    history.replaceState(null, "", location.pathname);
  }
  const key = sessionStorage.getItem("syncKey") || "";
  const call = async (name, args) => {
    const response = await fetch("/api/" + name, {
      method: "POST",
      headers: { "content-type": "application/json", "x-sync-key": key },
      body: JSON.stringify({ args: args === undefined ? null : args })
    });
    const data = await response.json().catch(() => ({ ok: false, error: "The app did not answer (is it still running?)." }));
    if (!data.ok) throw new Error(data.error || "Request failed.");
    return data.result;
  };
  const names = ${JSON.stringify(API_NAMES)};
  const api = { isWeb: true };
  for (const [method, name] of Object.entries(names)) api[method] = (args) => call(name, args);
  window.syncApi = api;
})();
</script>`;
}

function renderPage(publicDir) {
  const html = fs.readFileSync(path.join(publicDir, "index.html"), "utf8");
  return html
    .replace(/<meta http-equiv="Content-Security-Policy"[^>]*>/, `<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; connect-src 'self'" />`)
    .replace("<script>\n  const $", `${browserShim()}\n<script>\n  const $`);
}

function listen(server, port, attempts) {
  return new Promise((resolve, reject) => {
    const onError = (error) => {
      server.off("listening", onListening);
      if (error.code === "EADDRINUSE" && attempts > 1) {
        resolve(listen(server, port + 1, attempts - 1));
      } else {
        reject(error);
      }
    };
    const onListening = () => {
      server.off("error", onError);
      resolve(server.address().port);
    };
    server.once("error", onError);
    server.once("listening", onListening);
    server.listen(port, "127.0.0.1");
  });
}

async function startWebServer({ handlers, publicDir, port = 5300 }) {
  const key = crypto.randomBytes(24).toString("base64url");
  let actualPort = port;
  const allowedHosts = () => [`127.0.0.1:${actualPort}`, `localhost:${actualPort}`];

  const send = (res, status, type, body) => {
    res.writeHead(status, {
      "content-type": type,
      "cache-control": "no-store",
      "x-content-type-options": "nosniff",
      "x-frame-options": "DENY",
      "referrer-policy": "no-referrer"
    });
    res.end(body);
  };

  const server = http.createServer((req, res) => {
    if (!allowedHosts().includes(req.headers.host || "")) {
      return send(res, 421, "text/plain", "Wrong host.");
    }
    const url = new URL(req.url, `http://${req.headers.host}`);
    if (req.method === "GET" && (url.pathname === "/" || url.pathname === "/index.html")) {
      return send(res, 200, "text/html; charset=utf-8", renderPage(publicDir));
    }
    const match = url.pathname.match(/^\/api\/([a-z-]+)$/);
    if (req.method !== "POST" || !match) {
      return send(res, 404, "text/plain", "Not found.");
    }
    const origin = req.headers.origin;
    if (origin && !allowedHosts().map((h) => `http://${h}`).includes(origin)) {
      return send(res, 403, "application/json", JSON.stringify({ ok: false, error: "Wrong origin." }));
    }
    const given = Buffer.from(String(req.headers["x-sync-key"] || ""));
    const expected = Buffer.from(key);
    if (given.length !== expected.length || !crypto.timingSafeEqual(given, expected)) {
      return send(res, 403, "application/json", JSON.stringify({ ok: false, error: "Open the browser version from the app again (the key is missing or old)." }));
    }
    const handler = Object.prototype.hasOwnProperty.call(handlers, match[1]) ? handlers[match[1]] : null;
    if (!handler || match[1] === "web-open") {
      return send(res, 404, "application/json", JSON.stringify({ ok: false, error: "Unknown call." }));
    }
    let size = 0;
    const chunks = [];
    req.on("data", (chunk) => {
      size += chunk.length;
      if (size > 1024 * 1024) {
        req.destroy();
      } else {
        chunks.push(chunk);
      }
    });
    req.on("end", async () => {
      try {
        const body = chunks.length ? JSON.parse(Buffer.concat(chunks).toString("utf8")) : {};
        const result = await handler(body.args === null ? undefined : body.args);
        send(res, 200, "application/json", JSON.stringify({ ok: true, result: result === undefined ? null : result }));
      } catch (error) {
        send(res, 200, "application/json", JSON.stringify({ ok: false, error: error.message || String(error) }));
      }
    });
  });

  actualPort = await listen(server, port, 20);
  return {
    url: `http://127.0.0.1:${actualPort}/?key=${key}`,
    port: actualPort,
    close: () => server.close()
  };
}

module.exports = { startWebServer, API_NAMES, renderPage };
