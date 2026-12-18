// Tiny local Salesforce file uploader. No dependencies (Node 18+).
// Run: node server.js  ->  http://127.0.0.1:3737
const http = require("node:http");
const fs = require("node:fs");
const path = require("node:path");

const PORT = Number(process.env.PORT || 3737);
const API_VERSION = "v55.0";

// Accepts "orgfarm-xxx-dev-ed.develop.lightning.force.com/lightning/..." or a
// full URL, and returns the My Domain base URL used for OAuth + REST.
function normalizeDomain(input) {
  // Test-only: lets the automated tests point at a local mock Salesforce over http.
  if (process.env.SF_ALLOW_INSECURE === "1") {
    const m = /^(http:\/\/(?:127\.0\.0\.1|localhost)(?::\d+)?)/i.exec(String(input || "").trim());
    if (m) return m[1];
  }
  let host = String(input || "").trim().replace(/^https?:\/\//i, "").split("/")[0];
  host = host
    .replace(/\.develop\.lightning\.force\.com$/i, ".develop.my.salesforce.com")
    .replace(/\.lightning\.force\.com$/i, ".my.salesforce.com");
  if (!host) throw new Error("Domain is required");
  return "https://" + host;
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    req.on("data", (c) => chunks.push(c));
    req.on("end", () => resolve(Buffer.concat(chunks)));
    req.on("error", reject);
  });
}

function send(res, status, obj) {
  res.writeHead(status, { "Content-Type": "application/json" });
  res.end(JSON.stringify(obj));
}

const crypto = require("node:crypto");
const REDIRECT_URI = `http://localhost:${PORT}/callback`; // register this exact URL in the Salesforce app
const SCOPES = "api refresh_token";
const pending = new Map(); // state -> { base, clientId, clientSecret, verifier, result }

async function tokenRequest(base, params) {
  const r = await fetch(base + "/services/oauth2/token", {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded", Accept: "application/json" },
    body: new URLSearchParams(params),
  });
  const data = await r.json().catch(() => ({}));
  return { ok: r.ok, status: r.status, data };
}

// grant: "client_credentials" (default) or "refresh_token"
async function handleToken(req, res) {
  const { domain, clientId, clientSecret, grant, refreshToken } = JSON.parse((await readBody(req)).toString() || "{}");
  if (!clientId) return send(res, 400, { error: "clientId is required" });
  const base = normalizeDomain(domain);
  const params = { client_id: clientId };
  if (clientSecret) params.client_secret = clientSecret;
  if (grant === "refresh_token") {
    if (!refreshToken) return send(res, 400, { error: "refreshToken is required" });
    params.grant_type = "refresh_token";
    params.refresh_token = refreshToken;
  } else {
    if (!clientSecret) return send(res, 400, { error: "clientSecret is required" });
    params.grant_type = "client_credentials";
  }
  const { ok, status, data } = await tokenRequest(base, params);
  if (!ok) return send(res, status, { error: data.error_description || data.error || "Token request failed", detail: data });
  send(res, 200, { access_token: data.access_token, refresh_token: data.refresh_token, scope: data.scope, instance_url: data.instance_url || base, base });
}

// Authorization Code + PKCE: returns the URL the UI should open in a popup.
async function handleOAuthStart(req, res) {
  const { domain, clientId, clientSecret } = JSON.parse((await readBody(req)).toString() || "{}");
  if (!clientId) return send(res, 400, { error: "clientId is required" });
  const base = normalizeDomain(domain);
  const state = crypto.randomBytes(16).toString("hex");
  const verifier = crypto.randomBytes(48).toString("base64url");
  const challenge = crypto.createHash("sha256").update(verifier).digest("base64url");
  pending.set(state, { base, clientId, clientSecret, verifier, result: null });
  const url = new URL(base + "/services/oauth2/authorize");
  url.search = new URLSearchParams({
    response_type: "code",
    client_id: clientId,
    redirect_uri: REDIRECT_URI,
    scope: SCOPES,
    state,
    code_challenge: challenge,
    code_challenge_method: "S256",
  }).toString();
  send(res, 200, { url: url.toString(), state, redirect_uri: REDIRECT_URI });
}

async function handleCallback(req, res) {
  const q = new URL(req.url, "http://x").searchParams;
  const entry = pending.get(q.get("state"));
  let msg = "Login complete. You can close this window.";
  if (!entry) msg = "Unknown or expired login attempt.";
  else if (q.get("error")) {
    entry.result = { error: q.get("error_description") || q.get("error") };
    msg = "Login failed: " + entry.result.error;
  } else {
    const params = {
      grant_type: "authorization_code",
      code: q.get("code"),
      client_id: entry.clientId,
      redirect_uri: REDIRECT_URI,
      code_verifier: entry.verifier,
    };
    if (entry.clientSecret) params.client_secret = entry.clientSecret;
    const { ok, data } = await tokenRequest(entry.base, params);
    if (ok) {
      entry.result = { access_token: data.access_token, refresh_token: data.refresh_token, scope: data.scope, instance_url: data.instance_url || entry.base };
    } else {
      entry.result = { error: data.error_description || data.error || "Code exchange failed" };
      msg = "Login failed: " + entry.result.error;
    }
  }
  res.writeHead(200, { "Content-Type": "text/html; charset=utf-8" });
  res.end(`<p style="font:16px system-ui;margin:40px">${msg.replace(/</g, "&lt;")}</p><script>setTimeout(()=>window.close(),800)</script>`);
}

// Device flow: no callback URL needed. Start returns a user_code to enter at verification_uri.
async function handleDeviceStart(req, res) {
  const { domain, clientId } = JSON.parse((await readBody(req)).toString() || "{}");
  if (!clientId) return send(res, 400, { error: "clientId is required" });
  const base = normalizeDomain(domain);
  const { ok, status, data } = await tokenRequest(base, { response_type: "device_code", client_id: clientId, scope: SCOPES });
  if (!ok) return send(res, status, { error: data.error_description || data.error || "Device flow start failed", detail: data });
  send(res, 200, { base, device_code: data.device_code, user_code: data.user_code, verification_uri: data.verification_uri, interval: data.interval || 5 });
}

async function handleDevicePoll(req, res) {
  const { domain, clientId, deviceCode } = JSON.parse((await readBody(req)).toString() || "{}");
  const base = normalizeDomain(domain);
  const { ok, data } = await tokenRequest(base, { grant_type: "device", client_id: clientId, code: deviceCode });
  if (ok) return send(res, 200, { status: "done", access_token: data.access_token, refresh_token: data.refresh_token, scope: data.scope, instance_url: data.instance_url || base });
  if (data.error === "authorization_pending" || data.error === "slow_down") return send(res, 200, { status: "pending", slow: data.error === "slow_down" });
  send(res, 200, { status: "error", error: data.error_description || data.error || "Device flow failed" });
}

function handleOAuthResult(req, res) {
  const state = new URL(req.url, "http://x").searchParams.get("state");
  const entry = pending.get(state);
  if (!entry) return send(res, 404, { error: "Unknown login attempt" });
  if (!entry.result) return send(res, 200, { status: "pending" });
  pending.delete(state);
  send(res, 200, { status: "done", ...entry.result });
}

async function handleUpload(req, res) {
  const token = req.headers["x-access-token"];
  const base = normalizeDomain(req.headers["x-instance-url"] || req.headers["x-domain"]);
  const fileName = decodeURIComponent(req.headers["x-file-name"] || "upload.bin");
  const title = decodeURIComponent(req.headers["x-title"] || fileName);
  const linkedEntityId = decodeURIComponent(req.headers["x-linked-entity-id"] || "");
  if (!token) return send(res, 400, { error: "Missing access token" });

  const bytes = await readBody(req);
  if (!bytes.length) return send(res, 400, { error: "Empty file" });

  const meta = { Title: title, PathOnClient: fileName };
  if (linkedEntityId) meta.FirstPublishLocationId = linkedEntityId; // attaches file to a record

  const form = new FormData();
  form.append("entity_content", new Blob([JSON.stringify(meta)], { type: "application/json" }), "entity_content");
  form.append("VersionData", new Blob([bytes]), fileName);

  const r = await fetch(`${base}/services/data/${API_VERSION}/sobjects/ContentVersion`, {
    method: "POST",
    headers: { Authorization: "Bearer " + token },
    body: form,
  });
  const data = await r.json().catch(() => ({}));
  send(res, r.ok ? 200 : r.status, data);
}

const server = http.createServer(async (req, res) => {
  try {
    if (req.method === "GET" && (req.url === "/" || req.url === "/index.html")) {
      res.writeHead(200, { "Content-Type": "text/html; charset=utf-8" });
      return res.end(fs.readFileSync(path.join(__dirname, "public", "index.html")));
    }
    if (req.method === "POST" && req.url === "/api/token") return await handleToken(req, res);
    if (req.method === "POST" && req.url === "/api/oauth/start") return await handleOAuthStart(req, res);
    if (req.method === "POST" && req.url === "/api/device/start") return await handleDeviceStart(req, res);
    if (req.method === "POST" && req.url === "/api/device/poll") return await handleDevicePoll(req, res);
    if (req.method === "GET" && req.url.startsWith("/callback")) return await handleCallback(req, res);
    if (req.method === "GET" && req.url.startsWith("/api/oauth/result")) return handleOAuthResult(req, res);
    if (req.method === "POST" && req.url === "/api/upload") return await handleUpload(req, res);
    send(res, 404, { error: "Not found" });
  } catch (e) {
    send(res, 500, { error: e.message });
  }
});

// Bind to loopback only: credentials never leave your machine except to Salesforce.
server.listen(PORT, "127.0.0.1", () => console.log(`Salesforce uploader: http://127.0.0.1:${PORT}`));
