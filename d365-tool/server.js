// Local Dynamics 365 (Dataverse) + SharePoint (Microsoft Graph) test tool. No dependencies (Node 18+).
// Run: node server.js  ->  http://127.0.0.1:3838
const http = require("node:http");
const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");

const PORT = Number(process.env.PORT || 3838);
const INSECURE = process.env.D365_ALLOW_INSECURE === "1"; // tests only: allow loopback http mocks
const AUTHORITY = INSECURE && process.env.AUTHORITY_BASE ? process.env.AUTHORITY_BASE : "https://login.microsoftonline.com";
const GRAPH = INSECURE && process.env.GRAPH_BASE ? process.env.GRAPH_BASE : "https://graph.microsoft.com";
const GRAPH_SCOPE_HOST = "https://graph.microsoft.com";
const REDIRECT_URI = `http://localhost:${PORT}/callback`;
const CHUNK = 327680 * 16; // 5 MiB, must be a multiple of 320 KiB for Graph upload sessions
const SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024;

class HttpError extends Error {
  constructor(status, message, detail) { super(message); this.status = status; this.detail = detail; }
}

// ---- validation ------------------------------------------------------------
const GUID = /^[0-9a-f]{8}-([0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
function tenantOf(t) {
  t = String(t || "").trim();
  if (!/^[a-z0-9][a-z0-9.-]*$/i.test(t)) throw new HttpError(400, "Tenant (GUID or domain like contoso.onmicrosoft.com) is required");
  return t;
}
function orgOf(u) {
  u = String(u || "").trim().replace(/\/+$/, "");
  if (INSECURE && /^http:\/\/(127\.0\.0\.1|localhost)(:\d+)?$/i.test(u)) return u;
  if (!/^https:\/\/[a-z0-9-]+(\.crm\d*)?\.(dynamics\.com|dynamics\.cn|microsoftdynamics\.us)$/i.test(u))
    throw new HttpError(400, "Dynamics org URL must look like https://<org>.crm5.dynamics.com");
  return u;
}
function guidOf(id) {
  id = String(id || "").trim().replace(/^\{|\}$/g, "");
  if (!GUID.test(id)) throw new HttpError(400, "Record ID must be a GUID");
  return id.toLowerCase();
}

// ---- http helpers ------------------------------------------------------------
function readBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    req.on("data", (c) => chunks.push(c));
    req.on("end", () => resolve(Buffer.concat(chunks)));
    req.on("error", reject);
  });
}
const readJson = async (req) => JSON.parse((await readBody(req)).toString() || "{}");
function send(res, status, obj) { res.writeHead(status, { "Content-Type": "application/json" }); res.end(JSON.stringify(obj)); }
const firstLine = (s) => String(s || "").split(/\r?\n/)[0];

async function formPost(url, params) {
  const r = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded", Accept: "application/json" },
    body: new URLSearchParams(params),
  });
  return { ok: r.ok, status: r.status, data: await r.json().catch(() => ({})) };
}
const tokenUrl = (tenant) => `${AUTHORITY}/${tenant}/oauth2/v2.0/token`;
const tokenError = (d, fallback) => firstLine(d.error_description) || d.error || fallback;
function tokenOut(d) {
  return { access_token: d.access_token, refresh_token: d.refresh_token, scope: d.scope, expires_in: d.expires_in };
}

// kind "app" = client credentials (.default), "delegated" = user flows
function scopesFor(resource, orgUrl, kind) {
  if (resource === "graph") return kind === "app" ? `${GRAPH_SCOPE_HOST}/.default` : `${GRAPH_SCOPE_HOST}/Sites.ReadWrite.All offline_access`;
  if (resource === "dataverse") { const o = orgOf(orgUrl); return kind === "app" ? `${o}/.default` : `${o}/user_impersonation offline_access`; }
  throw new HttpError(400, 'resource must be "dataverse" or "graph"');
}

// ---- token flows -------------------------------------------------------------
// grant: "client_credentials" (default) | "refresh_token". A refresh token can mint a token for the OTHER resource too.
async function handleToken(req, res) {
  const { tenant, clientId, clientSecret, grant, refreshToken, resource, orgUrl } = await readJson(req);
  if (!clientId) throw new HttpError(400, "clientId is required");
  const t = tenantOf(tenant);
  const params = { client_id: clientId };
  if (clientSecret) params.client_secret = clientSecret;
  if (grant === "refresh_token") {
    if (!refreshToken) throw new HttpError(400, "refreshToken is required");
    params.grant_type = "refresh_token";
    params.refresh_token = refreshToken;
    params.scope = scopesFor(resource, orgUrl, "delegated");
  } else {
    if (!clientSecret) throw new HttpError(400, "clientSecret is required");
    params.grant_type = "client_credentials";
    params.scope = scopesFor(resource, orgUrl, "app");
  }
  const { ok, status, data } = await formPost(tokenUrl(t), params);
  if (!ok) throw new HttpError(status, tokenError(data, "Token request failed"), data);
  send(res, 200, tokenOut(data));
}

async function handleDeviceStart(req, res) {
  const { tenant, clientId, resource, orgUrl } = await readJson(req);
  if (!clientId) throw new HttpError(400, "clientId is required");
  const t = tenantOf(tenant);
  const { ok, status, data } = await formPost(`${AUTHORITY}/${t}/oauth2/v2.0/devicecode`, { client_id: clientId, scope: scopesFor(resource, orgUrl, "delegated") });
  if (!ok) throw new HttpError(status, tokenError(data, "Device flow start failed"), data);
  send(res, 200, { device_code: data.device_code, user_code: data.user_code, verification_uri: data.verification_uri, interval: data.interval || 5, expires_in: data.expires_in });
}

async function handleDevicePoll(req, res) {
  const { tenant, clientId, clientSecret, deviceCode } = await readJson(req);
  const t = tenantOf(tenant);
  // Apps that are not "public clients" must present their secret when redeeming the device code.
  const params = { grant_type: "urn:ietf:params:oauth:grant-type:device_code", client_id: clientId, device_code: deviceCode };
  if (clientSecret) params.client_secret = clientSecret;
  const { ok, data } = await formPost(tokenUrl(t), params);
  if (ok) return send(res, 200, { status: "done", ...tokenOut(data) });
  if (data.error === "authorization_pending" || data.error === "slow_down") return send(res, 200, { status: "pending", slow: data.error === "slow_down" });
  send(res, 200, { status: "error", error: tokenError(data, "Device flow failed") });
}

// Authorization Code + PKCE
const pending = new Map(); // state -> { tenant, clientId, clientSecret, scope, verifier, result }
async function handleOAuthStart(req, res) {
  const { tenant, clientId, clientSecret, resource, orgUrl } = await readJson(req);
  if (!clientId) throw new HttpError(400, "clientId is required");
  const t = tenantOf(tenant);
  const scope = scopesFor(resource, orgUrl, "delegated");
  const state = crypto.randomBytes(16).toString("hex");
  const verifier = crypto.randomBytes(48).toString("base64url");
  const challenge = crypto.createHash("sha256").update(verifier).digest("base64url");
  pending.set(state, { tenant: t, clientId, clientSecret, scope, verifier, result: null });
  const url = new URL(`${AUTHORITY}/${t}/oauth2/v2.0/authorize`);
  url.search = new URLSearchParams({ client_id: clientId, response_type: "code", redirect_uri: REDIRECT_URI, response_mode: "query", scope, state, code_challenge: challenge, code_challenge_method: "S256" }).toString();
  send(res, 200, { url: url.toString(), state, redirect_uri: REDIRECT_URI });
}

async function handleCallback(req, res) {
  const q = new URL(req.url, "http://x").searchParams;
  const entry = pending.get(q.get("state"));
  let msg = "Login complete. You can close this window.";
  if (!entry) msg = "Unknown or expired login attempt.";
  else if (q.get("error")) {
    entry.result = { error: firstLine(q.get("error_description")) || q.get("error") };
    msg = "Login failed: " + entry.result.error;
  } else {
    const params = { grant_type: "authorization_code", code: q.get("code"), client_id: entry.clientId, redirect_uri: REDIRECT_URI, code_verifier: entry.verifier, scope: entry.scope };
    if (entry.clientSecret) params.client_secret = entry.clientSecret;
    const { ok, data } = await formPost(tokenUrl(entry.tenant), params);
    if (ok) entry.result = tokenOut(data);
    else { entry.result = { error: tokenError(data, "Code exchange failed") }; msg = "Login failed: " + entry.result.error; }
  }
  res.writeHead(200, { "Content-Type": "text/html; charset=utf-8" });
  res.end(`<p style="font:16px system-ui;margin:40px">${msg.replace(/</g, "&lt;")}</p><script>setTimeout(()=>window.close(),800)</script>`);
}

function handleOAuthResult(req, res) {
  const entry = pending.get(new URL(req.url, "http://x").searchParams.get("state"));
  if (!entry) return send(res, 404, { error: "Unknown login attempt" });
  if (!entry.result) return send(res, 200, { status: "pending" });
  pending.delete(new URL(req.url, "http://x").searchParams.get("state"));
  send(res, 200, { status: "done", ...entry.result });
}

// ---- Dataverse ---------------------------------------------------------------
async function dv(org, token, pathAndQuery) {
  if (!token) throw new HttpError(400, "Missing Dataverse access token");
  const r = await fetch(`${org}/api/data/v9.2/${pathAndQuery}`, {
    headers: { Authorization: "Bearer " + token, Accept: "application/json", "OData-MaxVersion": "4.0", "OData-Version": "4.0" },
  });
  const data = await r.json().catch(() => ({}));
  if (!r.ok) throw new HttpError(r.status, firstLine(data?.error?.message) || `Dataverse error ${r.status}`, data);
  return data;
}

async function handleWhoAmI(req, res) {
  const { orgUrl, token } = await readJson(req);
  send(res, 200, await dv(orgOf(orgUrl), token, "WhoAmI"));
}

async function handleDocLocations(req, res) {
  const { orgUrl, token, regardingId } = await readJson(req);
  const org = orgOf(orgUrl);
  const id = guidOf(regardingId);
  const select = "sharepointdocumentlocationid,name,relativeurl,absoluteurl,_parentsiteorlocation_value";
  const data = await dv(org, token, `sharepointdocumentlocations?$select=${select}&$filter=_regardingobjectid_value%20eq%20${id}`);
  const locations = (data.value || []).map((l) => ({ ...l, folderUrl: l.absoluteurl || null }));
  send(res, 200, { count: locations.length, locations });
}

// ---- SharePoint via Graph ------------------------------------------------------
async function graph(token, pathAndQuery, init = {}) {
  const r = await fetch(`${GRAPH}/v1.0${pathAndQuery}`, { ...init, headers: { Authorization: "Bearer " + token, ...(init.headers || {}) } });
  const data = await r.json().catch(() => ({}));
  if (!r.ok) throw new HttpError(r.status, firstLine(data?.error?.message) || `Graph error ${r.status}`, data);
  return data;
}
const encPath = (segs) => segs.map(encodeURIComponent).join("/");

// "https://host/sites/Site/<library>/<folder...>" -> { driveId, innerPath: [..folders] }
async function resolveFolder(token, folderUrl) {
  let u;
  try { u = new URL(folderUrl); } catch { throw new HttpError(400, "Folder URL is not a valid URL"); }
  if (u.protocol !== "https:" || !/^[a-z0-9-]+(-my)?\.sharepoint\.(com|us|cn|de)$/i.test(u.hostname))
    throw new HttpError(400, "Folder URL must be an https SharePoint URL (…sharepoint.com)");
  const segs = u.pathname.split("/").filter(Boolean).map(decodeURIComponent);
  const sitePath = /^(sites|teams)$/i.test(segs[0] || "") && segs[1] ? "/" + segs.slice(0, 2).join("/") : "";
  const site = await graph(token, `/sites/${u.hostname}${sitePath ? ":" + sitePath.split("/").map(encodeURIComponent).join("/") : ""}`);
  const drives = (await graph(token, `/sites/${site.id}/drives?$select=id,name,webUrl`)).value || [];
  const full = decodeURIComponent(u.origin + u.pathname).replace(/\/+$/, "").toLowerCase();
  let best = null, bestSegs = 0;
  for (const d of drives) {
    const w = decodeURIComponent(d.webUrl || "").replace(/\/+$/, "").toLowerCase();
    if (w && (full === w || full.startsWith(w + "/")) && w.length > (best ? decodeURIComponent(best.webUrl).length : 0)) {
      best = d; bestSegs = new URL(d.webUrl).pathname.split("/").filter(Boolean).length;
    }
  }
  if (!best) throw new HttpError(404, `No document library on this site matches the folder URL (libraries: ${drives.map((d) => d.name).join(", ") || "none"})`);
  return { driveId: best.id, driveName: best.name, innerPath: segs.slice(bestSegs) };
}

async function handleUpload(req, res) {
  const token = req.headers["x-token"];
  const folderUrl = decodeURIComponent(req.headers["x-folder-url"] || "");
  const fileName = decodeURIComponent(req.headers["x-file-name"] || "upload.bin");
  const conflict = ["rename", "replace", "fail"].includes(req.headers["x-conflict"]) ? req.headers["x-conflict"] : "rename";
  if (!token) throw new HttpError(400, "Missing Graph access token");
  if (!fileName.trim() || /[\\/]/.test(fileName)) throw new HttpError(400, "Invalid file name");
  const bytes = await readBody(req);
  if (!bytes.length) throw new HttpError(400, "Empty file");

  const { driveId, driveName, innerPath } = await resolveFolder(token, folderUrl);
  const itemPath = encPath([...innerPath, fileName]);
  let item;
  if (bytes.length <= SIMPLE_UPLOAD_MAX) {
    item = await graph(token, `/drives/${driveId}/root:/${itemPath}:/content?@microsoft.graph.conflictBehavior=${conflict}`, { method: "PUT", headers: { "Content-Type": "application/octet-stream" }, body: bytes });
  } else {
    const session = await graph(token, `/drives/${driveId}/root:/${itemPath}:/createUploadSession`, {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": conflict } }),
    });
    for (let start = 0; start < bytes.length; start += CHUNK) {
      const end = Math.min(start + CHUNK, bytes.length);
      // the upload URL is pre-authorized: never send the bearer token to it
      const r = await fetch(session.uploadUrl, { method: "PUT", headers: { "Content-Range": `bytes ${start}-${end - 1}/${bytes.length}`, "Content-Length": String(end - start) }, body: bytes.subarray(start, end) });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) throw new HttpError(r.status, firstLine(data?.error?.message) || `Upload chunk failed (${r.status})`, data);
      if (end === bytes.length) item = data;
    }
  }
  send(res, 200, { id: item.id, name: item.name, size: item.size, webUrl: item.webUrl, library: driveName, folder: "/" + innerPath.join("/") });
}

// ---- raw queries (read-only GET) -----------------------------------------------
// Accepts "sharepointdocumentlocations?$select=..." (also tolerates a leading /api/data/v9.2/ or full path).
function relPath(q, stripPrefixes) {
  let s = String(q || "").trim();
  for (const pre of stripPrefixes) if (s.toLowerCase().startsWith(pre)) s = s.slice(pre.length);
  s = s.replace(/^\/+/, "");
  if (!s) throw new HttpError(400, "Query is empty");
  if (/^[a-z][a-z0-9+.-]*:\/\//i.test(s) || s.includes("..") || s.includes("\\")) throw new HttpError(400, "Query must be a relative path (no full URL, no ..)");
  return s;
}

async function handleDataverseQuery(req, res) {
  const { orgUrl, token, query } = await readJson(req);
  const org = orgOf(orgUrl);
  const rel = relPath(query, ["api/data/v9.2/", "/api/data/v9.2/"]);
  const data = await dv(org, token, rel);
  send(res, 200, { url: `${org}/api/data/v9.2/${rel}`, data });
}

async function handleGraphQuery(req, res) {
  const { token, query } = await readJson(req);
  if (!token) throw new HttpError(400, "Missing Graph access token");
  const rel = relPath(query, ["v1.0/", "/v1.0/"]);
  const data = await graph(token, "/" + rel);
  send(res, 200, { url: `${GRAPH}/v1.0/${rel}`, data });
}

// ---- prefilled defaults (identifiers/placeholders; secrets only if YOU put them in your local file) ----
function loadDefaults() {
  const home = process.env.HOME || process.env.USERPROFILE || "";
  const candidates = [process.env.D365_DEFAULTS, path.join(__dirname, "defaults.local.json"), home && path.join(home, ".d365-tool", "defaults.json"), path.join(__dirname, "defaults.builtin.json"), path.join(__dirname, "defaults.example.json")].filter(Boolean);
  for (const f of candidates) {
    try { return { source: path.basename(f), ...JSON.parse(fs.readFileSync(f, "utf8")) }; } catch {}
  }
  return { source: "none", profiles: [] };
}
const handleDefaults = (req, res) => send(res, 200, loadDefaults());

// ---- profile check: tells you what is wrong BEFORE you try the flow ---------------------------------------
// Most checks need no secret and no sign-in (public discovery endpoints + deliberately wrong probes).
// With a secret entered, it also gets real tokens and tests Dataverse + SharePoint access.
async function probe(url, init = {}) {
  try { return { r: await fetch(url, { redirect: "manual", signal: AbortSignal.timeout(8000), ...init }) }; }
  catch (e) { return { error: (e.name === "TimeoutError" && "timed out") || (e.cause && e.cause.code) || e.message }; }
}
const guidIn = (x) => (/[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}/i.exec(String(x || "")) || [])[0] || null;

function appVerdict({ ok, data }, hadRealSecret) {
  const codes = data.error_codes || [];
  if (ok) return ["pass", "secret accepted by Microsoft"];
  if (codes.includes(700016)) return ["fail", "app registration not found in this tenant (wrong client ID, or wrong tenant)"];
  if (codes.includes(700025)) return ["pass", "app is a public client: device code works without a secret"];
  if (codes.includes(7000222)) return ["fail", "the client secret has EXPIRED: create a new one in Entra → Certificates & secrets"];
  if (codes.includes(7000215)) return hadRealSecret
    ? ["fail", "the client secret is wrong (paste the secret Value, not the Secret ID)"]
    : ["pass", "app exists in this tenant (secret not checked: none entered)"];
  return ["warn", tokenError(data, "unexpected response")];
}

async function handleCheck(req, res) {
  const { tenant, clientId, clientSecret, orgUrl, folderUrl, flow } = await readJson(req);
  const checks = [];
  const add = (name, status, detail) => checks.push({ name, status, detail });
  const hadSecret = !!clientSecret;

  // 1. tenant exists (public discovery document)
  let t, tenantGuid = null;
  try { t = tenantOf(tenant); } catch (e) { add("Tenant", "fail", e.message); }
  if (t) {
    const p = await probe(`${AUTHORITY}/${t}/v2.0/.well-known/openid-configuration`);
    if (p.error) add("Tenant", "fail", `cannot reach Microsoft sign-in: ${p.error}`);
    else if (p.r.status === 200) { const j = await p.r.json().catch(() => ({})); tenantGuid = guidIn(j.token_endpoint); add("Tenant", "pass", `exists${tenantGuid ? " (" + tenantGuid + ")" : ""}`); }
    else add("Tenant", "fail", `Microsoft does not know this tenant (HTTP ${p.r.status}): check the tenant ID or domain`);
  }

  // 2. app registration + secret
  const wantCC = flow !== "device";
  let ccOk = false;
  if (!clientId) add("App registration", "fail", "client ID is empty");
  else if (!tenantGuid) add("App registration", "skip", "skipped: tenant not confirmed");
  else {
    try {
      const probeScope = `${GRAPH_SCOPE_HOST}/.default`;
      const r = await formPost(tokenUrl(t), { grant_type: "client_credentials", client_id: clientId, client_secret: clientSecret || "check-only-invalid-secret", scope: probeScope });
      const [st, detail] = appVerdict(r, hadSecret);
      add(hadSecret ? "App registration + secret" : "App registration", st, detail);
      ccOk = r.ok;
    } catch (e) { add("App registration", "fail", e.message); }
  }

  // 3. device code (delegated) flow
  if (flow === "device" && tenantGuid && clientId) {
    try {
      const start = await formPost(`${AUTHORITY}/${t}/oauth2/v2.0/devicecode`, { client_id: clientId, scope: scopesFor("dataverse", orgUrl, "delegated") });
      if (!start.ok) add("Device code start", "fail", tokenError(start.data, "start failed") + " (permissions/consent for Dynamics CRM user_impersonation may be missing)");
      else {
        const poll = { grant_type: "urn:ietf:params:oauth:grant-type:device_code", client_id: clientId, device_code: start.data.device_code };
        if (clientSecret) poll.client_secret = clientSecret;
        const pr = await formPost(tokenUrl(t), poll);
        const c = pr.data.error_codes || [];
        // Microsoft only enforces client authentication AFTER a person approves (the pending answer comes first),
        // so "pending" cannot prove the app is a public client. Say exactly what is and is not known.
        if (pr.data.error === "authorization_pending" || pr.ok) {
          if (clientSecret) add("Device code login", "pass", "Microsoft accepts the device login; your secret is sent when the code is redeemed, so only the sign-in is left");
          else add("Device code login", "warn", "Microsoft accepts the device login start, but whether this app also needs its client secret is only revealed after someone signs in (this app asked for one before: AADSTS7000218). Fix once: Entra → this app → Authentication → Allow public client flows = Yes, or enter the secret before pressing Device code login");
        }
        else if (c.includes(7000218)) add("Device code login", "fail", clientSecret ? "Microsoft still wants a client assertion: " + tokenError(pr.data, "") : "app is not a public client, so a secret is required: in Entra → Authentication set Allow public client flows = Yes, or enter the secret and check again");
        else add("Device code login", "fail", tokenError(pr.data, "device login rejected"));
      }
    } catch (e) { add("Device code start", "fail", e.message); }
  }

  // 4. Dynamics org: exists, and belongs to this tenant (401 challenge names the tenant)
  let org = null;
  try { org = orgOf(orgUrl); } catch (e) { add("Dynamics org", "fail", e.message); }
  if (org) {
    const p = await probe(`${org}/api/data/v9.2/`);
    if (p.error) add("Dynamics org", "fail", /ENOTFOUND/.test(p.error) ? `${org} does not exist (DNS lookup failed): the environment was deleted or the URL is wrong. Find it in Power Platform admin center → Environments` : `cannot reach ${org}: ${p.error}`);
    else {
      const orgTenant = guidIn(p.r.headers.get("www-authenticate"));
      if (!orgTenant) add("Dynamics org", p.r.status === 401 ? "warn" : "fail", `reachable (HTTP ${p.r.status}) but did not say which tenant owns it`);
      else if (tenantGuid && orgTenant.toLowerCase() !== tenantGuid.toLowerCase()) add("Dynamics org", "fail", `exists but belongs to a DIFFERENT tenant (${orgTenant}), not ${tenantGuid}`);
      else add("Dynamics org", "pass", `exists and belongs to this tenant`);
    }
  }

  // 5. SharePoint host
  let spBase = null;
  if (folderUrl) {
    let u = null;
    try { u = new URL(folderUrl); } catch {}
    if (!u || u.protocol !== "https:" || !/^[a-z0-9-]+(-my)?\.sharepoint\.(com|us|cn|de)$/i.test(u.hostname)) add("SharePoint host", "fail", "folder URL must be an https …sharepoint.com URL");
    else {
      spBase = INSECURE && process.env.SP_PROBE_BASE ? process.env.SP_PROBE_BASE : `https://${u.hostname}`;
      const p = await probe(`${spBase}/`, { headers: { Authorization: "Bearer" } });
      if (p.error) add("SharePoint host", "fail", /ENOTFOUND/.test(p.error) ? `${u.hostname} does not exist: wrong SharePoint name` : `cannot reach ${u.hostname}: ${p.error}`);
      else {
        const realm = guidIn(p.r.headers.get("www-authenticate"));
        if (realm && tenantGuid && realm.toLowerCase() !== tenantGuid.toLowerCase()) add("SharePoint host", "fail", `exists but belongs to a DIFFERENT tenant (${realm})`);
        else add("SharePoint host", "pass", `${u.hostname} exists${realm ? " and belongs to this tenant" : ""}`);
      }
    }
  } else add("SharePoint host", "skip", "no folder URL entered");

  // 6. with a client secret: real tokens, Dataverse access, SharePoint access (client credentials only)
  if (wantCC && hadSecret && ccOk && tenantGuid) {
    let graphTok = null, dvTok = null;
    try {
      const g = await formPost(tokenUrl(t), { grant_type: "client_credentials", client_id: clientId, client_secret: clientSecret, scope: scopesFor("graph", orgUrl, "app") });
      if (g.ok) { graphTok = g.data.access_token; add("Graph token", "pass", "obtained (client credentials)"); }
      else add("Graph token", "fail", tokenError(g.data, "failed"));
    } catch (e) { add("Graph token", "fail", e.message); }
    if (org) {
      const d = await formPost(tokenUrl(t), { grant_type: "client_credentials", client_id: clientId, client_secret: clientSecret, scope: scopesFor("dataverse", orgUrl, "app") });
      if (d.ok) { dvTok = d.data.access_token; add("Dataverse token", "pass", "obtained (client credentials)"); }
      else add("Dataverse token", "fail", tokenError(d.data, "failed"));
    }
    if (dvTok) {
      try { const w = await dv(org, dvTok, "WhoAmI"); add("Dataverse access (Application User)", "pass", `app user works (UserId ${w.UserId})`); }
      catch (e) { add("Dataverse access (Application User)", "fail", `Dataverse rejected the app: add it as an Application User with a security role (Power Platform admin center → Application users). ${e.message}`); }
      try {
        const sites = await dv(org, dvTok, "sharepointsites?$select=name,absoluteurl&$top=5");
        const locs = await dv(org, dvTok, "sharepointdocumentlocations?$select=name&$top=1");
        if (!(sites.value || []).length) add("Dynamics SharePoint integration", "warn", "no SharePoint Sites configured in Dynamics yet (Settings → Document Management); document locations will be empty");
        else add("Dynamics SharePoint integration", "pass", `${sites.value.length} SharePoint site(s) configured; ${(locs.value || []).length ? "document locations exist" : "no document locations yet"}`);
      } catch (e) { add("Dynamics SharePoint integration", "warn", e.message); }
    }
    if (graphTok && folderUrl && spBase) {
      try {
        const f = await resolveFolder(graphTok, folderUrl);
        add("SharePoint access + library", "pass", `site reachable; library "${f.driveName}" found${f.innerPath.length ? "; folder /" + f.innerPath.join("/") + " is created on upload" : ""}`);
      } catch (e) { add("SharePoint access + library", "fail", /denied|Forbidden|403|Unauthorized/i.test(e.message) ? `Graph token works but SharePoint refuses it: grant the app Sites.ReadWrite.All (Application) with admin consent. ${e.message}` : e.message); }
    }
  } else if (wantCC && !hadSecret) add("Token + Dataverse + SharePoint access", "skip", "enter the client secret and check again to test these (needs no sign-in)");

  send(res, 200, { ok: !checks.some((c) => c.status === "fail"), checks });
}

// ---- server --------------------------------------------------------------------
const routes = {
  "POST /api/check": handleCheck,
  "POST /api/dataverse/query": handleDataverseQuery,
  "POST /api/graph/query": handleGraphQuery,
  "POST /api/token": handleToken,
  "POST /api/device/start": handleDeviceStart,
  "POST /api/device/poll": handleDevicePoll,
  "POST /api/oauth/start": handleOAuthStart,
  "POST /api/dataverse/whoami": handleWhoAmI,
  "POST /api/dataverse/doclocations": handleDocLocations,
  "POST /api/sharepoint/upload": handleUpload,
};

const server = http.createServer(async (req, res) => {
  try {
    const pathname = req.url.split("?")[0];
    if (req.method === "GET" && (pathname === "/" || pathname === "/index.html")) {
      res.writeHead(200, { "Content-Type": "text/html; charset=utf-8" });
      return res.end(fs.readFileSync(path.join(__dirname, "public", "index.html")));
    }
    if (req.method === "GET" && pathname === "/api/defaults") return handleDefaults(req, res);
    if (req.method === "GET" && pathname === "/callback") return await handleCallback(req, res);
    if (req.method === "GET" && pathname === "/api/oauth/result") return handleOAuthResult(req, res);
    const h = routes[`${req.method} ${pathname}`];
    if (!h) return send(res, 404, { error: "Not found" });
    await h(req, res);
  } catch (e) {
    if (e instanceof HttpError) return send(res, e.status, { error: e.message, detail: e.detail });
    send(res, 500, { error: e.message });
  }
});

// Loopback only: secrets and tokens never leave your machine except to Microsoft.
// `ready` resolves instead of throwing, so the Electron app can handle a busy port gracefully.
const ready = new Promise((resolve) => {
  server.once("listening", () => { console.log(`D365 + SharePoint tool: http://127.0.0.1:${PORT}`); resolve({ ok: true }); });
  server.once("error", (error) => resolve({ ok: false, error }));
});
server.listen(PORT, "127.0.0.1");
module.exports = { ready, PORT };

if (require.main === module) ready.then((r) => {
  if (r.ok) return;
  console.error(r.error && r.error.code === "EADDRINUSE"
    ? `Port ${PORT} is already in use (another copy of this tool, or another program). Stop it, or run with PORT=<other>.`
    : `Server failed to start: ${r.error && r.error.message}`);
  process.exit(1);
});
