// Black-box tests: spawn the real server plus a mock Microsoft (Entra + Dataverse + Graph). Run: npm test
const { test, before, after } = require("node:test");
const assert = require("node:assert/strict");
const http = require("node:http");
const crypto = require("node:crypto");
const { spawn } = require("node:child_process");
const path = require("node:path");

const APP_PORT = 3921, MS_PORT = 3922;
const APP = `http://127.0.0.1:${APP_PORT}`;
const MS = `http://127.0.0.1:${MS_PORT}`;
const TENANT = "11111111-2222-3333-4444-555555555555";
const REGARDING = "22222222-3333-4444-5555-666666666666";

const ms = { orgTenant: TENANT, spSites: [], tokenCalls: [], codes: new Map(), devicePolls: 0, deviceMode: "approve", dvCalls: [], graphCalls: [], puts: [], sessions: new Map(), chunks: [], uploadAuthHeaders: [] };
const readRaw = (req) => new Promise((r) => { const c = []; req.on("data", (d) => c.push(d)); req.on("end", () => r(Buffer.concat(c))); });
const json = (res, status, o, h = {}) => { res.writeHead(status, { "Content-Type": "application/json", ...h }); res.end(JSON.stringify(o)); };
const aad = (res, status, error, desc, codes = [7000215]) => json(res, status, { error, error_description: `${desc}\r\nTrace ID: abc\r\nCorrelation ID: def`, error_codes: codes });

function tokenFor(scope, clientId) {
  if (clientId === "no-appuser" && scope.includes(MS)) return "nouser-token";
  if (scope.includes(MS)) return "dv-token";
  if (scope.includes("graph.microsoft.com")) return "graph-token";
  return "other-token";
}

const SITE_DRIVES = [
  { id: "drv-docs", name: "Documents", webUrl: `https://contoso.sharepoint.com/sites/Sales/Shared%20Documents` },
  { id: "drv-account", name: "account", webUrl: `https://contoso.sharepoint.com/sites/Sales/account` },
];

const mock = http.createServer(async (req, res) => {
  const url = new URL(req.url, MS);
  const p = decodeURIComponent(url.pathname);
  const auth = req.headers.authorization;

  // ---- discovery used by the profile check ----
  if (p === `/${TENANT}/v2.0/.well-known/openid-configuration`) return json(res, 200, { token_endpoint: `${MS}/${TENANT}/oauth2/token` });
  if (/\/v2\.0\/\.well-known\/openid-configuration$/.test(p)) return json(res, 400, { error: "invalid_tenant" });
  if (p === "/api/data/v9.2/" && !auth) { res.writeHead(401, { "WWW-Authenticate": `Bearer authorization_uri=${MS}/${ms.orgTenant}/oauth2/authorize, resource_id=${MS}` }); return res.end(); }
  if (p === "/" && req.method === "GET") { res.writeHead(401, { "WWW-Authenticate": `Bearer realm="${ms.orgTenant}",client_id="00000003-0000-0ff1-ce00-000000000000"` }); return res.end(); }
  if (p === "/api/data/v9.2/sharepointsites" && (auth === "Bearer dv-token")) return json(res, 200, { value: ms.spSites });

  // ---- Entra ----
  if (p === `/${TENANT}/oauth2/v2.0/authorize`) {
    const q = url.searchParams;
    const code = "code-" + crypto.randomBytes(4).toString("hex");
    ms.codes.set(code, { challenge: q.get("code_challenge"), scope: q.get("scope") });
    ms.lastAuthorize = Object.fromEntries(q);
    res.writeHead(302, { Location: `${q.get("redirect_uri")}?code=${code}&state=${q.get("state")}` });
    return res.end();
  }
  if (p === `/${TENANT}/oauth2/v2.0/devicecode`) {
    const f = Object.fromEntries(new URLSearchParams((await readRaw(req)).toString()));
    ms.tokenCalls.push({ endpoint: "devicecode", ...f });
    if (f.client_id === "public-off") return aad(res, 400, "invalid_client", "AADSTS7000218: The request body must contain client_assertion or client_secret.", [7000218]);
    return json(res, 200, { device_code: "dev123", user_code: "ABCD1234", verification_uri: "https://microsoft.com/devicelogin", interval: 1, expires_in: 900 });
  }
  if (p === `/${TENANT}/oauth2/v2.0/token`) {
    const f = Object.fromEntries(new URLSearchParams((await readRaw(req)).toString()));
    ms.tokenCalls.push({ endpoint: "token", ...f });
    if (f.grant_type === "client_credentials") {
      if (f.client_id === "missing-app") return aad(res, 400, "unauthorized_client", "AADSTS700016: Application with identifier 'missing-app' was not found in the directory.", [700016]);
      if (f.client_id === "public-app") return aad(res, 401, "invalid_client", "AADSTS700025: Client is public so neither 'client_assertion' nor 'client_secret' should be presented.", [700025]);
      if (f.client_id === "expired-secret") return aad(res, 401, "invalid_client", "AADSTS7000222: The provided client secret keys are expired.", [7000222]);
      if (f.client_secret !== "good-secret") return aad(res, 401, "invalid_client", "AADSTS7000215: Invalid client secret provided.");
      return json(res, 200, { access_token: tokenFor(f.scope, f.client_id), token_type: "Bearer", expires_in: 3599 });
    }
    if (f.grant_type === "refresh_token") {
      if (f.refresh_token !== "good-refresh") return aad(res, 400, "invalid_grant", "AADSTS70000: The refresh token is expired.");
      return json(res, 200, { access_token: tokenFor(f.scope), refresh_token: "rotated-refresh", scope: f.scope, expires_in: 3599 });
    }
    if (f.grant_type === "urn:ietf:params:oauth:grant-type:device_code") {
      ms.devicePolls++;
      if (f.client_id === "confidential" && f.client_secret !== "good-secret") return aad(res, 401, "invalid_client", "AADSTS7000218: The request body must contain the following parameter: 'client_assertion' or 'client_secret'.", [7000218]);
      if (ms.deviceMode === "declined") return aad(res, 400, "authorization_declined", "AADSTS70007: The user declined.");
      if (ms.deviceMode === "expired") return aad(res, 400, "expired_token", "AADSTS70019: Verification code expired.");
      if (ms.deviceMode === "slow") return aad(res, 400, "slow_down", "slow");
      if (ms.devicePolls < 2) return aad(res, 400, "authorization_pending", "AADSTS70016: pending");
      return json(res, 200, { access_token: "dev-user-token", refresh_token: "dev-refresh", scope: "user_impersonation", expires_in: 3599 });
    }
    if (f.grant_type === "authorization_code") {
      const c = ms.codes.get(f.code);
      if (!c) return aad(res, 400, "invalid_grant", "AADSTS70000: invalid authorization code");
      if (crypto.createHash("sha256").update(f.code_verifier || "").digest("base64url") !== c.challenge) return aad(res, 400, "invalid_grant", "AADSTS501481: code_verifier mismatch");
      ms.codes.delete(f.code); ms.lastExchange = f;
      return json(res, 200, { access_token: "ac-token", refresh_token: "ac-refresh", scope: c.scope, expires_in: 3599 });
    }
    return aad(res, 400, "unsupported_grant_type", "bad grant");
  }

  // ---- Dataverse ----
  if (p.startsWith("/api/data/v9.2/")) {
    ms.dvCalls.push({ path: p, query: url.search, auth, headers: req.headers });
    if (auth !== "Bearer dv-token" && auth !== "Bearer dev-user-token") return json(res, 401, { error: { code: "0x80072ee7", message: "Authorization has been denied for this request." } });
    if (p.endsWith("/WhoAmI")) return json(res, 200, { UserId: "u-1", BusinessUnitId: "bu-1", OrganizationId: "org-1" });
    if (p.endsWith("/sharepointdocumentlocations")) {
      const filter = url.searchParams.get("$filter") || "";
      if (filter.includes("00000000-0000-0000-0000-000000000000")) return json(res, 200, { value: [] });
      return json(res, 200, { value: [
        { sharepointdocumentlocationid: "loc-1", name: "Documents on Default Site 1", relativeurl: "account/Contoso_ABC", absoluteurl: "https://contoso.sharepoint.com/sites/Sales/account/Contoso_ABC", _parentsiteorlocation_value: "site-1" },
        { sharepointdocumentlocationid: "loc-2", name: "No URL", relativeurl: "x", absoluteurl: null, _parentsiteorlocation_value: "site-1" },
      ] });
    }
  }

  // ---- Graph ----
  if (p.startsWith("/v1.0/")) {
    ms.graphCalls.push({ method: req.method, path: p + url.search, raw: url.pathname, auth });
    if (auth !== "Bearer graph-token") return json(res, 401, { error: { code: "InvalidAuthenticationToken", message: "Access token validation failure. Invalid audience." } });
    let m;
    if (req.method === "GET" && p === "/v1.0/sites/contoso.sharepoint.com:/sites/Sales") return json(res, 200, { id: "site-sales" });
    if (req.method === "GET" && p === "/v1.0/sites/contoso.sharepoint.com") return json(res, 200, { id: "site-root" });
    if (req.method === "GET" && p === "/v1.0/sites/contoso.sharepoint.com:/sites/Sales:/drives") return json(res, 200, { value: SITE_DRIVES });
    if (req.method === "GET" && p === "/v1.0/sites/site-sales/drives") return json(res, 200, { value: SITE_DRIVES });
    if (req.method === "GET" && p === "/v1.0/sites/site-root/drives") return json(res, 200, { value: [{ id: "drv-root", name: "Documents", webUrl: "https://contoso.sharepoint.com/Shared%20Documents" }] });
    if (req.method === "GET" && p.startsWith("/v1.0/sites/")) return json(res, 404, { error: { code: "itemNotFound", message: "Requested site could not be found" } });
    if (req.method === "PUT" && (m = /^\/v1\.0\/drives\/([^/]+)\/root:\/(.+):\/content$/.exec(p))) {
      const raw = await readRaw(req);
      ms.puts.push({ drive: m[1], itemPath: m[2], conflict: url.searchParams.get("@microsoft.graph.conflictBehavior"), raw });
      return json(res, 201, { id: "item-1", name: m[2].split("/").pop(), size: raw.length, webUrl: `https://contoso.sharepoint.com/${m[2]}` });
    }
    if (req.method === "POST" && (m = /^\/v1\.0\/drives\/([^/]+)\/root:\/(.+):\/createUploadSession$/.exec(p))) {
      const body = JSON.parse((await readRaw(req)).toString() || "{}");
      const id = "s" + ms.sessions.size;
      ms.sessions.set(id, { drive: m[1], itemPath: m[2], conflict: body.item["@microsoft.graph.conflictBehavior"], parts: [] });
      return json(res, 200, { uploadUrl: `${MS}/upload/${id}` });
    }
  }
  if (req.method === "PUT" && p.startsWith("/upload/")) {
    const s = ms.sessions.get(p.split("/").pop());
    ms.uploadAuthHeaders.push(req.headers.authorization);
    const raw = await readRaw(req);
    const cr = /bytes (\d+)-(\d+)\/(\d+)/.exec(req.headers["content-range"] || "");
    s.parts.push({ start: +cr[1], end: +cr[2], total: +cr[3], raw });
    if (+cr[2] + 1 < +cr[3]) return json(res, 202, { nextExpectedRanges: [`${+cr[2] + 1}-`] });
    return json(res, 201, { id: "item-big", name: s.itemPath.split("/").pop(), size: +cr[3], webUrl: `https://contoso.sharepoint.com/${s.itemPath}` });
  }
  json(res, 404, { error: "mock: not found " + p });
});

let proc;
const post = async (p, body, headers = {}) => {
  const r = await fetch(APP + p, { method: "POST", headers: { "Content-Type": "application/json", ...headers }, body: typeof body === "string" || Buffer.isBuffer(body) ? body : JSON.stringify(body) });
  return { status: r.status, body: await r.json() };
};
const app = { tenant: TENANT, clientId: "cid", clientSecret: "good-secret", orgUrl: MS };

before(async () => {
  await new Promise((r) => mock.listen(MS_PORT, "127.0.0.1", r));
  proc = spawn(process.execPath, [path.join(__dirname, "..", "server.js")], { env: { ...process.env, PORT: String(APP_PORT), D365_ALLOW_INSECURE: "1", D365_DEFAULTS: path.join(__dirname, "fixtures", "defaults.json"), SP_PROBE_BASE: MS, AUTHORITY_BASE: MS, GRAPH_BASE: MS }, stdio: "pipe" });
  for (let i = 0; i < 50; i++) { try { await fetch(APP + "/"); return; } catch { await new Promise((r) => setTimeout(r, 100)); } }
  throw new Error("server did not start");
});
after(() => { proc.kill(); mock.close(); });

// ---- static ----------------------------------------------------------------
test("serves UI with setup guide; unknown route 404", async () => {
  const t = await (await fetch(APP + "/")).text();
  assert.match(t, /Setup guide/);
  assert.match(t, /Device code login/);
  assert.equal((await fetch(APP + "/nope")).status, 404);
});

// ---- validation --------------------------------------------------------------
test("validation: bad tenant, bad org host, plain-http non-loopback org are rejected before any request", async () => {
  const n = ms.tokenCalls.length;
  assert.equal((await post("/api/token", { ...app, tenant: "bad tenant/../x" })).status, 400);
  assert.equal((await post("/api/token", { ...app, orgUrl: "https://evil.example.com" })).status, 400);
  assert.equal((await post("/api/token", { ...app, orgUrl: "http://evil.example.com" })).status, 400);
  assert.equal((await post("/api/token", { ...app, resource: "bogus" })).status, 400);
  assert.equal(ms.tokenCalls.length, n);
});
test("validation: real-looking Dynamics org URLs are accepted (scope shape)", async () => {
  // insecure mode still accepts genuine https dynamics hosts; it fails later at the network, not validation
  const r = await post("/api/oauth/start", { tenant: TENANT, clientId: "c", resource: "dataverse", orgUrl: "https://orgcontoso1.crm5.dynamics.com/" });
  assert.equal(r.status, 200);
  assert.equal(new URL(r.body.url).searchParams.get("scope"), "https://orgcontoso1.crm5.dynamics.com/user_impersonation offline_access");
});

// ---- client credentials -------------------------------------------------------
test("client credentials: dataverse scope is <org>/.default and yields the Dataverse token", async () => {
  const r = await post("/api/token", { ...app, resource: "dataverse" });
  assert.equal(r.status, 200);
  assert.equal(r.body.access_token, "dv-token");
  const c = ms.tokenCalls.at(-1);
  assert.equal(c.scope, `${MS}/.default`);
  assert.equal(c.grant_type, "client_credentials");
});
test("client credentials: graph scope is graph .default and yields the Graph token", async () => {
  const r = await post("/api/token", { ...app, resource: "graph" });
  assert.equal(r.body.access_token, "graph-token");
  assert.equal(ms.tokenCalls.at(-1).scope, "https://graph.microsoft.com/.default");
});
test("client credentials: missing secret/clientId -> 400; wrong secret surfaces first line of AADSTS error only", async () => {
  assert.equal((await post("/api/token", { ...app, clientSecret: "", resource: "graph" })).status, 400);
  assert.equal((await post("/api/token", { ...app, clientId: "", resource: "graph" })).status, 400);
  const r = await post("/api/token", { ...app, clientSecret: "bad", resource: "graph" });
  assert.equal(r.status, 401);
  assert.equal(r.body.error, "AADSTS7000215: Invalid client secret provided.");
  assert.deepEqual(r.body.detail.error_codes, [7000215]);
});
test("client credentials: invalid JSON -> 500 and server survives", async () => {
  assert.equal((await post("/api/token", "{nope")).status, 500);
  assert.equal((await fetch(APP + "/")).status, 200);
});

// ---- refresh ------------------------------------------------------------------
test("refresh: one refresh token mints tokens for both resources with the right scopes", async () => {
  const dvr = await post("/api/token", { tenant: TENANT, clientId: "cid", orgUrl: MS, resource: "dataverse", grant: "refresh_token", refreshToken: "good-refresh" });
  assert.equal(dvr.body.access_token, "dv-token");
  assert.equal(dvr.body.refresh_token, "rotated-refresh");
  assert.equal(ms.tokenCalls.at(-1).scope, `${MS}/user_impersonation offline_access`);
  const gr = await post("/api/token", { tenant: TENANT, clientId: "cid", orgUrl: MS, resource: "graph", grant: "refresh_token", refreshToken: "good-refresh" });
  assert.equal(gr.body.access_token, "graph-token");
  assert.equal(ms.tokenCalls.at(-1).scope, "https://graph.microsoft.com/Sites.ReadWrite.All offline_access");
  assert.equal(ms.tokenCalls.at(-1).client_secret, undefined);
});
test("refresh: sends secret when given; missing/expired token errors", async () => {
  await post("/api/token", { ...app, resource: "graph", grant: "refresh_token", refreshToken: "good-refresh" });
  assert.equal(ms.tokenCalls.at(-1).client_secret, "good-secret");
  assert.equal((await post("/api/token", { ...app, resource: "graph", grant: "refresh_token" })).status, 400);
  const r = await post("/api/token", { ...app, resource: "graph", grant: "refresh_token", refreshToken: "old" });
  assert.equal(r.status, 400);
  assert.match(r.body.error, /AADSTS70000/);
});

// ---- device code ----------------------------------------------------------------
test("device: start asks for delegated scopes incl. offline_access, sends no secret", async () => {
  const r = await post("/api/device/start", { tenant: TENANT, clientId: "cid", orgUrl: MS, resource: "dataverse" });
  assert.equal(r.status, 200);
  assert.equal(r.body.user_code, "ABCD1234");
  const c = ms.tokenCalls.at(-1);
  assert.equal(c.endpoint, "devicecode");
  assert.match(c.scope, /user_impersonation offline_access$/);
  assert.equal(c.client_secret, undefined);
  const g = await post("/api/device/start", { tenant: TENANT, clientId: "cid", resource: "graph" });
  assert.equal(g.status, 200);
  assert.match(ms.tokenCalls.at(-1).scope, /Sites\.ReadWrite\.All offline_access/);
});
test("device: public client flows off -> AADSTS7000218 surfaced; missing clientId -> 400", async () => {
  const r = await post("/api/device/start", { tenant: TENANT, clientId: "public-off", resource: "graph" });
  assert.equal(r.status, 400);
  assert.match(r.body.error, /AADSTS7000218/);
  assert.equal((await post("/api/device/start", { tenant: TENANT, resource: "graph" })).status, 400);
});
test("device: pending -> done with refresh token; slow_down; declined; expired", async () => {
  const body = { tenant: TENANT, clientId: "cid", deviceCode: "dev123" };
  ms.devicePolls = 0; ms.deviceMode = "approve";
  assert.equal((await post("/api/device/poll", body)).body.status, "pending");
  const done = (await post("/api/device/poll", body)).body;
  assert.deepEqual([done.status, done.access_token, done.refresh_token], ["done", "dev-user-token", "dev-refresh"]);
  assert.equal(ms.tokenCalls.at(-1).device_code, "dev123");
  ms.deviceMode = "slow";
  const s = (await post("/api/device/poll", body)).body;
  assert.deepEqual([s.status, s.slow], ["pending", true]);
  ms.deviceMode = "declined";
  assert.match((await post("/api/device/poll", body)).body.error, /AADSTS70007/);
  ms.deviceMode = "expired";
  assert.match((await post("/api/device/poll", body)).body.error, /AADSTS70019/);
  ms.deviceMode = "approve";
});

// ---- auth code + PKCE -------------------------------------------------------------
async function startLogin(extra = {}) {
  const s = await post("/api/oauth/start", { tenant: TENANT, clientId: "cid", orgUrl: MS, resource: "graph", ...extra });
  assert.equal(s.status, 200);
  return s.body;
}
async function browserLogin(s) {
  const r = await fetch(s.url, { redirect: "manual" });
  assert.equal(r.status, 302);
  const loc = new URL(r.headers.get("location"));
  return fetch(`${APP}${loc.pathname}${loc.search}`);
}
test("auth code: authorize URL has PKCE, delegated scope, localhost callback", async () => {
  const s = await startLogin();
  const u = new URL(s.url);
  assert.equal(u.searchParams.get("code_challenge_method"), "S256");
  assert.equal(u.searchParams.get("response_type"), "code");
  assert.equal(u.searchParams.get("redirect_uri"), `http://localhost:${APP_PORT}/callback`);
  assert.match(u.searchParams.get("scope"), /Sites\.ReadWrite\.All offline_access/);
});
test("auth code: full login (with and without secret), result single-use", async () => {
  const s = await startLogin({ clientSecret: "good-secret" });
  assert.equal((await (await fetch(`${APP}/api/oauth/result?state=${s.state}`)).json()).status, "pending");
  assert.match(await (await browserLogin(s)).text(), /Login complete/);
  assert.equal(ms.lastExchange.client_secret, "good-secret");
  assert.equal(ms.lastExchange.scope, new URL(s.url).searchParams.get("scope"));
  const res = await (await fetch(`${APP}/api/oauth/result?state=${s.state}`)).json();
  assert.deepEqual([res.status, res.access_token, res.refresh_token], ["done", "ac-token", "ac-refresh"]);
  assert.equal((await fetch(`${APP}/api/oauth/result?state=${s.state}`)).status, 404);
  const s2 = await startLogin();
  await browserLogin(s2);
  assert.equal(ms.lastExchange.client_secret, undefined);
});
test("auth code: denied, forged code, unknown state, missing clientId, unique state", async () => {
  const s = await startLogin();
  assert.match(await (await fetch(`${APP}/callback?error=access_denied&error_description=AADSTS65004%3A%20declined%0D%0ATrace&state=${s.state}`)).text(), /Login failed: AADSTS65004: declined/);
  const f = await startLogin();
  await fetch(`${APP}/callback?code=forged&state=${f.state}`);
  assert.match((await (await fetch(`${APP}/api/oauth/result?state=${f.state}`)).json()).error, /invalid authorization code/);
  assert.match(await (await fetch(`${APP}/callback?code=x&state=nope`)).text(), /Unknown or expired/);
  assert.equal((await post("/api/oauth/start", { tenant: TENANT, resource: "graph" })).status, 400);
  assert.notEqual((await startLogin()).state, (await startLogin()).state);
});

// ---- Dataverse ----------------------------------------------------------------------
test("dataverse: WhoAmI works with the Dataverse token", async () => {
  const r = await post("/api/dataverse/whoami", { orgUrl: MS, token: "dv-token" });
  assert.equal(r.status, 200);
  assert.equal(r.body.UserId, "u-1");
  assert.equal(ms.dvCalls.at(-1).auth, "Bearer dv-token");
  assert.equal(ms.dvCalls.at(-1).headers["odata-version"], "4.0");
});
test("dataverse: using the Graph token is a clear 401 (the original mistake)", async () => {
  const r = await post("/api/dataverse/whoami", { orgUrl: MS, token: "graph-token" });
  assert.equal(r.status, 401);
  assert.match(r.body.error, /Authorization has been denied/);
  assert.equal((await post("/api/dataverse/whoami", { orgUrl: MS, token: "" })).status, 400);
});
test("dataverse: document locations query, mapping, braces tolerated", async () => {
  const r = await post("/api/dataverse/doclocations", { orgUrl: MS, token: "dv-token", regardingId: `{${REGARDING.toUpperCase()}}` });
  assert.equal(r.status, 200);
  assert.equal(r.body.count, 2);
  assert.equal(r.body.locations[0].folderUrl, "https://contoso.sharepoint.com/sites/Sales/account/Contoso_ABC");
  assert.equal(r.body.locations[1].folderUrl, null);
  const q = new URLSearchParams(ms.dvCalls.at(-1).query);
  assert.equal(q.get("$filter"), `_regardingobjectid_value eq ${REGARDING}`);
  assert.match(q.get("$select"), /sharepointdocumentlocationid,name,relativeurl,absoluteurl,_parentsiteorlocation_value/);
});
test("dataverse: empty result; invalid GUID / OData injection rejected without a call", async () => {
  assert.equal((await post("/api/dataverse/doclocations", { orgUrl: MS, token: "dv-token", regardingId: "00000000-0000-0000-0000-000000000000" })).body.count, 0);
  const n = ms.dvCalls.length;
  for (const bad of ["", "abc", `${REGARDING}' or 1 eq 1`, `${REGARDING} or name ne null`])
    assert.equal((await post("/api/dataverse/doclocations", { orgUrl: MS, token: "dv-token", regardingId: bad })).status, 400, bad);
  assert.equal(ms.dvCalls.length, n);
});

// ---- SharePoint upload ---------------------------------------------------------------
const up = (o = {}) => ({ "x-token": "graph-token", "x-folder-url": encodeURIComponent("https://contoso.sharepoint.com/sites/Sales/account/Contoso_ABC"), "x-file-name": encodeURIComponent("contract 1.pdf"), "Content-Type": "application/octet-stream", ...o });

test("upload: picks the 'account' library, uploads into the sub-folder, binary intact, default conflict=rename", async () => {
  const bytes = Buffer.from([0x25, 0x50, 0x44, 0x46, 0x00, 0xff, 0xfe, 0x80, 0x0a, 0x0d]);
  const r = await post("/api/sharepoint/upload", bytes, up());
  assert.equal(r.status, 200);
  assert.deepEqual([r.body.library, r.body.folder, r.body.name], ["account", "/Contoso_ABC", "contract 1.pdf"]);
  const put = ms.puts.at(-1);
  assert.deepEqual([put.drive, put.itemPath, put.conflict], ["drv-account", "Contoso_ABC/contract 1.pdf", "rename"]);
  assert.ok(put.raw.equals(bytes));
  // on the wire the path must be percent-encoded
  assert.match(ms.graphCalls.filter((c) => c.method === "PUT").at(-1).raw, /root:\/Contoso_ABC\/contract%201\.pdf:\/content$/);
});
test("upload: URL-encoded Shared Documents library, nested folders, conflict option, unicode name", async () => {
  await post("/api/sharepoint/upload", Buffer.from("x"), up({ "x-folder-url": encodeURIComponent("https://contoso.sharepoint.com/sites/Sales/Shared%20Documents/2026/Q1"), "x-file-name": encodeURIComponent("báo cáo ✓.txt"), "x-conflict": "replace" }));
  const put = ms.puts.at(-1);
  assert.deepEqual([put.drive, put.conflict], ["drv-docs", "replace"]);
  assert.equal(put.itemPath, "2026/Q1/báo cáo ✓.txt");
});
test("upload: file at library root and root-site URL (no /sites/)", async () => {
  await post("/api/sharepoint/upload", Buffer.from("x"), up({ "x-folder-url": encodeURIComponent("https://contoso.sharepoint.com/sites/Sales/account") }));
  assert.equal(ms.puts.at(-1).itemPath, "contract 1.pdf");
  const r = await post("/api/sharepoint/upload", Buffer.from("x"), up({ "x-folder-url": encodeURIComponent("https://contoso.sharepoint.com/Shared Documents/Reports") }));
  assert.equal(r.status, 200);
  assert.deepEqual([ms.puts.at(-1).drive, ms.puts.at(-1).itemPath], ["drv-root", "Reports/contract 1.pdf"]);
});
test("upload: invalid conflict value falls back to rename", async () => {
  await post("/api/sharepoint/upload", Buffer.from("x"), up({ "x-conflict": "overwrite-everything" }));
  assert.equal(ms.puts.at(-1).conflict, "rename");
});
test("upload: >4 MB uses a resumable session in 5 MiB chunks, no bearer token sent to uploadUrl, bytes reassemble", async () => {
  const big = crypto.randomBytes(12 * 1024 * 1024 + 123);
  ms.uploadAuthHeaders.length = 0;
  const r = await post("/api/sharepoint/upload", big, up({ "x-conflict": "fail" }));
  assert.equal(r.status, 200);
  assert.equal(r.body.size, big.length);
  const s = [...ms.sessions.values()].at(-1);
  assert.equal(s.conflict, "fail");
  assert.equal(s.itemPath, "Contoso_ABC/contract 1.pdf");
  assert.equal(s.parts.length, 3);
  assert.ok(s.parts.slice(0, 2).every((p) => p.raw.length === 5242880 && p.raw.length % 327680 === 0));
  assert.ok(Buffer.concat(s.parts.map((p) => p.raw)).equals(big));
  assert.deepEqual(ms.uploadAuthHeaders, [undefined, undefined, undefined]);
});
test("upload: exactly 4 MB still uses simple PUT", async () => {
  const n = ms.puts.length;
  await post("/api/sharepoint/upload", crypto.randomBytes(4 * 1024 * 1024), up());
  assert.equal(ms.puts.length, n + 1);
});
test("upload: guards: missing token, empty file, bad filename, non-SharePoint/http host, bad URL, no Graph call made", async () => {
  const n = ms.graphCalls.length;
  assert.equal((await post("/api/sharepoint/upload", Buffer.from("x"), up({ "x-token": "" }))).status, 400);
  assert.equal((await post("/api/sharepoint/upload", Buffer.alloc(0), up())).status, 400);
  for (const name of ["a/b.txt", "..\\x.txt", "  "]) assert.equal((await post("/api/sharepoint/upload", Buffer.from("x"), up({ "x-file-name": encodeURIComponent(name) }))).status, 400, name);
  for (const bad of ["https://evil.example.com/sites/Sales/account", "http://contoso.sharepoint.com/sites/Sales/account", "not a url", "https://contoso.sharepoint.com.evil.com/x"])
    assert.equal((await post("/api/sharepoint/upload", Buffer.from("x"), up({ "x-folder-url": encodeURIComponent(bad) }))).status, 400, bad);
  assert.equal(ms.graphCalls.length, n);
});
test("upload: unknown library lists available ones; unknown site is 404; wrong audience token is 401", async () => {
  const lib = await post("/api/sharepoint/upload", Buffer.from("x"), up({ "x-folder-url": encodeURIComponent("https://contoso.sharepoint.com/sites/Sales/nolib/x") }));
  assert.equal(lib.status, 404);
  assert.match(lib.body.error, /libraries: Documents, account/);
  const site = await post("/api/sharepoint/upload", Buffer.from("x"), up({ "x-folder-url": encodeURIComponent("https://contoso.sharepoint.com/sites/Ghost/account") }));
  assert.equal(site.status, 404);
  const wrong = await post("/api/sharepoint/upload", Buffer.from("x"), up({ "x-token": "dv-token" }));
  assert.equal(wrong.status, 401);
  assert.match(wrong.body.error, /Invalid audience/);
});

// ---- end to end --------------------------------------------------------------------------
test("e2e: client creds -> list locations -> pick folder -> upload", async () => {
  const dv = (await post("/api/token", { ...app, resource: "dataverse" })).body.access_token;
  const loc = (await post("/api/dataverse/doclocations", { orgUrl: MS, token: dv, regardingId: REGARDING })).body.locations[0];
  const gt = (await post("/api/token", { ...app, resource: "graph" })).body.access_token;
  const r = await post("/api/sharepoint/upload", Buffer.from("hello"), up({ "x-token": gt, "x-folder-url": encodeURIComponent(loc.folderUrl) }));
  assert.equal(r.status, 200);
  assert.equal(r.body.folder, "/Contoso_ABC");
});
test("e2e: device login -> refresh into the other resource -> use it", async () => {
  ms.devicePolls = 1; ms.deviceMode = "approve";
  const login = (await post("/api/device/poll", { tenant: TENANT, clientId: "cid", deviceCode: "dev123" })).body;
  assert.equal(login.status, "done");
  const g = await post("/api/token", { tenant: TENANT, clientId: "cid", resource: "graph", grant: "refresh_token", refreshToken: "good-refresh" });
  const r = await post("/api/sharepoint/upload", Buffer.from("x"), up({ "x-token": g.body.access_token }));
  assert.equal(r.status, 200);
});

// ---- raw queries ------------------------------------------------------------------------------
const CURL_QUERY = `sharepointdocumentlocations?$select=sharepointdocumentlocationid,name,relativeurl,absoluteurl,_parentsiteorlocation_value&$filter=_regardingobjectid_value eq ${REGARDING}`;

test("dataverse query: the exact curl query runs and the real URL is echoed back", async () => {
  const r = await post("/api/dataverse/query", { orgUrl: MS, token: "dv-token", query: CURL_QUERY });
  assert.equal(r.status, 200);
  assert.equal(r.body.data.value.length, 2);
  assert.equal(r.body.url, `${MS}/api/data/v9.2/${CURL_QUERY}`);
  const q = new URLSearchParams(ms.dvCalls.at(-1).query);
  assert.equal(q.get("$filter"), `_regardingobjectid_value eq ${REGARDING}`);
  assert.equal(ms.dvCalls.at(-1).auth, "Bearer dv-token");
});
test("dataverse query: tolerates a leading /api/data/v9.2/ prefix or slash", async () => {
  for (const prefix of ["/api/data/v9.2/", "api/data/v9.2/", "/"]) {
    const r = await post("/api/dataverse/query", { orgUrl: MS, token: "dv-token", query: prefix + "WhoAmI" });
    assert.equal(r.status, 200, prefix);
    assert.equal(r.body.url, `${MS}/api/data/v9.2/WhoAmI`);
  }
});
test("dataverse query: Graph token gives the Dataverse 401, empty/full-URL/traversal queries are rejected without a call", async () => {
  const bad = await post("/api/dataverse/query", { orgUrl: MS, token: "graph-token", query: "WhoAmI" });
  assert.equal(bad.status, 401);
  assert.match(bad.body.error, /Authorization has been denied/);
  const n = ms.dvCalls.length;
  for (const q of ["", "   ", "https://evil.example.com/steal", "../../x", "a\\b"])
    assert.equal((await post("/api/dataverse/query", { orgUrl: MS, token: "dv-token", query: q })).status, 400, JSON.stringify(q));
  assert.equal((await post("/api/dataverse/query", { orgUrl: "https://evil.example.com", token: "dv-token", query: "WhoAmI" })).status, 400);
  assert.equal(ms.dvCalls.length, n);
});
test("graph query: site lookup, drives lookup, v1.0 prefix tolerated, wrong audience 401", async () => {
  const site = await post("/api/graph/query", { token: "graph-token", query: "sites/contoso.sharepoint.com:/sites/Sales" });
  assert.equal(site.status, 200);
  assert.equal(site.body.data.id, "site-sales");
  assert.equal(site.body.url, `${MS}/v1.0/sites/contoso.sharepoint.com:/sites/Sales`);
  const drives = await post("/api/graph/query", { token: "graph-token", query: "/v1.0/sites/contoso.sharepoint.com:/sites/Sales:/drives?$select=id,name,webUrl" });
  assert.equal(drives.status, 200);
  assert.deepEqual(drives.body.data.value.map((d) => d.name), ["Documents", "account"]);
  const wrong = await post("/api/graph/query", { token: "dv-token", query: "sites/contoso.sharepoint.com" });
  assert.equal(wrong.status, 401);
  assert.match(wrong.body.error, /Invalid audience/);
});
test("graph query: guards (missing token, empty, full URL) make no Graph call", async () => {
  const n = ms.graphCalls.length;
  assert.equal((await post("/api/graph/query", { token: "", query: "sites" })).status, 400);
  assert.equal((await post("/api/graph/query", { token: "graph-token", query: "" })).status, 400);
  assert.equal((await post("/api/graph/query", { token: "graph-token", query: "https://evil.example.com/x" })).status, 400);
  assert.equal(ms.graphCalls.length, n);
});

// ---- prefilled defaults ---------------------------------------------------------------------------
test("defaults: served from D365_DEFAULTS with profile fields", async () => {
  const d = await (await fetch(APP + "/api/defaults")).json();
  assert.equal(d.source, "defaults.json");
  assert.equal(d.profiles[0].name, "Fixture");
  assert.equal(d.profiles[0].regardingId, "r");
});
test("defaults: UI wires profiles and the two query boxes", async () => {
  const t = await (await fetch(APP + "/")).text();
  for (const id of ["profile", "dvQuery", "dvQueryBtn", "graphQuery", "graphQueryBtn", "regardingId"]) assert.match(t, new RegExp(`id="${id}"`), id);
  assert.match(t, /const FIELDS = \["resource", "tenant", "clientId", "clientSecret", "orgUrl", "regardingId", "folderUrl", "graphQuery"\]/);
  assert.doesNotMatch(t, /orgcontoso1/, "no hardcoded org in the UI");
});
test("safety: local defaults file holds no secrets and is git-ignored; example file ships as placeholders", () => {
  const fs = require("node:fs");
  const builtin = JSON.parse(fs.readFileSync(path.join(__dirname, "..", "defaults.builtin.json"), "utf8"));
  assert.ok(builtin.profiles.length >= 3);
  for (const p of builtin.profiles) {
    assert.equal(p.clientSecret, "", "built-in profiles must never carry a secret (it would ship inside the DMG)");
    assert.match(p.orgUrl, /^https:\/\/[a-z0-9-]+\.crm\d*\.dynamics\.com$/);
    assert.match(p.folderUrl, /^https:\/\/[a-z0-9-]+\.sharepoint\.com\//);
    assert.ok(["graph", "dataverse"].includes(p.resource));
  }
  assert.ok(JSON.parse(fs.readFileSync(path.join(__dirname, "..", "package.json"), "utf8")).build.files.includes("defaults.builtin.json"));
  const local = path.join(__dirname, "..", "defaults.local.json");
  if (fs.existsSync(local)) for (const p of JSON.parse(fs.readFileSync(local, "utf8")).profiles) assert.equal(p.clientSecret || "", "", "commit-safe: no secret in the repo folder");
  assert.match(fs.readFileSync(path.join(__dirname, "..", ".gitignore"), "utf8"), /^defaults\.local\.json$/m);
  const ex = JSON.parse(fs.readFileSync(path.join(__dirname, "..", "defaults.example.json"), "utf8"));
  assert.ok(ex.profiles.every((p) => !p.clientSecret && /^0{8}-/.test(p.tenant)));
  assert.ok(JSON.parse(fs.readFileSync(path.join(__dirname, "..", "package.json"), "utf8")).build.files.includes("defaults.example.json"));
});

test("device poll: confidential app needs the secret to redeem the code; tool sends it when provided", async () => {
  ms.devicePolls = 1; ms.deviceMode = "approve";
  const noSecret = (await post("/api/device/poll", { tenant: TENANT, clientId: "confidential", deviceCode: "dev123" })).body;
  assert.equal(noSecret.status, "error");
  assert.match(noSecret.error, /AADSTS7000218/);
  const ok = (await post("/api/device/poll", { tenant: TENANT, clientId: "confidential", clientSecret: "good-secret", deviceCode: "dev123" })).body;
  assert.equal(ok.status, "done");
  assert.equal(ms.tokenCalls.at(-1).client_secret, "good-secret");
  const pub = (await post("/api/device/poll", { tenant: TENANT, clientId: "cid", deviceCode: "dev123" })).body;
  assert.equal(pub.status, "done");
  assert.equal(ms.tokenCalls.at(-1).client_secret, undefined);
});

// ---- demo mode ---------------------------------------------------------------------------------------
function loadRedact() {
  const html = require("node:fs").readFileSync(path.join(__dirname, "..", "public", "index.html"), "utf8");
  const code = html.split("// ---- demo mode ----")[1].split("// ---- end demo mode ----")[0].replace(/\$\(/g, "(void 0&&$(");
  const sandbox = { document: { body: { classList: { toggle() {} } } }, localStorage: { setItem() {} }, $: () => ({}) };
  require("node:vm").runInNewContext(code.split("function setDemo")[0] + "\nthis.redact = redact;", sandbox);
  return sandbox.redact;
}
test("demo mode: UI has the toggle, banner, masked inputs and a hidable guide", async () => {
  const t = await (await fetch(APP + "/")).text();
  assert.match(t, /id="demoToggle"/);
  assert.match(t, /id="demoBanner"/);
  assert.match(t, /\.demo \.sensitive \{ -webkit-text-security: disc; \}/);
  assert.match(t, /\.demo #guide \{ display: none; \}/);
  assert.match(t, /<fieldset id="guide">/);
  for (const id of ["tenant", "clientId", "orgUrl", "refreshToken", "dvToken", "graphToken", "regardingId", "folderUrl", "dvQuery", "graphQuery"])
    assert.match(t, new RegExp(`class="sensitive" id="${id}"`), id);
});
test("demo mode: redact() hides tokens, GUIDs, org/SharePoint hosts and emails but keeps useful text", () => {
  const redact = loadRedact();
  const jwt = "eyJ0eXAiOiJKV1QiLCJhbGciOiJSUzI1NiJ9.eyJhdWQiOiJ4In0.c2lnbmF0dXJl";
  const out = redact(`Bearer ${jwt} user user@contoso.onmicrosoft.com`);
  assert.doesNotMatch(out, /eyJ/);
  assert.doesNotMatch(out, /user@contoso/);
  assert.match(out, /\[token hidden\]/);
  assert.equal(redact("tenant 11111111-2222-3333-4444-555555555555"), "tenant 11111111-\u2026");
  assert.equal(redact("https://orgcontoso1.crm5.dynamics.com/api/data/v9.2/WhoAmI"), "https://\u2022\u2022\u2022\u2022.crm5.dynamics.com/api/data/v9.2/WhoAmI");
  assert.equal(redact("https://contoso.sharepoint.com/sites/Sales/account/Contoso_ABC"), "https://\u2022\u2022\u2022\u2022.sharepoint.com/sites/Sales/account/Contoso_ABC");
  assert.equal(redact("AADSTS7000218: needs client_secret. Trace ID: 77777777-8888-9999-aaaa-bbbbbbbbbbbb"), "AADSTS7000218: needs client_secret. Trace ID: 77777777-\u2026");
  assert.equal(redact("contract 1.pdf uploaded to /Contoso_ABC"), "contract 1.pdf uploaded to /Contoso_ABC");
});

test("simulation banner: UI shows the banner text from defaults; demo mock file is fake-only", async () => {
  const t = await (await fetch(APP + "/")).text();
  assert.match(t, /id="simBanner"/);
  assert.match(t, /d\.banner/);
  const demo = JSON.parse(require("node:fs").readFileSync(path.join(__dirname, "..", "demo", "defaults.demo.json"), "utf8"));
  assert.match(demo.banner, /SIMULATION/);
  for (const p of demo.profiles) { assert.match(p.name, /SIMULATION/); assert.match(p.orgUrl, /^http:\/\/127\.0\.0\.1:/); assert.match(p.tenant, /^0{8}-/); }
});

test("root-site folder upload (tenant-style 'Shared Documents' on the root site) resolves to the root drive", async () => {
  const r = await post("/api/sharepoint/upload", Buffer.from("x"), up({ "x-folder-url": encodeURIComponent("https://contoso.sharepoint.com/Shared Documents/Dynamics Test") }));
  assert.equal(r.status, 200);
  assert.deepEqual([ms.puts.at(-1).drive, ms.puts.at(-1).itemPath], ["drv-root", "Dynamics Test/contract 1.pdf"]);
});
test("graph query: root-site drives path (sites/host/drives) is passed through unchanged", async () => {
  const r = await post("/api/graph/query", { token: "graph-token", query: "sites/contoso.sharepoint.com/drives?$select=id,name,webUrl" });
  assert.equal(r.body.url || r.body.error, r.status === 200 ? `${MS}/v1.0/sites/contoso.sharepoint.com/drives?$select=id,name,webUrl` : r.body.error);
  assert.ok(ms.graphCalls.some((c) => c.path.startsWith("/v1.0/sites/contoso.sharepoint.com/drives")));
});

test("busy port: a second server on the same port exits with a clear message, not a stack trace", async () => {
  const r = require("node:child_process").spawnSync(process.execPath, [path.join(__dirname, "..", "server.js")], { env: { ...process.env, PORT: String(APP_PORT) }, encoding: "utf8", timeout: 10000 });
  assert.equal(r.status, 1);
  assert.match(r.stderr, new RegExp(`Port ${APP_PORT} is already in use`));
  assert.doesNotMatch(r.stderr, /at Server\.setupListenHandle/);
});
test("electron main: handles a busy port (reuse same tool or show a dialog) instead of crashing", () => {
  const m = require("node:fs").readFileSync(path.join(__dirname, "..", "main.js"), "utf8");
  assert.match(m, /require\("\.\/server\.js"\)\.ready/);
  assert.match(m, /EADDRINUSE/);
  assert.match(m, /api\/defaults/);
  assert.match(m, /dialog\.showErrorBox\("Port in use"/);
});

test("app icon: own 1024px icon wired into the mac build (not the default Electron icon)", () => {
  const fs = require("node:fs");
  const png = fs.readFileSync(path.join(__dirname, "..", "build", "icon.png"));
  assert.equal(png.subarray(1, 4).toString(), "PNG");
  assert.deepEqual([png.readUInt32BE(16), png.readUInt32BE(20)], [1024, 1024]);
  const b = JSON.parse(fs.readFileSync(path.join(__dirname, "..", "package.json"), "utf8")).build;
  assert.equal(b.mac.icon, "build/icon.png");
});

// ---- profile check ---------------------------------------------------------------------------------------
const FOLDER = "https://contoso.sharepoint.com/sites/Sales/account/Contoso_ABC";
const check = async (o) => (await post("/api/check", { tenant: TENANT, clientId: "cid", orgUrl: MS, folderUrl: FOLDER, flow: "client_credentials", ...o })).body;
const byName = (r, name) => r.checks.find((c) => c.name === name);

test("check: no secret -> tenant/app/org/SharePoint pass, secret-dependent checks skipped, nothing sensitive sent", async () => {
  const before = ms.tokenCalls.length;
  const r = await check({});
  assert.equal(r.ok, true);
  assert.equal(byName(r, "Tenant").status, "pass");
  assert.match(byName(r, "Tenant").detail, new RegExp(TENANT));
  assert.equal(byName(r, "App registration").status, "pass");
  assert.equal(byName(r, "Dynamics org").status, "pass");
  assert.equal(byName(r, "SharePoint host").status, "pass");
  assert.equal(byName(r, "Token + Dataverse + SharePoint access").status, "skip");
  const sent = ms.tokenCalls.slice(before).map((c) => c.client_secret);
  assert.deepEqual(sent, ["check-only-invalid-secret"], "only the dummy probe secret may be sent");
});
test("check: app registration missing / expired secret / wrong secret / public client are told apart", async () => {
  const missing = await check({ clientId: "missing-app" });
  assert.equal(missing.ok, false);
  assert.match(byName(missing, "App registration").detail, /not found in this tenant/);
  const pub = await check({ clientId: "public-app" });
  assert.match(byName(pub, "App registration").detail, /public client/);
  const exp = await check({ clientId: "expired-secret", clientSecret: "x" });
  assert.match(byName(exp, "App registration + secret").detail, /EXPIRED/);
  const wrong = await check({ clientSecret: "wrong" });
  assert.equal(wrong.ok, false);
  assert.match(byName(wrong, "App registration + secret").detail, /secret is wrong.*Value, not the Secret ID/);
});
test("check: unknown tenant fails and app checks are skipped", async () => {
  const r = await check({ tenant: "99999999-0000-0000-0000-000000000000" });
  assert.equal(r.ok, false);
  assert.equal(byName(r, "Tenant").status, "fail");
  assert.equal(byName(r, "App registration").status, "skip");
  assert.equal((await check({ tenant: "bad tenant!" })).ok, false);
});
test("check: Dynamics org in another tenant, SharePoint in another tenant, bad URLs", async () => {
  ms.orgTenant = "99999999-aaaa-bbbb-cccc-dddddddddddd";
  const other = await check({});
  ms.orgTenant = TENANT;
  assert.match(byName(other, "Dynamics org").detail, /DIFFERENT tenant/);
  assert.match(byName(other, "SharePoint host").detail, /DIFFERENT tenant/);
  const badOrg = await check({ orgUrl: "https://evil.example.com" });
  assert.equal(byName(badOrg, "Dynamics org").status, "fail");
  const badSp = await check({ folderUrl: "https://evil.example.com/x" });
  assert.equal(byName(badSp, "SharePoint host").status, "fail");
  assert.equal(byName(await check({ folderUrl: "" }), "SharePoint host").status, "skip");
});
test("check: with a good secret, tokens + Application User + SharePoint library are verified; empty integration is a warning", async () => {
  ms.spSites = [];
  const r = await check({ clientSecret: "good-secret" });
  assert.equal(r.ok, true, JSON.stringify(r.checks.filter((c) => c.status === "fail")));
  for (const n of ["App registration + secret", "Graph token", "Dataverse token", "Dataverse access (Application User)", "SharePoint access + library"]) assert.equal(byName(r, n).status, "pass", n);
  assert.match(byName(r, "SharePoint access + library").detail, /library "account"/);
  const integ = byName(r, "Dynamics SharePoint integration");
  assert.equal(integ.status, "warn");
  assert.match(integ.detail, /no SharePoint Sites configured/);
  ms.spSites = [{ name: "Root", absoluteurl: "https://contoso.sharepoint.com" }];
  assert.equal(byName(await check({ clientSecret: "good-secret" }), "Dynamics SharePoint integration").status, "pass");
  ms.spSites = [];
});
test("check: valid secret but no Application User -> clear Dataverse failure with the fix", async () => {
  const r = await check({ clientId: "no-appuser", clientSecret: "good-secret" });
  assert.equal(r.ok, false);
  assert.equal(byName(r, "Dataverse token").status, "pass");
  const a = byName(r, "Dataverse access (Application User)");
  assert.equal(a.status, "fail");
  assert.match(a.detail, /Application User/);
});
test("check: device flow profile — warns without a secret (cannot be proven), passes with it, fails when Microsoft demands one", async () => {
  ms.devicePolls = 0; ms.deviceMode = "approve";
  const ok = await check({ flow: "device" });
  // Microsoft answers "pending" before enforcing client auth, so without a secret this can only be a warning
  assert.equal(byName(ok, "Device code login").status, "warn");
  assert.match(byName(ok, "Device code login").detail, /AADSTS7000218/);
  assert.equal(ok.ok, true, "a warning must not fail the profile");
  assert.equal(byName(ok, "Token + Dataverse + SharePoint access"), undefined, "client-credentials checks are not run for device profiles");
  ms.devicePolls = 0;
  const conf = await check({ flow: "device", clientId: "confidential" });
  const d = byName(conf, "Device code login");
  assert.equal(d.status, "fail");
  assert.match(d.detail, /Allow public client flows/);
  ms.devicePolls = 0;
  ms.devicePolls = 0;
  const withSecret = await check({ flow: "device", clientId: "confidential", clientSecret: "good-secret" });
  assert.equal(byName(withSecret, "Device code login").status, "pass");
  assert.match(byName(withSecret, "Device code login").detail, /only the sign-in is left/);
  const noStart = await check({ flow: "device", clientId: "public-off" });
  assert.equal(byName(noStart, "Device code start").status, "fail");
});
test("check: UI has the buttons and every built-in profile declares its flow", async () => {
  const t = await (await fetch(APP + "/")).text();
  assert.match(t, /id="checkBtn"/);
  assert.match(t, /id="checkAllBtn"/);
  const b = JSON.parse(require("node:fs").readFileSync(path.join(__dirname, "..", "defaults.builtin.json"), "utf8"));
  assert.deepEqual(b.profiles.map((p) => p.flow), ["client_credentials", "client_credentials", "device"]);
});

test("secret helper: button deep-links to the app's Certificates & secrets page; Electron opens it in the default browser", async () => {
  const html = await (await fetch(APP + "/")).text();
  assert.match(html, /id="secretLinkBtn"/);
  assert.match(html, /Get client secret in Entra/);
  assert.match(html, /only once<\/b>, when the secret is created/);
  // run the page's own URL builder
  const fn = /function entraSecretsUrl[\s\S]*?\n}\n/.exec(html)[0];
  const entraSecretsUrl = new Function(fn + "; return entraSecretsUrl;")();
  const T = "11111111-2222-3333-4444-555555555555", C = "66666666-7777-8888-9999-000000000000";
  assert.equal(entraSecretsUrl(T, C), `https://entra.microsoft.com/${T}/#view/Microsoft_AAD_RegisteredApps/ApplicationMenuBlade/~/Credentials/appId/${C}/isMSAApp~/false`);
  assert.match(entraSecretsUrl("contoso.onmicrosoft.com", C), /^https:\/\/entra\.microsoft\.com\/contoso\.onmicrosoft\.com\/#view\/.*\/Credentials\/appId\//);
  assert.match(entraSecretsUrl(T, ""), /ApplicationsListBlade/, "no client ID: app list");
  assert.match(entraSecretsUrl(T, "x/../../evil"), /ApplicationsListBlade/, "a non-GUID client ID never goes into the URL");
  assert.doesNotMatch(entraSecretsUrl("evil.com/@x", C), /evil\.com\/@x/);
  const m = require("node:fs").readFileSync(path.join(__dirname, "..", "main.js"), "utf8");
  assert.match(m, /setWindowOpenHandler/);
  assert.match(m, /shell\.openExternal/);
});
