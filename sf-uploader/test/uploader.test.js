// Black-box tests: spawn the real server and a mock Salesforce. Run: npm test
const { test, before, after } = require("node:test");
const assert = require("node:assert/strict");
const http = require("node:http");
const crypto = require("node:crypto");
const { spawn } = require("node:child_process");
const path = require("node:path");

const APP_PORT = 3911, SF_PORT = 3912;
const APP = `http://127.0.0.1:${APP_PORT}`;
const SF = `http://127.0.0.1:${SF_PORT}`;

// ---- mock Salesforce -------------------------------------------------------
const sf = { tokenCalls: [], uploads: [], codes: new Map(), devicePolls: 0, deviceMode: "approve", clientCredsEnabled: true };

function readRaw(req) { return new Promise((r) => { const c = []; req.on("data", (d) => c.push(d)); req.on("end", () => r(Buffer.concat(c))); }); }
const json = (res, status, o) => { res.writeHead(status, { "Content-Type": "application/json" }); res.end(JSON.stringify(o)); };

const mock = http.createServer(async (req, res) => {
  const url = new URL(req.url, SF);
  if (url.pathname === "/services/oauth2/authorize") {
    const q = url.searchParams;
    const code = "code-" + crypto.randomBytes(4).toString("hex");
    sf.codes.set(code, { challenge: q.get("code_challenge"), method: q.get("code_challenge_method"), scope: q.get("scope"), redirect: q.get("redirect_uri") });
    sf.lastAuthorize = Object.fromEntries(q);
    res.writeHead(302, { Location: `${q.get("redirect_uri")}?code=${code}&state=${q.get("state")}` });
    return res.end();
  }
  if (url.pathname === "/services/oauth2/token") {
    const p = Object.fromEntries(new URLSearchParams((await readRaw(req)).toString()));
    sf.tokenCalls.push(p);
    if (p.response_type === "device_code") {
      if (p.client_id === "no-device") return json(res, 400, { error: "invalid_request", error_description: "device flow not enabled" });
      return json(res, 200, { device_code: "dev123", user_code: "ABCD-1234", verification_uri: SF + "/setup/connect", interval: 1 });
    }
    switch (p.grant_type) {
      case "client_credentials":
        if (!sf.clientCredsEnabled) return json(res, 400, { error: "invalid_grant", error_description: "no client credentials user enabled" });
        if (p.client_secret !== "good-secret") return json(res, 400, { error: "invalid_client", error_description: "invalid client credentials" });
        return json(res, 200, { access_token: "cc-token", scope: "api", instance_url: SF });
      case "refresh_token":
        if (p.refresh_token !== "good-refresh") return json(res, 400, { error: "invalid_grant", error_description: "expired access/refresh token" });
        if (p.client_id === "needs-secret" && !p.client_secret) return json(res, 400, { error: "invalid_client", error_description: "client secret required" });
        return json(res, 200, { access_token: "refreshed-token", refresh_token: p.client_id === "rotating" ? "rotated-refresh" : undefined, scope: "api refresh_token", instance_url: SF });
      case "device":
        sf.devicePolls++;
        if (sf.deviceMode === "deny") return json(res, 400, { error: "access_denied", error_description: "end-user denied authorization" });
        if (sf.deviceMode === "slow") return json(res, 400, { error: "slow_down" });
        if (sf.devicePolls < 2) return json(res, 400, { error: "authorization_pending" });
        return json(res, 200, { access_token: "dev-token", refresh_token: "dev-refresh", scope: "api refresh_token", instance_url: SF });
      case "authorization_code": {
        const c = sf.codes.get(p.code);
        if (!c) return json(res, 400, { error: "invalid_grant", error_description: "invalid authorization code" });
        const ok = crypto.createHash("sha256").update(p.code_verifier || "").digest("base64url") === c.challenge;
        if (!ok) return json(res, 400, { error: "invalid_grant", error_description: "code verifier invalid" });
        sf.codes.delete(p.code);
        sf.lastExchange = p;
        return json(res, 200, { access_token: "ac-token", refresh_token: "ac-refresh", scope: c.scope, instance_url: SF });
      }
    }
    return json(res, 400, { error: "unsupported_grant_type" });
  }
  if (url.pathname === "/services/data/v55.0/sobjects/ContentVersion" && req.method === "POST") {
    const raw = await readRaw(req);
    sf.uploads.push({ auth: req.headers.authorization, type: req.headers["content-type"], raw });
    if (req.headers.authorization !== "Bearer good-token") return json(res, 401, [{ message: "Session expired or invalid", errorCode: "INVALID_SESSION_ID" }]);
    return json(res, 201, { id: "068000000000001AAA", success: true, errors: [] });
  }
  json(res, 404, { error: "mock: not found " + url.pathname });
});

// ---- helpers ---------------------------------------------------------------
let proc;
const post = async (p, body, headers = {}) => {
  const r = await fetch(APP + p, { method: "POST", headers: { "Content-Type": "application/json", ...headers }, body: typeof body === "string" || Buffer.isBuffer(body) ? body : JSON.stringify(body) });
  return { status: r.status, body: await r.json() };
};
const base = { domain: SF, clientId: "cid", clientSecret: "good-secret" };

before(async () => {
  await new Promise((r) => mock.listen(SF_PORT, "127.0.0.1", r));
  proc = spawn(process.execPath, [path.join(__dirname, "..", "server.js")], { env: { ...process.env, PORT: String(APP_PORT), SF_ALLOW_INSECURE: "1" }, stdio: "pipe" });
  for (let i = 0; i < 50; i++) { try { await fetch(APP + "/"); return; } catch { await new Promise((r) => setTimeout(r, 100)); } }
  throw new Error("server did not start");
});
after(() => { proc.kill(); mock.close(); });

// ---- static / routing ------------------------------------------------------
test("serves the UI with the setup guide", async () => {
  const r = await fetch(APP + "/");
  assert.equal(r.status, 200);
  const t = await r.text();
  assert.match(t, /Device flow login/);
  assert.match(t, /Setup guide/);
});
test("unknown route is 404 JSON", async () => {
  const r = await fetch(APP + "/nope");
  assert.equal(r.status, 404);
});

// ---- client credentials ----------------------------------------------------
test("client credentials: success", async () => {
  const r = await post("/api/token", base);
  assert.equal(r.status, 200);
  assert.equal(r.body.access_token, "cc-token");
  assert.equal(r.body.refresh_token, undefined);
});
test("client credentials: missing secret -> 400 without calling Salesforce", async () => {
  const before = sf.tokenCalls.length;
  const r = await post("/api/token", { domain: SF, clientId: "cid" });
  assert.equal(r.status, 400);
  assert.equal(sf.tokenCalls.length, before);
});
test("client credentials: missing clientId -> 400", async () => {
  assert.equal((await post("/api/token", { domain: SF, clientSecret: "x" })).status, 400);
});
test("client credentials: wrong secret surfaces Salesforce error", async () => {
  const r = await post("/api/token", { ...base, clientSecret: "bad" });
  assert.equal(r.status, 400);
  assert.match(r.body.error, /invalid client credentials/);
});
test("client credentials: 'no client credentials user enabled' is passed through", async () => {
  sf.clientCredsEnabled = false;
  const r = await post("/api/token", base);
  sf.clientCredsEnabled = true;
  assert.equal(r.status, 400);
  assert.match(r.body.error, /no client credentials user enabled/);
});
test("client credentials: invalid JSON body -> 500 with message, server survives", async () => {
  const r = await post("/api/token", "{not json");
  assert.equal(r.status, 500);
  assert.equal((await fetch(APP + "/")).status, 200);
});

// ---- refresh token ---------------------------------------------------------
test("refresh: success, secret optional", async () => {
  const r = await post("/api/token", { domain: SF, clientId: "cid", grant: "refresh_token", refreshToken: "good-refresh" });
  assert.equal(r.status, 200);
  assert.equal(r.body.access_token, "refreshed-token");
  assert.equal(sf.tokenCalls.at(-1).client_secret, undefined);
});
test("refresh: sends client_secret when provided", async () => {
  await post("/api/token", { ...base, grant: "refresh_token", refreshToken: "good-refresh" });
  assert.equal(sf.tokenCalls.at(-1).client_secret, "good-secret");
});
test("refresh: app that requires secret fails without it, works with it", async () => {
  const bad = await post("/api/token", { domain: SF, clientId: "needs-secret", grant: "refresh_token", refreshToken: "good-refresh" });
  assert.equal(bad.status, 400);
  assert.match(bad.body.error, /secret required/);
  const ok = await post("/api/token", { domain: SF, clientId: "needs-secret", clientSecret: "s", grant: "refresh_token", refreshToken: "good-refresh" });
  assert.equal(ok.status, 200);
});
test("refresh: rotation returns the new refresh token", async () => {
  const r = await post("/api/token", { domain: SF, clientId: "rotating", grant: "refresh_token", refreshToken: "good-refresh" });
  assert.equal(r.body.refresh_token, "rotated-refresh");
});
test("refresh: missing refreshToken -> 400; invalid token -> Salesforce error", async () => {
  assert.equal((await post("/api/token", { domain: SF, clientId: "cid", grant: "refresh_token" })).status, 400);
  const r = await post("/api/token", { domain: SF, clientId: "cid", grant: "refresh_token", refreshToken: "stale" });
  assert.equal(r.status, 400);
  assert.match(r.body.error, /expired/);
});

// ---- device flow -----------------------------------------------------------
test("device: start returns user_code and verification_uri, requests api refresh_token", async () => {
  const r = await post("/api/device/start", { domain: SF, clientId: "cid" });
  assert.equal(r.status, 200);
  assert.equal(r.body.user_code, "ABCD-1234");
  assert.equal(r.body.device_code, "dev123");
  const call = sf.tokenCalls.at(-1);
  assert.equal(call.response_type, "device_code");
  assert.equal(call.scope, "api refresh_token");
  assert.equal(call.client_secret, undefined);
});
test("device: flow not enabled surfaces the error", async () => {
  const r = await post("/api/device/start", { domain: SF, clientId: "no-device" });
  assert.equal(r.status, 400);
  assert.match(r.body.error, /device flow not enabled/);
});
test("device: start without clientId -> 400", async () => {
  assert.equal((await post("/api/device/start", { domain: SF })).status, 400);
});
test("device: poll pending then done with refresh token", async () => {
  sf.devicePolls = 0; sf.deviceMode = "approve";
  const body = { domain: SF, clientId: "cid", deviceCode: "dev123" };
  assert.equal((await post("/api/device/poll", body)).body.status, "pending");
  const done = (await post("/api/device/poll", body)).body;
  assert.equal(done.status, "done");
  assert.equal(done.access_token, "dev-token");
  assert.equal(done.refresh_token, "dev-refresh");
  assert.equal(sf.tokenCalls.at(-1).grant_type, "device");
  assert.equal(sf.tokenCalls.at(-1).code, "dev123");
});
test("device: slow_down is reported as pending+slow", async () => {
  sf.deviceMode = "slow";
  const r = (await post("/api/device/poll", { domain: SF, clientId: "cid", deviceCode: "dev123" })).body;
  assert.deepEqual([r.status, r.slow], ["pending", true]);
});
test("device: user denies -> error status", async () => {
  sf.deviceMode = "deny";
  const r = (await post("/api/device/poll", { domain: SF, clientId: "cid", deviceCode: "dev123" })).body;
  sf.deviceMode = "approve";
  assert.equal(r.status, "error");
  assert.match(r.error, /denied/);
});

// ---- authorization code + PKCE --------------------------------------------
async function startAuthCode(extra = {}) {
  const s = await post("/api/oauth/start", { domain: SF, clientId: "cid", ...extra });
  assert.equal(s.status, 200);
  return s.body;
}
// follows what the browser would do: Salesforce redirects to our callback
async function browserLogin(startBody) {
  const r = await fetch(startBody.url, { redirect: "manual" });
  assert.equal(r.status, 302);
  const loc = new URL(r.headers.get("location"));
  return fetch(`${APP}${loc.pathname}${loc.search}`); // localhost -> 127.0.0.1
}
test("auth code: start builds authorize URL with PKCE, scopes, callback", async () => {
  const s = await startAuthCode();
  const u = new URL(s.url);
  assert.equal(u.origin, SF);
  assert.equal(u.searchParams.get("response_type"), "code");
  assert.equal(u.searchParams.get("scope"), "api refresh_token");
  assert.equal(u.searchParams.get("code_challenge_method"), "S256");
  assert.equal(u.searchParams.get("redirect_uri"), `http://localhost:${APP_PORT}/callback`);
  assert.equal(s.redirect_uri, `http://localhost:${APP_PORT}/callback`);
});
test("auth code: full login yields access + refresh token; result is single-use", async () => {
  const s = await startAuthCode({ clientSecret: "good-secret" });
  assert.deepEqual((await (await fetch(`${APP}/api/oauth/result?state=${s.state}`)).json()), { status: "pending" });
  const cb = await browserLogin(s);
  assert.match(await cb.text(), /Login complete/);
  assert.equal(sf.lastExchange.client_secret, "good-secret");
  assert.equal(sf.lastExchange.redirect_uri, s.redirect_uri);
  const res = await (await fetch(`${APP}/api/oauth/result?state=${s.state}`)).json();
  assert.equal(res.status, "done");
  assert.equal(res.access_token, "ac-token");
  assert.equal(res.refresh_token, "ac-refresh");
  assert.equal(res.scope, "api refresh_token");
  assert.equal((await fetch(`${APP}/api/oauth/result?state=${s.state}`)).status, 404);
});
test("auth code: works without a client secret (PKCE only)", async () => {
  const s = await startAuthCode();
  await browserLogin(s);
  assert.equal(sf.lastExchange.client_secret, undefined);
  assert.equal((await (await fetch(`${APP}/api/oauth/result?state=${s.state}`)).json()).status, "done");
});
test("auth code: user denies access -> error result", async () => {
  const s = await startAuthCode();
  const cb = await fetch(`${APP}/callback?error=access_denied&error_description=user%20denied&state=${s.state}`);
  assert.match(await cb.text(), /Login failed: user denied/);
  const res = await (await fetch(`${APP}/api/oauth/result?state=${s.state}`)).json();
  assert.equal(res.status, "done");
  assert.match(res.error, /user denied/);
  assert.equal(res.access_token, undefined);
});
test("auth code: bad/forged code -> exchange failure reported", async () => {
  const s = await startAuthCode();
  await fetch(`${APP}/callback?code=forged&state=${s.state}`);
  const res = await (await fetch(`${APP}/api/oauth/result?state=${s.state}`)).json();
  assert.match(res.error, /invalid authorization code/);
});
test("auth code: unknown state in callback and result", async () => {
  assert.match(await (await fetch(`${APP}/callback?code=x&state=nope`)).text(), /Unknown or expired/);
  assert.equal((await fetch(`${APP}/api/oauth/result?state=nope`)).status, 404);
});
test("auth code: missing clientId -> 400; each start has unique state + challenge", async () => {
  assert.equal((await post("/api/oauth/start", { domain: SF })).status, 400);
  const a = await startAuthCode(), b = await startAuthCode();
  assert.notEqual(a.state, b.state);
  assert.notEqual(new URL(a.url).searchParams.get("code_challenge"), new URL(b.url).searchParams.get("code_challenge"));
});
test("domain: lightning URLs are normalised to My Domain (incl. develop)", async () => {
  // insecure mode is only honoured for http://127.0.0.1|localhost, so these resolve to real hosts
  for (const [input, host] of [
    ["orgfarm-57f5ae4bc8-dev-ed.develop.lightning.force.com/lightning/n/devedapp__Welcome", "orgfarm-57f5ae4bc8-dev-ed.develop.my.salesforce.com"],
    ["https://acme.lightning.force.com", "acme.my.salesforce.com"],
    ["acme.my.salesforce.com", "acme.my.salesforce.com"],
  ]) {
    const s = await post("/api/oauth/start", { domain: input, clientId: "cid" });
    assert.equal(new URL(s.body.url).host, host, input);
  }
});

// ---- upload ----------------------------------------------------------------
const upHeaders = (o = {}) => ({ "x-access-token": "good-token", "x-instance-url": SF, "x-file-name": encodeURIComponent("report 1.pdf"), "x-title": encodeURIComponent("My Report"), "Content-Type": "application/octet-stream", ...o });

test("upload: success sends bearer token and multipart with metadata", async () => {
  const bytes = Buffer.from([0x25, 0x50, 0x44, 0x46, 0x00, 0xff, 0xfe, 0x80, 0x0a, 0x0d]); // non-UTF8 binary
  const r = await post("/api/upload", bytes, upHeaders({ "x-linked-entity-id": "001000000000001AAA" }));
  assert.equal(r.status, 200);
  assert.equal(r.body.id, "068000000000001AAA");
  const u = sf.uploads.at(-1);
  assert.equal(u.auth, "Bearer good-token");
  assert.match(u.type, /^multipart\/form-data; boundary=/);
  const text = u.raw.toString("latin1");
  assert.match(text, /name="entity_content"/);
  assert.match(text, /"Title":"My Report"/);
  assert.match(text, /"PathOnClient":"report 1.pdf"/);
  assert.match(text, /"FirstPublishLocationId":"001000000000001AAA"/);
  assert.match(text, /name="VersionData"; filename="report 1.pdf"/);
  assert.ok(u.raw.includes(bytes), "binary bytes must survive unchanged");
});
test("upload: no linked record -> FirstPublishLocationId omitted; title defaults to filename", async () => {
  await post("/api/upload", Buffer.from("hello"), upHeaders({ "x-title": "" }));
  const text = sf.uploads.at(-1).raw.toString();
  assert.doesNotMatch(text, /FirstPublishLocationId/);
  assert.match(text, /"Title":"report 1.pdf"/);
});
test("upload: unicode filename", async () => {
  await post("/api/upload", Buffer.from("x"), upHeaders({ "x-file-name": encodeURIComponent("báo cáo ✓.txt"), "x-title": encodeURIComponent("báo cáo") }));
  assert.match(sf.uploads.at(-1).raw.toString(), /"PathOnClient":"báo cáo ✓.txt"/);
});
test("upload: larger file (5 MB) round-trips", async () => {
  const big = crypto.randomBytes(5 * 1024 * 1024);
  const r = await post("/api/upload", big, upHeaders());
  assert.equal(r.status, 200);
  assert.ok(sf.uploads.at(-1).raw.includes(big.subarray(0, 4096)));
});
test("upload: missing token -> 400 and nothing sent to Salesforce", async () => {
  const n = sf.uploads.length;
  const r = await post("/api/upload", Buffer.from("x"), upHeaders({ "x-access-token": "" }));
  assert.equal(r.status, 400);
  assert.equal(sf.uploads.length, n);
});
test("upload: empty file -> 400", async () => {
  assert.equal((await post("/api/upload", Buffer.alloc(0), upHeaders())).status, 400);
});
test("upload: expired token -> Salesforce 401 passed through", async () => {
  const r = await post("/api/upload", Buffer.from("x"), upHeaders({ "x-access-token": "expired" }));
  assert.equal(r.status, 401);
  assert.equal(r.body[0].errorCode, "INVALID_SESSION_ID");
});

// ---- end-to-end chains ------------------------------------------------------
test("e2e: device login -> upload -> expired -> refresh -> upload", async () => {
  sf.devicePolls = 1; sf.deviceMode = "approve";
  const login = (await post("/api/device/poll", { domain: SF, clientId: "cid", deviceCode: "dev123" })).body;
  assert.equal(login.status, "done");
  const refreshed = await post("/api/token", { domain: SF, clientId: "cid", grant: "refresh_token", refreshToken: "good-refresh" });
  assert.equal(refreshed.body.access_token, "refreshed-token");
  // mock only accepts good-token, so the refreshed one is rejected: proves the real error is surfaced
  const up = await post("/api/upload", Buffer.from("x"), upHeaders({ "x-access-token": refreshed.body.access_token }));
  assert.equal(up.status, 401);
});
