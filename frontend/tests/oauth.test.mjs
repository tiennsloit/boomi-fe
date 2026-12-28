// oauth.ts: the requests that check a connection's OAuth settings, and the
// test uploads.

import { test, beforeEach } from "node:test";
import assert from "node:assert/strict";
import { loadApp } from "./helpers.mjs";

let app;
beforeEach(() => {
  app = loadApp();
  app.state.currentUser = { mail: "user@acme-ABC123.XYZ789" };
});

const decodeJsonBody = (request) => JSON.parse(Buffer.from(request.body, "base64").toString("utf8"));

test("the client-credentials probe sends the id and secret form-encoded", () => {
  const request = app.oauth.buildClientCredentialsProbeRequest("https://login.example.com/token", "id&1", "se cret=");
  assert.equal(request.method, "POST");
  assert.equal(request.url, "https://login.example.com/token");
  assert.equal(request.contentType, "application/x-www-form-urlencoded");
  assert.equal(request.body, "grant_type=client_credentials&client_id=id%261&client_secret=se%20cret%3D");
});

test("the authorize probe asks what Boomi's own login would ask", () => {
  const request = app.oauth.buildAuthorizeProbeRequest("https://login.example.com/authorize", "client 1");
  const url = new URL(request.url);
  assert.equal(request.method, "GET");
  assert.equal(url.origin + url.pathname, "https://login.example.com/authorize");
  assert.equal(url.searchParams.get("response_type"), "code");
  assert.equal(url.searchParams.get("client_id"), "client 1");
  assert.equal(url.searchParams.get("redirect_uri"), "https://platform.boomi.com/account/acme-ABC123/oauth2/callback");
  assert.equal(url.searchParams.get("code_challenge_method"), "S256");
  assert.equal(url.searchParams.get("code_challenge"), app.oauth.AUTHORIZE_PROBE_CODE_CHALLENGE);
});

test("the authorize probe keeps parameters the URL already has", () => {
  const request = app.oauth.buildAuthorizeProbeRequest("https://login.example.com/authorize?prompt=login", "c1");
  assert.ok(request.url.startsWith("https://login.example.com/authorize?prompt=login&response_type=code"));
});

test("readAuthorizeProbeError finds the error code in a query string, a link or JSON", () => {
  assert.equal(app.oauth.readAuthorizeProbeError("error=redirect_uri_mismatch&error_description=x"), "redirect_uri_mismatch");
  assert.equal(app.oauth.readAuthorizeProbeError('<a href="/page?error=invalid_client_id&x=1">'), "invalid_client_id");
  assert.equal(app.oauth.readAuthorizeProbeError({ body: "see ?error=access_denied" }), "access_denied");
  assert.equal(app.oauth.readAuthorizeProbeError("<html>login page</html>"), "");
  assert.equal(app.oauth.readAuthorizeProbeError("oauth_error=nope"), "", "part of a longer word does not count");
});

test("describeAuthorizeProbeError tells the user what to fix", () => {
  assert.equal(
    app.oauth.describeAuthorizeProbeError("redirect_uri_mismatch"),
    "redirect_uri_mismatch: add https://platform.boomi.com/account/acme-ABC123/oauth2/callback to the app's Callback URL list."
  );
  assert.match(app.oauth.describeAuthorizeProbeError("invalid_client_id"), /^invalid_client_id: this org has no app with that client ID/);
  assert.equal(app.oauth.describeAuthorizeProbeError("something_else"), "the authorize endpoint rejected the request (something_else).");
});

test("the access-token probe calls userinfo on the connection's host", () => {
  const request = app.oauth.buildAccessTokenProbeRequest("https://example.my.salesforce.com///", "tok-1");
  assert.equal(request.url, "https://example.my.salesforce.com/services/oauth2/userinfo");
  assert.equal(request.method, "GET");
  assert.equal(request.headers.Authorization, "Bearer tok-1");
});

test("generic Salesforce login URLs are moved to the org's My Domain host", () => {
  const myDomain = "https://acme.my.salesforce.com/services/data/v60.0/sobjects/ContentVersion";
  assert.equal(
    app.oauth.resolveProviderOAuthUrl("https://login.salesforce.com/services/oauth2/token", myDomain),
    "https://acme.my.salesforce.com/services/oauth2/token"
  );
  assert.equal(
    app.oauth.resolveProviderOAuthUrl("https://test.salesforce.com/services/oauth2/authorize?x=1", myDomain),
    "https://acme.my.salesforce.com/services/oauth2/authorize?x=1"
  );
});

test("other OAuth URLs are left as configured", () => {
  const myDomain = "https://acme.my.salesforce.com/services";
  assert.equal(
    app.oauth.resolveProviderOAuthUrl("https://login.microsoftonline.com/tenant/oauth2/v2.0/token", myDomain),
    "https://login.microsoftonline.com/tenant/oauth2/v2.0/token"
  );
  assert.equal(
    app.oauth.resolveProviderOAuthUrl("https://login.salesforce.com/services/oauth2/token", "https://na1.salesforce.com/services"),
    "https://login.salesforce.com/services/oauth2/token",
    "a connection that is not on a My Domain host changes nothing"
  );
});

test("extractAccessToken reads the token, the instance and the refresh token", () => {
  assert.deepEqual(app.oauth.extractAccessToken('{"access_token":"a","instance_url":"https://x","refresh_token":"r"}'), {
    accessToken: "a",
    instanceUrl: "https://x",
    refreshToken: "r"
  });
  assert.deepEqual(app.oauth.extractAccessToken({ access_token: "a" }), { accessToken: "a", instanceUrl: "", refreshToken: "" });
});

test("extractAccessToken reports the provider's reason when there is no token", () => {
  assert.throws(() => app.oauth.extractAccessToken({ error: "invalid_grant", error_description: "expired authorization code" }), {
    message: "Token request rejected: invalid_grant — expired authorization code"
  });
  assert.throws(() => app.oauth.extractAccessToken({ error: "invalid_client" }), { message: "Token request rejected: invalid_client" });
  assert.throws(() => app.oauth.extractAccessToken({}), { message: "No access_token in the token response." });
  assert.throws(() => app.oauth.extractAccessToken("<html/>"), { message: "No access_token in the token response." });
});

test("isTokenRefusedReply recognises a refused token, but not a gateway 401", () => {
  for (const text of ["INVALID_SESSION_ID", "Session expired or invalid", '{"error":"invalid_grant"}', "expired access/refresh token", "Token rejected (expired or invalid)"]) {
    assert.equal(app.oauth.isTokenRefusedReply(text), true, text);
  }
  assert.equal(app.oauth.isTokenRefusedReply("401 Unauthorized"), false);
  assert.equal(app.oauth.isTokenRefusedReply("Upload failed: file too large"), false);
});

test("a test upload through the gateway needs the gateway login first", () => {
  assert.throws(() => app.oauth.buildTestUploadRequest("https://gw/x", "QUJD", {}), /Open the User tab first/);
});

test("a test upload through the gateway sends the file and only the headers that have a value", () => {
  app.state.currentBoomiUsername = "user@acme";
  app.state.currentBoomiToken = "tok";
  const request = app.oauth.buildTestUploadRequest("https://gw.example.com/ws/rest/acme/upload", "QUJD", { fileName: "scan.pdf", parentId: "" });
  assert.equal(request.method, "POST");
  assert.equal(request.body, "QUJD");
  assert.equal(request.bodyEncoding, "base64");
  assert.equal(request.contentType, "application/pdf");
  assert.equal(request.waitSeconds, 120);
  assert.equal(atob(request.headers.Authorization.replace(/^Basic /, "")), "user@acme:tok");
  assert.equal(request.headers["X-WSS-fileName"], "scan.pdf");
  assert.ok(!("X-WSS-parentId" in request.headers), "an empty header would hide the connection's default");
  assert.ok(!("Content-Type" in request.headers), "the content type is sent once, through contentType");
});

test("a direct upload to another endpoint sends the raw file with the Bearer token", () => {
  const request = app.oauth.buildOAuthTestUploadRequest("https://api.example.com/files", "QUJD", "tok-1", "scan.pdf", "001A");
  assert.equal(request.body, "QUJD");
  assert.equal(request.contentType, "application/pdf");
  assert.equal(request.headers.Authorization, "Bearer tok-1");
  assert.ok(!("Content-Type" in request.headers));
});

test("a direct upload to Salesforce Files wraps the file in a ContentVersion record", () => {
  const request = app.oauth.buildOAuthTestUploadRequest(
    "https://acme.my.salesforce.com/services/data/v60.0/sobjects/ContentVersion?x=1",
    "QUJD",
    "tok-1",
    "scan.final.pdf",
    "001A"
  );
  assert.equal(request.contentType, "application/json");
  assert.equal(request.bodyEncoding, "base64");
  assert.deepEqual(decodeJsonBody(request), { Title: "scan.final", PathOnClient: "scan.final.pdf", VersionData: "QUJD", FirstPublishLocationId: "001A" });
});

test("without a record id the Salesforce File is not attached to anything", () => {
  const request = app.oauth.buildOAuthTestUploadRequest("https://x/services/data/v60.0/sobjects/ContentVersion/", "QUJD", "tok-1", "scan.pdf", "");
  assert.deepEqual(decodeJsonBody(request), { Title: "scan", PathOnClient: "scan.pdf", VersionData: "QUJD" });
});

test("a direct upload to Salesforce Attachments uses the Attachment record shape", () => {
  const request = app.oauth.buildOAuthTestUploadRequest("https://x/services/data/v60.0/sobjects/attachment", "QUJD", "tok-1", "scan.pdf", "001A");
  assert.equal(request.contentType, "application/json");
  assert.deepEqual(decodeJsonBody(request), { ParentId: "001A", Name: "scan.pdf", Body: "QUJD", ContentType: "application/pdf" });
});

test("file names with non-ASCII characters survive the encoding", () => {
  const request = app.oauth.buildOAuthTestUploadRequest("https://x/sobjects/ContentVersion", "QUJD", "t", "スキャン.pdf", "");
  assert.equal(decodeJsonBody(request).PathOnClient, "スキャン.pdf");
});

test("no proxy is used on a device; on localhost only when one is configured", () => {
  assert.equal(app.oauth.buildAccessTokenProbeRequest("https://x", "t").enableProxy, false);
  const local = loadApp({ hostname: "localhost" });
  assert.equal(local.oauth.buildAccessTokenProbeRequest("https://x", "t").enableProxy, false, "no VITE_CORPORATE_PROXY_URL in the test values");
});
