// OAuth checks that need no screen: the requests that probe a connection's
// token URL, authorization URL and access token, and reading their replies.
// (The device login flow itself is still in index.ts.) Moved out of index.ts unchanged.

import type { BoomiSendRequest } from "./types";
import { enableProxy } from "./boomi-api";
import { buildApiGatewayAuthHeader, getBoomiOAuthCallbackUrl } from "./boomi-requests";
import { deepParse } from "./util";
import { TEST_UPLOAD_CONTENT_TYPE } from "./upload-results";

export const NO_OAUTH_CONNECTOR_LABEL = "No Oauth2 Connector";

// Test upload against an OAuth2 connection's own URL (the httpSettings url
// the fields were loaded from) with a Bearer token — the Test Connection
// block shows this after a successful Login. Distinct from
// buildTestUploadRequest, which posts to the Boomi gateway with Basic auth.
export function buildOAuthTestUploadRequest(
  url: string,
  base64Body: string,
  accessToken: string,
  fileName: string,
  accountId: string
): BoomiSendRequest {
  // Salesforce's ContentVersion endpoint does not take a raw file: it takes
  // a JSON record whose VersionData is the file, base64-encoded.
  let contentType = TEST_UPLOAD_CONTENT_TYPE;
  let body = base64Body;
  const endpoint = url.split("?")[0];
  if (/\/sobjects\/Attachment\/?$/i.test(endpoint)) {
    // Classic "Notes & Attachments": the file hangs off ParentId.
    const bytes = new TextEncoder().encode(
      JSON.stringify({ ParentId: accountId, Name: fileName, Body: base64Body, ContentType: TEST_UPLOAD_CONTENT_TYPE })
    );
    let binary = "";
    bytes.forEach((value) => {
      binary += String.fromCharCode(value);
    });
    body = btoa(binary);
    contentType = "application/json";
  } else if (/\/sobjects\/ContentVersion\/?$/i.test(endpoint)) {
    const record: Record<string, string> = {
      Title: fileName.replace(/\.[^.]*$/, "") || fileName,
      PathOnClient: fileName,
      VersionData: base64Body
    };
    if (accountId) {
      record.FirstPublishLocationId = accountId;
    }
    const bytes = new TextEncoder().encode(JSON.stringify(record));
    let binary = "";
    bytes.forEach((value) => {
      binary += String.fromCharCode(value);
    });
    body = btoa(binary);
    contentType = "application/json";
  }
  return {
    url,
    method: "POST",
    contentType,
    // No Content-Type here: the messaging layer already sets it from
    // contentType, and sending both made Salesforce see
    // "application/json, application/json" and refuse the request.
    headers: {
      Authorization: `Bearer ${accessToken}`,
      Accept: "*/*"
    },
    body,
    bodyEncoding: "base64",
    skipHttpError: true,
    outputBody: true,
    enableProxy
  };
}

// A token-endpoint probe that uses only what the form already has. Client
// credentials is the one grant that takes just clientId + clientSecret;
// Salesforce answers invalid_client for a wrong pair, which is precisely
// what this check is for. unsupported_grant_type still proves the endpoint
// and credentials are right — the app just disallows that grant.
export function buildClientCredentialsProbeRequest(tokenUrl: string, clientId: string, clientSecret: string): BoomiSendRequest {
  return {
    url: tokenUrl,
    method: "POST",
    contentType: "application/x-www-form-urlencoded",
    headers: { Accept: "application/json" },
    body: [
      "grant_type=client_credentials",
      `client_id=${encodeURIComponent(clientId)}`,
      `client_secret=${encodeURIComponent(clientSecret)}`
    ].join("&"),
    skipHttpError: true,
    outputBody: true,
    enableProxy
  };
}

// Asks the authorize URL what Boomi's Generate asks: this client, Boomi's
// callback and a PKCE challenge. Salesforce redirects to its login page when
// all three are accepted, and otherwise answers 400 with a page naming the
// reason (error=redirect_uri_mismatch, invalid_client_id, ...). The
// challenge is a fixed sample; nobody ever completes this login.
export const AUTHORIZE_PROBE_CODE_CHALLENGE = "E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuKW4h7_yYQ";

export function buildAuthorizeProbeRequest(authorizeUrl: string, clientId: string): BoomiSendRequest {
  const url = `${authorizeUrl}${authorizeUrl.includes("?") ? "&" : "?"}` +
    `response_type=code&client_id=${encodeURIComponent(clientId)}` +
    `&redirect_uri=${encodeURIComponent(getBoomiOAuthCallbackUrl())}` +
    `&code_challenge=${AUTHORIZE_PROBE_CODE_CHALLENGE}&code_challenge_method=S256`;
  return {
    url,
    method: "GET",
    headers: { Accept: "text/html,application/json" },
    skipHttpError: true,
    outputBody: true,
    enableProxy
  };
}

// The rejection carries the reason as "error=<code>": the whole body is
// "error=...&error_description=..." through the runtime, or a link in the
// HTML page when called directly.
export function readAuthorizeProbeError(result: unknown): string {
  const text = typeof result === "string" ? result : (() => {
    try {
      return JSON.stringify(result) || "";
    } catch (_error) {
      return "";
    }
  })();
  const match = /(?:^|[^a-z_])error=([a-z_]+)/i.exec(text);
  return match ? match[1] : "";
}

export function describeAuthorizeProbeError(code: string): string {
  if (code === "redirect_uri_mismatch") {
    return `redirect_uri_mismatch: add ${getBoomiOAuthCallbackUrl()} to the app's Callback URL list.`;
  }
  if (code === "invalid_client_id") {
    return "invalid_client_id: this org has no app with that client ID (check the client ID and the authorization URL's org).";
  }
  return `the authorize endpoint rejected the request (${code}).`;
}

// Validates one access token against the provider's lightweight
// service-discovery endpoint rather than uploading a file.
export function buildAccessTokenProbeRequest(connectionUrl: string, accessToken: string): BoomiSendRequest {
  const base = connectionUrl.replace(/\/+$/, "");
  const url = `${base}/services/oauth2/userinfo`;
  return {
    url,
    method: "GET",
    headers: {
      Authorization: `Bearer ${accessToken}`,
      Accept: "application/json"
    },
    skipHttpError: true,
    outputBody: true,
    enableProxy
  };
}

export function buildTestUploadRequest(
  url: string,
  base64Body: string,
  headerValues: Record<string, string>
): BoomiSendRequest {
  // Basic auth from the logged-in user's Shared Web Server username and the
  // token on the User tab — the same pair the gateway spec is
  // fetched with.
  const authorization = buildApiGatewayAuthHeader();
  if (!authorization) {
    throw new Error(
      "No Boomi username or token loaded yet. Open the User tab first."
    );
  }

  // Content-Type comes from contentType below; listing it here too makes the
  // request carry "application/pdf, application/pdf".
  const headers: Record<string, string> = {
    Authorization: authorization,
    Accept: "*/*"
  };

  // An empty header still reaches the process as "set", which would hide
  // the connection's own default for it.
  Object.keys(headerValues).forEach((name) => {
    if (headerValues[name]) {
      headers[`X-WSS-${name}`] = headerValues[name];
    }
  });

  return {
    url,
    method: "POST",
    contentType: TEST_UPLOAD_CONTENT_TYPE,
    headers,
    body: base64Body,
    bodyEncoding: "base64",
    // An upload runs the whole process (for Microsoft, a token request
    // first), which can take well over 30 seconds on a cold cloud runtime.
    waitSeconds: 120,
    skipHttpError: true,
    outputBody: true,
    enableProxy
  };
}

// Salesforce resolves a connected app against the org that owns it, so an
// org with My Domain has to be reached at its own host — login.salesforce.com
// answers "invalid_client_id" for a consumer key it cannot place, and
// "unsupported_grant_type" for client credentials. The connection's own url
// carries that host. Authorize and token are rewritten together: the code is
// issued by whichever host granted it, so the exchange has to go back to the
// same one. Providers whose endpoints are not generic Salesforce login hosts
// are left alone.
export function resolveProviderOAuthUrl(configuredUrl: string, connectionUrl: string): string {
  if (!/^https?:\/\/(login|test)\.salesforce\.com/i.test(configuredUrl)) {
    return configuredUrl;
  }

  const myDomain = /^(https?:\/\/[^/]*\.my\.salesforce\.com)/i.exec(connectionUrl);

  if (!myDomain) {
    return configuredUrl;
  }

  return `${myDomain[1]}${configuredUrl.replace(/^https?:\/\/[^/]*/i, "")}`;
}

export function extractAccessToken(
  tokenResult: unknown
): { accessToken: string; instanceUrl: string; refreshToken: string } {
  const parsed = deepParse(tokenResult);
  const record = parsed && typeof parsed === "object" ? (parsed as Record<string, unknown>) : null;
  const accessToken = record ? record.access_token : null;

  if (typeof accessToken !== "string" || !accessToken) {
    // Salesforce reports failures as {error, error_description} with a 400.
    const description = record && typeof record.error_description === "string" ? record.error_description : "";
    const code = record && typeof record.error === "string" ? record.error : "";
    throw new Error(
      description || code
        ? `Token request rejected: ${[code, description].filter(Boolean).join(" — ")}`
        : "No access_token in the token response."
    );
  }

  return {
    accessToken,
    instanceUrl: record && typeof record.instance_url === "string" ? record.instance_url : "",
    refreshToken: record && typeof record.refresh_token === "string" ? record.refresh_token : ""
  };
}

// Salesforce's own words for a token it will not take, as they come back
// through the gateway (the process passes Salesforce's reply on) or from
// Boomi failing to refresh it. A gateway 401 alone is not one of them: that
// is Boomi refusing the caller's Boomi credentials.
export function isTokenRefusedReply(text: string): boolean {
  return /INVALID_SESSION_ID|Session expired or invalid|invalid_grant|expired access\/refresh token|Token rejected/i.test(text);
}
