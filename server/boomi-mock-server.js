// Local mock of the Boomi Platform API used by the Scan to Boomi custom UI.
//
// server.js (the custom-messaging-api shim) forwards whatever URL the UI asks
// for, so pointing the UI at http://localhost:5001 instead of
// https://api.boomi.com lets the whole flow run offline.
//
// Every route requires HTTP Basic authentication: mockBasicAuth / 123.

import express from "express";
import cors from "cors";

import { requireEnv } from "./constants.js";

const { BOOMI_VALIDATE_USER_ID, BOOMI_MOCK_PORT } = requireEnv(
  "BOOMI_VALIDATE_USER_ID",
  "BOOMI_MOCK_PORT"
);

const app = express();
const PORT = Number(BOOMI_MOCK_PORT);

// Shown as createdBy/modifiedBy on mock components.
const MOCK_USER_EMAIL = "mock.user@example.com";
const MOCK_BASIC_USER = "mockBasicAuth";
const MOCK_BASIC_PASSWORD = "123";
const EXPECTED_AUTHORIZATION =
  "Basic " + Buffer.from(`${MOCK_BASIC_USER}:${MOCK_BASIC_PASSWORD}`).toString("base64");

const SHARED_WEB_SERVER_ID = "00000000-0000-4000-8000-0000000000a2";

app.use(cors());
app.use(express.text({ type: ["application/xml", "text/xml"], limit: "5mb" }));
app.use(express.json({ limit: "5mb" }));

function nowIso() {
  return new Date().toISOString();
}

function logInfo(stage, details) {
  console.log("[boomi-mock]", JSON.stringify({ time: nowIso(), stage, details: details || null }));
}

// ── Mock data ───────────────────────────────────────────────────────────────

// A connector-settings component. `encrypted` decides what the
// <bns:encryptedValues> block reports for accessToken / clientSecret — the UI
// only renders the OAuth 2.0 fields when both are isSet="true".
function buildConnectionXml(options) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:bns="http://api.platform.boomi.com/" folderFullPath="Training-Demo/Salesforce" version="2" name="${options.name}" type="connector-settings" subType="http" createdDate="2026-05-29T07:44:03Z" createdBy="${MOCK_USER_EMAIL}" modifiedDate="2026-08-03T07:32:11Z" modifiedBy="${MOCK_USER_EMAIL}" deleted="false" currentVersion="true" folderName="Salesforce" folderId="Rjo4NTU0NTgy" componentId="${options.id}" branchName="main" branchId="Qjo1NjkxNzU">
    <bns:encryptedValues>
        <bns:encryptedValue path="//HttpSettings/OAuth2Settings/credentials/@accessToken" isSet="${options.accessTokenIsSet}"/>
        <bns:encryptedValue path="//HttpSettings/OAuth2Settings/credentials/@clientSecret" isSet="${options.clientSecretIsSet}"/>
    </bns:encryptedValues>
    <bns:description></bns:description>
    <bns:object>
        <HttpSettings xmlns="" authenticationType="OAUTH2" url="${options.url}">
            <AuthSettings user=""/>
            <OAuthSettings accessToken="" accessTokenURL="" authorizationURL="" consumerKey="" realm="" requestTokenURL="" signatureMethod="SHA256" suppressBlankAccessToken="false"/>
            <OAuth2Settings grantType="code" refreshAuthScheme="req_body_params_auth">
                <credentials accessToken="${options.accessToken}" accessTokenKey="${options.accessTokenKey}" clientId="${options.clientId}" clientSecret="${options.clientSecret}"/>
                <authorizationTokenEndpoint url="${options.authorizationTokenEndpointUrl}">
                    <sslOptions/>
                </authorizationTokenEndpoint>
                <authorizationParameters>
                    <parameter name="" value=""/>
                </authorizationParameters>
                <accessTokenEndpoint url="${options.accessTokenEndpointUrl}">
                    <sslOptions/>
                </accessTokenEndpoint>
                <accessTokenParameters/>
                <scope>${options.scope}</scope>
            </OAuth2Settings>
            <AwsSettings>
                <credentials>
                    <accessKeyId/>
                    <awsService>s3</awsService>
                    <customService/>
                    <awsRegion>ap-northeast-1</awsRegion>
                    <customRegion/>
                </credentials>
            </AwsSettings>
            <SSLOptions clientauth="false" trustServerCert="false"/>
        </HttpSettings>
    </bns:object>
    <bns:GlobalVariableReferences/>
</bns:Component>`;
}

// A process component. The UI reads connectionId off <connectorAction> to find
// which connector-settings component holds the credentials.
function buildProcessXml(options) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:bns="http://api.platform.boomi.com/" folderFullPath="Training-Demo/Salesforce" version="4" name="${options.name}" type="process" createdDate="2026-05-29T07:44:03Z" createdBy="${MOCK_USER_EMAIL}" modifiedDate="2026-08-03T07:32:11Z" modifiedBy="${MOCK_USER_EMAIL}" deleted="false" currentVersion="true" folderName="Salesforce" folderId="Rjo4NTU0NTgy" componentId="${options.id}" branchName="main" branchId="Qjo1NjkxNzU">
    <bns:description></bns:description>
    <bns:object>
        <process xmlns="" allowSimultaneous="false" enableUserLog="false" processLogOnErrorOnly="false" purgeDataImmediately="false" updateRunDates="true" workload="general">
            <shapes>
                <shape image="start" name="shape1" shapetype="start" userlabel="" x="96" y="150">
                    <configuration>
                        <connectorAction actionType="GET" connectionId="${options.connectionId}" connectorType="http" operationId="00000000-0000-4000-8000-0000000000a3"/>
                    </configuration>
                    <dragpoints>
                        <dragpoint name="shape2" toShape="shape2" x="240" y="150"/>
                    </dragpoints>
                </shape>
                <shape image="stop_icon" name="shape2" shapetype="stop" userlabel="" x="400" y="150">
                    <configuration>
                        <stop continueToNextShape="false"/>
                    </configuration>
                    <dragpoints/>
                </shape>
            </shapes>
        </process>
    </bns:object>
    <bns:GlobalVariableReferences/>
</bns:Component>`;
}

function buildSharedWebServerXml(users) {
  const userEls = users
    .map(
      (user) =>
        `            <bns:users username="${user.username}" token="${user.token}" externalUsername="" cacheAuthenticationTimeout="300000" ipAddresses="" roleAssociations=""/>`
    )
    .join("\n");

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:SharedWebServer xmlns:bns="http://api.platform.boomi.com/" atomId="${SHARED_WEB_SERVER_ID}">
    <bns:SharedWebServerGeneral apiType="advanced" checkForwardedHeaders="false" externalHost="c01-sg.integrate-test.boomi.com" externalHttpPort="80" externalHttpsPort="443" httpPort="9090" httpsPort="9093" internalHost="" maxNumberOfThreads="250" overrideUrl="false" ssl="false"/>
    <bns:SharedWebServerUserManagement enableAPIMOAuth2="false" cacheAuthenticationTimeout="300000">
${userEls}
    </bns:SharedWebServerUserManagement>
</bns:SharedWebServer>`;
}

// Component store, keyed by component id. POST /Component/{id} mutates it, so
// an update made from the UI is visible on the next load.
const components = new Map();

components.set(
  "conn-oauth-ready-0001",
  buildConnectionXml({
    id: "conn-oauth-ready-0001",
    name: "Client A - Salesforce OAuth Connection",
    url: "https://login.salesforce.com/services/data/v59.0",
    accessTokenIsSet: "true",
    clientSecretIsSet: "true",
    accessToken: "mock-encrypted-access-token-0000000000000000000000000000000000",
    accessTokenKey: "00000000-0000-4000-8000-0000000000a1",
    clientId: "MOCKCLIENTID0000000000000000000",
    clientSecret: "mock-encrypted-client-secret-000000000000000000000000000000000",
    authorizationTokenEndpointUrl: "https://login.salesforce.com/services/oauth2/authorize",
    accessTokenEndpointUrl: "https://login.salesforce.com/services/oauth2/token",
    scope: "openid profile email refresh_token offline_access"
  })
);

// clientSecret is not set here, so the UI must show "No Oauth2 setup".
components.set(
  "conn-oauth-missing-0002",
  buildConnectionXml({
    id: "conn-oauth-missing-0002",
    name: "Client A - Salesforce Attachments Connection",
    url: "https://login.salesforce.com/services/data/v59.0",
    accessTokenIsSet: "true",
    clientSecretIsSet: "false",
    accessToken: "",
    accessTokenKey: "",
    clientId: "",
    clientSecret: "",
    authorizationTokenEndpointUrl: "",
    accessTokenEndpointUrl: "",
    scope: ""
  })
);

const processes = [
  {
    id: "proc-client-a-0001",
    name: "Client A - Salesforce Accounts Sync",
    connectionId: "conn-oauth-ready-0001"
  },
  {
    id: "proc-client-a-0002",
    name: "Client A - Salesforce Attachments Upload",
    connectionId: "conn-oauth-missing-0002"
  },
  {
    id: "proc-client-b-0003",
    name: "Client B - Xero Invoices",
    connectionId: "conn-oauth-ready-0001"
  }
];

processes.forEach((process) => {
  components.set(process.id, buildProcessXml(process));
});

let sharedWebServerXml = buildSharedWebServerXml([
  {
    // Env-overridable via BOOMI_VALIDATE_USER_ID — not tied to one account.
    username: BOOMI_VALIDATE_USER_ID,
    token: "4c9f2e51-6d1b-4b27-9a2f-1f5c8de0a731"
  },
  { username: "BOOMI_TOKEN.dev-user", token: "0f7c1a44-52e8-4b9e-9a1d-6c0d3b8e2f55" },
  { username: "not.matching@example.com", token: "9b1d7f0e-3c62-4a55-8f0b-2d4a6e1c9b83" }
]);

// ── Middleware ──────────────────────────────────────────────────────────────

// Unauthenticated so a dev can check the mock is up before wiring the UI to it.
app.get("/health", (_req, res) => {
  res.json({ ok: true, service: "boomi-mock", port: PORT });
});

app.use((req, res, next) => {
  if (req.headers.authorization !== EXPECTED_AUTHORIZATION) {
    logInfo("auth.rejected", {
      path: req.path,
      hasAuthorization: !!req.headers.authorization
    });
    res.status(401);
    res.set("WWW-Authenticate", 'Basic realm="boomi-mock"');
    res.type("application/xml");
    res.send(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<bns:Error xmlns:bns="http://api.platform.boomi.com/"><bns:message>Unauthorized. Expected HTTP Basic credentials ${MOCK_BASIC_USER}/${MOCK_BASIC_PASSWORD}.</bns:message></bns:Error>`
    );
    return;
  }

  logInfo("request.received", { method: req.method, path: req.path });
  next();
});

// ── Routes ──────────────────────────────────────────────────────────────────

const API_BASE = "/api/rest/v1/:accountId";

function sendXml(res, status, xml) {
  res.status(status);
  res.type("application/xml");
  res.send(xml);
}

function notFoundXml(res, message) {
  sendXml(
    res,
    404,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<bns:Error xmlns:bns="http://api.platform.boomi.com/"><bns:message>${message}</bns:message></bns:Error>`
  );
}

// Collect every LIKE argument in the query filter, e.g. ["%Client A%", "%Salesforce%"].
function collectLikeArguments(node, found) {
  const args = found || [];

  if (Array.isArray(node)) {
    node.forEach((entry) => collectLikeArguments(entry, args));
    return args;
  }

  if (!node || typeof node !== "object") {
    return args;
  }

  if (node.operator === "LIKE" && Array.isArray(node.argument)) {
    node.argument.forEach((argument) => {
      if (typeof argument === "string") {
        args.push(argument);
      }
    });
  }

  Object.keys(node).forEach((key) => collectLikeArguments(node[key], args));
  return args;
}

function matchesLikePattern(value, pattern) {
  const needle = pattern.replace(/%/g, "").toLowerCase();
  return needle ? value.toLowerCase().includes(needle) : true;
}

app.post(`${API_BASE}/Process/query`, (req, res) => {
  const patterns = collectLikeArguments(req.body);
  const matched = processes.filter((process) =>
    patterns.every((pattern) => matchesLikePattern(process.name, pattern))
  );

  logInfo("process.query", { patterns, matchedCount: matched.length });

  res.json({
    "@type": "QueryResult",
    numberOfResults: matched.length,
    result: matched.map((process) => ({
      "@type": "Process",
      id: process.id,
      name: process.name
    }))
  });
});

// ComponentMetadata/query — lists components (deployed or not) for discovery.
// The frontend uses it to find webservices that Deployment/query can't see.
// Honours EQUALS filters on `type` and `deleted`; other filters are ignored.
app.post(`${API_BASE}/ComponentMetadata/query`, (req, res) => {
  const filters = [];
  (function collectEquals(node) {
    if (Array.isArray(node)) { node.forEach(collectEquals); return; }
    if (!node || typeof node !== "object") { return; }
    if (node.operator === "EQUALS" && Array.isArray(node.argument)) {
      filters.push({ property: node.property, value: node.argument[0] });
    }
    Object.keys(node).forEach((key) => collectEquals(node[key]));
  })(req.body && req.body.QueryFilter ? req.body.QueryFilter.expression : null);

  const result = [];
  components.forEach((xml, componentId) => {
    const typeMatch = typeof xml === "string" ? xml.match(/\btype="([^"]*)"/) : null;
    const nameMatch = typeof xml === "string" ? xml.match(/\bname="([^"]*)"/) : null;
    const type = typeMatch ? typeMatch[1] : "";
    const name = nameMatch ? nameMatch[1] : "";
    const deleted = "false";

    const passes = filters.every((filter) => {
      if (filter.property === "type") { return type === filter.value; }
      if (filter.property === "deleted") { return deleted === String(filter.value); }
      return true;
    });

    if (passes) {
      result.push({ "@type": "ComponentMetadata", componentId, name, type, deleted: false });
    }
  });

  logInfo("component-metadata.query", { filters, matchedCount: result.length });
  res.json({ "@type": "QueryResult", numberOfResults: result.length, result });
});

app.get(`${API_BASE}/Component/:componentId`, (req, res) => {
  const xml = components.get(req.params.componentId);

  if (!xml) {
    notFoundXml(res, `Component ${req.params.componentId} not found.`);
    return;
  }

  sendXml(res, 200, xml);
});

// Update an existing component.
app.post(`${API_BASE}/Component/:componentId`, (req, res) => {
  const componentId = req.params.componentId;

  if (!components.has(componentId)) {
    notFoundXml(res, `Component ${componentId} not found.`);
    return;
  }

  const body = typeof req.body === "string" ? req.body : "";
  if (!body.trim()) {
    sendXml(
      res,
      400,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<bns:Error xmlns:bns="http://api.platform.boomi.com/"><bns:message>Request body is required.</bns:message></bns:Error>`
    );
    return;
  }

  components.set(componentId, body);
  logInfo("component.updated", { componentId, bodyLength: body.length });
  sendXml(res, 200, body);
});

// Create a new component.
app.post(`${API_BASE}/Component`, (req, res) => {
  const body = typeof req.body === "string" ? req.body : "";
  const nameMatch = body.match(/\sname="([^"]*)"/);
  const componentId = `created-${Date.now()}`;

  components.set(componentId, body);
  logInfo("component.created", { componentId, name: nameMatch ? nameMatch[1] : null });

  sendXml(res, 200, body.replace("<bns:Component ", `<bns:Component componentId="${componentId}" `));
});

app.get(`${API_BASE}/SharedWebServer/:atomId`, (req, res) => {
  if (req.params.atomId !== SHARED_WEB_SERVER_ID) {
    notFoundXml(res, `SharedWebServer ${req.params.atomId} not found.`);
    return;
  }

  sendXml(res, 200, sharedWebServerXml);
});

app.post(`${API_BASE}/SharedWebServer/:atomId`, (req, res) => {
  if (req.params.atomId !== SHARED_WEB_SERVER_ID) {
    notFoundXml(res, `SharedWebServer ${req.params.atomId} not found.`);
    return;
  }

  const body = typeof req.body === "string" ? req.body : "";
  if (!body.trim()) {
    sendXml(
      res,
      400,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<bns:Error xmlns:bns="http://api.platform.boomi.com/"><bns:message>Request body is required.</bns:message></bns:Error>`
    );
    return;
  }

  sharedWebServerXml = body;
  logInfo("sharedWebServer.updated", { bodyLength: body.length });
  sendXml(res, 200, body);
});

app.use((req, res) => {
  notFoundXml(res, `No mock route for ${req.method} ${req.path}`);
});

app.listen(PORT, () => {
  logInfo("server.started", {
    url: `http://localhost:${PORT}`,
    basicAuth: `${MOCK_BASIC_USER}/${MOCK_BASIC_PASSWORD}`,
    components: Array.from(components.keys())
  });
});
