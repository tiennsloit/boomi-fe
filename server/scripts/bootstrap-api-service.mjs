// One-time per-account bootstrap: creates the first deployed API Service
// ("webservice") component for a brand-new Boomi account so that the
// Custom UI's "Create Template" / "Add API Endpoint" flows have a gateway
// to attach routes to. Without this, findApiGateway() in index.ts throws
// "No deployed webservice components found." on the very first use.
//
// This also creates one full Salesforce template (folder, OAuth2 connection,
// HTTP send operation, WSS listen operation, process) to serve as the seed
// route the API Service is deployed with, because Add API Endpoint always
// clones an *existing* route for the provider tag it's adding to — there is
// no path that adds a route from nothing.
//
// Run once per account: `node scripts/bootstrap-api-service.mjs`
// Safe to re-run: folder lookups are find-or-create, but connection/
// operation/process/webservice creation is NOT idempotent — re-running
// after a partial success will create duplicates of whatever already
// succeeded. Fix forward by hand in Boomi Build if a run fails partway.

import crypto from "node:crypto";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { writeFile, unlink } from "node:fs/promises";
import { join, dirname } from "node:path";
import { tmpdir } from "node:os";
import { fileURLToPath } from "node:url";
import dotenv from "dotenv";

// Load the project-root .env (see .env.example) so the BOOMI_* values below
// come from configuration instead of the committed fallbacks.
dotenv.config({ path: join(dirname(fileURLToPath(import.meta.url)), "..", "..", ".env") });

const execFileAsync = promisify(execFile);

// ── Config — from .env; edit the fallbacks only as a last resort ──────────

// Account is configurable via the project-root .env so the same script can
// create a new API endpoint on a NEW account id: set BOOMI_ACCOUNT_ID /
// BOOMI_USERNAME / BOOMI_API_TOKEN there (see .env.example).
function requireEnv(name) {
  const value = (process.env[name] || "").trim();
  if (!value) {
    console.error(`Missing ${name} in .env (see .env.example).`);
    process.exit(1);
  }
  return value;
}

const ACCOUNT_ID = requireEnv("BOOMI_ACCOUNT_ID");
const BOOMI_USERNAME = requireEnv("BOOMI_USERNAME");
const BOOMI_TOKEN = requireEnv("BOOMI_API_TOKEN");

// Must match whatever custom-messaging-api/server.js's GET_LOGGEDIN_USER mock
// returns — getBoomiTemplateRootFolderName() in index.ts derives the root
// folder name from this same mail's local part. Defaults derive the account
// id from ACCOUNT_ID so a new account id never leaves a stale mail behind.
const LOGGED_IN_USER_MAIL =
  requireEnv("BOOMI_VALIDATE_USER_ID");

const PROVIDER = { tag: "salesforce", label: "Salesforce" };
const INITIAL_URL_PATH = "uploadFile";
const ENVIRONMENT_CLASSIFICATION = "TEST";

// Optional proxy, from the same HTTPS_PROXY / HTTP_PROXY variables
// server.js reads, e.g. http://user:password@proxy-host:9090. Never put the
// proxy or its password in this file.
const PROXY_URL = (process.env.HTTPS_PROXY || process.env.https_proxy || process.env.HTTP_PROXY || process.env.http_proxy || "").trim();
const PROXY = process.env.NO_PROXY || !PROXY_URL ? null : new URL(PROXY_URL);

// ── HTTP via curl (same transport server.js falls back to on this network's
// TLS interception) ─────────────────────────────────────────────────────────

const BASE_URL = `https://api.boomi.com/api/rest/v1/${ACCOUNT_ID}`;
const AUTH_HEADER = `Basic ${Buffer.from(`BOOMI_TOKEN.${BOOMI_USERNAME}:${BOOMI_TOKEN}`).toString("base64")}`;

async function boomiRequest(method, path, { body, accept = "application/json", contentType } = {}) {
  const url = `${BASE_URL}${path}`;
  const headers = {
    Authorization: AUTH_HEADER,
    Accept: accept
  };
  if (contentType) {
    headers["Content-Type"] = contentType;
  }

  const bodyFilePath = body != null ? join(tmpdir(), `boomi-bootstrap-${crypto.randomUUID()}.xml`) : null;

  const args = ["-sS", "-v", "--connect-timeout", "10", "--max-time", "25", "-X", method, url, "-o", "-", "-w", "\n__CURL_STATUS__:%{http_code}"];

  Object.entries(headers).forEach(([key, value]) => {
    args.push("-H", `${key}: ${value}`);
  });

  if (body != null) {
    await writeFile(bodyFilePath, body, "utf8");
    args.push("--data-binary", `@${bodyFilePath}`);
    args.push("--header", "Expect:");
  }

  if (PROXY) {
    args.push("--proxy", `${PROXY.protocol}//${PROXY.host}`);
    if (PROXY.username) {
      args.push("--proxy-user", `${decodeURIComponent(PROXY.username)}:${decodeURIComponent(PROXY.password)}`);
    }
  }

  const startedAt = Date.now();
  console.log(`  -> ${method} ${path}`);

  let result;
  try {
    const curlBin = process.platform === "win32" ? "curl.exe" : "curl";
    result = await execFileAsync(curlBin, args, { maxBuffer: 10 * 1024 * 1024, timeout: 30000, windowsHide: true });
  } catch (error) {
    console.error(`  x ${method} ${path} failed after ${Date.now() - startedAt}ms`);
    console.error("  curl stderr (verbose):\n" + (error.stderr || "(none)"));
    throw new Error(`curl transport failed for ${method} ${path}: ${error.message}`);
  } finally {
    if (bodyFilePath) {
      await unlink(bodyFilePath).catch(() => {});
    }
  }
  console.log(`  <- ${method} ${path} (${Date.now() - startedAt}ms)`);

  const stdout = result.stdout || "";
  const marker = "\n__CURL_STATUS__:";
  const markerIdx = stdout.lastIndexOf(marker);
  if (markerIdx < 0) {
    throw new Error(`curl output missing status marker for ${method} ${path}`);
  }

  const bodyText = stdout.slice(0, markerIdx);
  const status = Number.parseInt(stdout.slice(markerIdx + marker.length).trim(), 10);

  return { status, bodyText };
}

function assertOk(step, { status, bodyText }) {
  if (status < 200 || status >= 300) {
    throw new Error(`${step} failed with HTTP ${status}: ${bodyText.slice(0, 2000)}`);
  }
  return bodyText;
}

function extractComponentId(xmlText) {
  const match = xmlText.match(/componentId="([^"]+)"/);
  if (!match) {
    throw new Error(`Component ID not found in response:\n${xmlText.slice(0, 2000)}`);
  }
  return match[1];
}

// ── Folder: find by name (optionally under parentId), else create ──────────

async function findOrCreateFolder(name, parentId) {
  const filter = parentId
    ? { operator: "and", nestedExpression: [{ argument: [name], operator: "EQUALS", property: "name" }, { argument: [parentId], operator: "EQUALS", property: "parentId" }] }
    : { argument: [name], operator: "EQUALS", property: "name" };

  const queryResult = assertOk(
    `Folder/query for "${name}"`,
    await boomiRequest("POST", "/Folder/query", { body: JSON.stringify({ QueryFilter: { expression: filter } }), contentType: "application/json" })
  );

  const parsed = JSON.parse(queryResult);
  const existing = Array.isArray(parsed.result) && parsed.result.length ? parsed.result[0] : null;
  if (existing && existing.id) {
    console.log(`  found folder "${name}" -> ${existing.id}`);
    return existing.id;
  }

  const createBody = parentId ? { name, parentId } : { name };
  const createResult = assertOk(
    `Folder create for "${name}"`,
    await boomiRequest("POST", "/Folder", { body: JSON.stringify(createBody), contentType: "application/json" })
  );
  const created = JSON.parse(createResult);
  if (!created.id) {
    throw new Error(`Folder "${name}" was created but returned no id: ${createResult}`);
  }
  console.log(`  created folder "${name}" -> ${created.id}`);
  return created.id;
}

// ── Component XML builders (copied from index.ts's Create Template builders)

function buildNewOAuth2ConnectionXml(name, folderId, folderName, folderFullPath) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="connector-settings" subType="http">
    <bns:encryptedValues/>
    <bns:description></bns:description>
    <bns:object>
        <HttpSettings xmlns="" authenticationType="OAUTH2" url="">
            <AuthSettings user=""/>
            <OAuthSettings accessToken="" accessTokenURL="" authorizationURL="" consumerKey="" realm="" requestTokenURL="" signatureMethod="SHA256" suppressBlankAccessToken="false"/>
            <OAuth2Settings grantType="code" refreshAuthScheme="req_body_params_auth">
                <credentials accessToken="" accessTokenKey="" clientId="" clientSecret=""/>
                <authorizationTokenEndpoint url="">
                    <sslOptions/>
                </authorizationTokenEndpoint>
                <authorizationParameters>
                    <parameter name="" value=""/>
                </authorizationParameters>
                <accessTokenEndpoint url="">
                    <sslOptions/>
                </accessTokenEndpoint>
                <accessTokenParameters/>
                <scope></scope>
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

function buildNewHttpOperationXml(name, folderId, folderName, folderFullPath) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="connector-action" subType="http">
    <bns:description></bns:description>
    <bns:object>
        <Operation xmlns="">
            <Archiving directory="" enabled="false"/>
            <Configuration>
                <HttpSendAction dataContentType="application/json" followRedirects="false" methodType="POST" requestProfileType="NONE" responseProfileType="NONE" requestProfile="" responseProfile="" returnErrors="true" returnMimeResponse="false" returnResponses="true">
                    <requestHeaders>
                        <header headerName="Content-Type" headerValue="" isVariable="true" key="1000001"/>
                    </requestHeaders>
                    <pathElements/>
                    <responseHeaderMapping/>
                    <reflectHeaders/>
                </HttpSendAction>
            </Configuration>
            <Tracking>
                <TrackedFields/>
            </Tracking>
            <Caching/>
        </Operation>
    </bns:object>
</bns:Component>`;
}

function buildNewWssListenOperationXml(name, folderId, folderName, folderFullPath, objectName) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="connector-action" subType="wss">
    <bns:description></bns:description>
    <bns:object>
        <Operation xmlns="">
            <Archiving directory="" enabled="false"/>
            <Configuration>
                <WebServicesServerListenAction inputType="none" objectName="${objectName}" outputType="none"/>
            </Configuration>
            <Tracking>
                <TrackedFields/>
            </Tracking>
            <Caching/>
        </Operation>
    </bns:object>
</bns:Component>`;
}

// Verbatim from the Salesforce ContentVersion-upload template (see index.ts's
// SALESFORCE_TEMPLATE_UPLOAD_SCRIPT) — reads an inbound X-WSS-fileName header,
// builds a multipart/form-data body, sets sf_content_type.
const SALESFORCE_TEMPLATE_UPLOAD_SCRIPT =
  "import java.nio.charset.StandardCharsets&#xD;\nimport java.io.ByteArrayOutputStream&#xD;\nimport java.io.ByteArrayInputStream&#xD;\n&#xD;\nString esc(String s) {&#xD;\n    if (s == null) return \"\"&#xD;\n    return s.replace(\"\\\\\", \"\\\\\\\\\").replace(\"\\\"\", \"\\\\\\\"\")&#xD;\n}&#xD;\n&#xD;\nbyte[] readAllBytes(InputStream input) {&#xD;\n    ByteArrayOutputStream buffer = new ByteArrayOutputStream()&#xD;\n    byte[] chunk = new byte[8192]&#xD;\n    int read&#xD;\n    while ((read = input.read(chunk)) != -1) {&#xD;\n        buffer.write(chunk, 0, read)&#xD;\n    }&#xD;\n    return buffer.toByteArray()&#xD;\n}&#xD;\n&#xD;\nString safeFileName(String rawName) {&#xD;\n    if (rawName == null || rawName.trim().isEmpty()) return \"upload.pdf\"&#xD;\n    String v = rawName.trim()&#xD;\n    v = v.replace(\"\\\\\", \"/\")&#xD;\n    if (v.contains(\"/\")) v = v.substring(v.lastIndexOf(\"/\") + 1)&#xD;\n    return v&#xD;\n}&#xD;\n&#xD;\nString titleFromFileName(String fileName) {&#xD;\n    int dot = fileName.lastIndexOf(\".\")&#xD;\n    return (dot &gt; 0) ? fileName.substring(0, dot) : fileName&#xD;\n}&#xD;\n&#xD;\nfor (int i = 0; i &lt; dataContext.getDataCount(); i++) {&#xD;\n    InputStream input = dataContext.getStream(i)&#xD;\n    Properties props = dataContext.getProperties(i)&#xD;\n&#xD;\n    String boundary  = \"boomiboundary123\"&#xD;\n    String accountId = \"001dL00002AW5SQQA1\"&#xD;\n    String crlf      = \"\\r\\n\"&#xD;\n&#xD;\n    // Read inbound header (with fallbacks)&#xD;\n    String rawHeaderFileName =&#xD;\n        props.getProperty(\"document.dynamic.userdefined.inheader_X-WSS-fileName\",&#xD;\n        props.getProperty(\"document.dynamic.userdefined.inheader_x-wss-filename\",&#xD;\n        props.getProperty(\"document.dynamic.userdefined.X-WSS-fileName\", \"upload.pdf\")))&#xD;\n&#xD;\n    String fileName = safeFileName(rawHeaderFileName)&#xD;\n    String title    = titleFromFileName(fileName)&#xD;\n&#xD;\n    byte[] fileBytes = readAllBytes(input)&#xD;\n&#xD;\n    String entityJson =&#xD;\n        \"{\\\"Title\\\":\\\"\" + esc(title) +&#xD;\n        \"\\\",\\\"PathOnClient\\\":\\\"\" + esc(fileName) +&#xD;\n        \"\\\",\\\"FirstPublishLocationId\\\":\\\"\" + esc(accountId) +&#xD;\n        \"\\\",\\\"ContentLocation\\\":\\\"S\\\"}\"&#xD;\n&#xD;\n    ByteArrayOutputStream out = new ByteArrayOutputStream()&#xD;\n    def w = { String s -&gt; out.write(s.getBytes(StandardCharsets.UTF_8)) }&#xD;\n&#xD;\n    w(\"--${boundary}${crlf}\")&#xD;\n    w(\"Content-Disposition: form-data; name=\\\"entity_content\\\"${crlf}\")&#xD;\n    w(\"Content-Type: application/json${crlf}${crlf}\")&#xD;\n    w(entityJson + crlf)&#xD;\n&#xD;\n    w(\"--${boundary}${crlf}\")&#xD;\n    w(\"Content-Disposition: form-data; name=\\\"VersionData\\\"; filename=\\\"${fileName}\\\"${crlf}\")&#xD;\n    w(\"Content-Type: application/pdf${crlf}${crlf}\")&#xD;\n    out.write(fileBytes)&#xD;\n    w(crlf)&#xD;\n&#xD;\n    w(\"--${boundary}--${crlf}\")&#xD;\n&#xD;\n    props.setProperty(\"document.dynamic.userdefined.sf_content_type\", \"multipart/form-data; boundary=${boundary}\")&#xD;\n    dataContext.storeStream(new ByteArrayInputStream(out.toByteArray()), props)&#xD;\n}";

function buildNewTemplateProcessXml(name, folderId, folderName, folderFullPath, connectionId, operationId, listenOperationId) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="process">
    <bns:encryptedValues/>
    <bns:description></bns:description>
    <bns:object>
        <process xmlns="" allowSimultaneous="true" enableUserLog="false" processLogOnErrorOnly="false" purgeDataImmediately="false" stopProcessingIfZeroDocuments="true" updateRunDates="false" workload="general">
            <shapes>
                <shape image="start" name="shape1" shapetype="start" userlabel="" x="96.0" y="94.0">
                    <configuration>
                        <connectoraction actionType="Listen" allowDynamicCredentials="NONE" connectorType="wss" hideSettings="true" operationId="${listenOperationId}">
                            <parameters/>
                            <dynamicProperties/>
                        </connectoraction>
                    </configuration>
                    <dragpoints>
                        <dragpoint name="shape1.dragpoint1" toShape="shape5" x="208.0" y="24.0"/>
                    </dragpoints>
                </shape>
                <shape image="returndocuments_icon" name="shape3" shapetype="returndocuments" userlabel="" x="800.0" y="32.0">
                    <configuration>
                        <returndocuments label=""/>
                    </configuration>
                    <dragpoints/>
                </shape>
                <shape image="dataprocess_icon" name="shape5" shapetype="dataprocess" userlabel="" x="224.0" y="16.0">
                    <configuration>
                        <dataprocess>
                            <step index="1" key="1" name="Custom Scripting" processtype="12">
                                <dataprocessscript language="groovy" useCache="true">
                                    <script>${SALESFORCE_TEMPLATE_UPLOAD_SCRIPT}</script>
                                </dataprocessscript>
                            </step>
                        </dataprocess>
                    </configuration>
                    <dragpoints>
                        <dragpoint name="shape5.dragpoint1" toShape="shape6" x="432.0" y="56.0"/>
                    </dragpoints>
                </shape>
                <shape image="connectoraction_icon" name="shape6" shapetype="connectoraction" userlabel="" x="448.0" y="48.0">
                    <configuration>
                        <connectoraction actionType="Send" allowDynamicCredentials="NONE" connectionId="${connectionId}" connectorType="http" hideSettings="false" operationId="${operationId}" parameter-profile="EMBEDDED|HttpParameterChooser|${operationId}">
                            <parameters/>
                            <dynamicProperties/>
                        </connectoraction>
                    </configuration>
                    <dragpoints>
                        <dragpoint name="shape6.dragpoint1" toShape="shape3" x="784.0" y="40.0"/>
                    </dragpoints>
                </shape>
            </shapes>
        </process>
    </bns:object>
    <bns:processOverrides/>
</bns:Component>`;
}

// Shape confirmed against a real, working "webservice" component exported
// from another account (Client A API Service) — same structure, stripped of
// account-specific ids/audit attributes, with a single seed route instead of
// its several.
function buildNewWebserviceXml(name, folderId, folderName, folderFullPath, urlPath, seedRoute) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="webservice">
    <bns:encryptedValues/>
    <bns:description></bns:description>
    <bns:object>
        <webservice xmlns="" urlPath="${urlPath}">
            <restApi>
                <route processId="${seedRoute.processId}">
                    <overrides exactMatch="true" inputProfileKey="" inputType="" objectName="${seedRoute.objectName}" outputProfileKey="" outputType="" urlPath="${seedRoute.urlPath}"/>
                    <name>_</name>
                    <description/>
                </route>
            </restApi>
            <soapApi fullEnvelopePassthrough="false" singleWsdlSchema="false" suppressWrappers="false" wsdlNamespace="" wsdlServiceName="">
                <SOAPVersion>SOAP_1_1</SOAPVersion>
            </soapApi>
            <odataApi/>
            <metaInfo contactEmail="" contactName="" contactUrl="" licenseName="" licenseUrl="" title="${name}" version="1.0">
                <description/>
                <termsOfService/>
            </metaInfo>
            <profileOverrides/>
            <capturedHeaders>
                <header description="File name" name="fileName"/>
            </capturedHeaders>
            <apiRoles/>
        </webservice>
    </bns:object>
</bns:Component>`;
}

// ── Package (+ deploy) helpers ───────────────────────────────────────────

async function packageComponent(step, componentId) {
  const result = assertOk(
    `${step}: package`,
    await boomiRequest("POST", "/PackagedComponent", { body: JSON.stringify({ componentId, notes: "Bootstrap package via API" }), contentType: "application/json" })
  );
  const parsed = JSON.parse(result);
  if (!parsed.packageId) {
    throw new Error(`${step}: PackagedComponent response had no packageId: ${result}`);
  }
  return parsed.packageId;
}

async function deployPackage(step, environmentId, packageId) {
  const result = assertOk(
    `${step}: deploy`,
    await boomiRequest("POST", "/DeployedPackage", { body: JSON.stringify({ environmentId, packageId, notes: "Bootstrap deploy via API" }), contentType: "application/json" })
  );
  return result;
}

// ── Main ─────────────────────────────────────────────────────────────────

function deriveRootFolderName(mail) {
  const localPart = mail.split("@")[0] || "";
  const segments = localPart
    .split(".")
    .filter(Boolean)
    .map((segment) => segment.charAt(0).toUpperCase() + segment.slice(1));
  if (!segments.length) {
    throw new Error(`Could not derive a root folder name from mail "${mail}".`);
  }
  return `Training-${segments.join("-")}`;
}

async function findEnvironmentId() {
  const result = assertOk(
    "Environment/query",
    await boomiRequest("POST", "/Environment/query", {
      body: JSON.stringify({ QueryFilter: { expression: { argument: [ENVIRONMENT_CLASSIFICATION], operator: "EQUALS", property: "classification" } } }),
      contentType: "application/json"
    })
  );
  const parsed = JSON.parse(result);
  const first = Array.isArray(parsed.result) && parsed.result.length ? parsed.result[0] : null;
  if (!first || !first.id) {
    throw new Error(`No "${ENVIRONMENT_CLASSIFICATION}" environment found for account "${ACCOUNT_ID}". Create one in Boomi first.`);
  }
  console.log(`  found environment "${first.name || first.id}" -> ${first.id}`);
  return first.id;
}

async function main() {
  console.log(`Bootstrapping API Service for account "${ACCOUNT_ID}"...`);

  const rootFolderName = deriveRootFolderName(LOGGED_IN_USER_MAIL);
  console.log(`\n1. Root folder "${rootFolderName}"`);
  const rootFolderId = await findOrCreateFolder(rootFolderName, null);

  console.log(`\n2. Provider folder "${PROVIDER.label}"`);
  const providerFolderId = await findOrCreateFolder(PROVIDER.label, rootFolderId);
  const providerFolderFullPath = `${rootFolderName}/${PROVIDER.label}`;

  console.log(`\n3. "API Services" folder`);
  const apiServicesFolderId = await findOrCreateFolder("API Services", rootFolderId);
  const apiServicesFolderFullPath = `${rootFolderName}/API Services`;

  console.log(`\n4. Creating ${PROVIDER.label} OAuth2 connection`);
  const connectionXml = buildNewOAuth2ConnectionXml(`${PROVIDER.label} HTTP Client Connection`, providerFolderId, PROVIDER.label, providerFolderFullPath);
  const connectionId = extractComponentId(
    assertOk("Create connection", await boomiRequest("POST", "/Component", { body: connectionXml, accept: "application/xml", contentType: "application/xml" }))
  );
  console.log(`  connectionId = ${connectionId}`);

  console.log(`\n5. Creating ${PROVIDER.label} HTTP send operation`);
  const operationXml = buildNewHttpOperationXml(`${PROVIDER.label} HTTP Send Operation`, providerFolderId, PROVIDER.label, providerFolderFullPath);
  const operationId = extractComponentId(
    assertOk("Create operation", await boomiRequest("POST", "/Component", { body: operationXml, accept: "application/xml", contentType: "application/xml" }))
  );
  console.log(`  operationId = ${operationId}`);

  console.log(`\n6. Creating ${PROVIDER.label} WSS listen operation`);
  const listenXml = buildNewWssListenOperationXml(`${PROVIDER.label} WSS Listen Operation`, providerFolderId, PROVIDER.label, providerFolderFullPath, PROVIDER.tag);
  const listenOperationId = extractComponentId(
    assertOk("Create listen operation", await boomiRequest("POST", "/Component", { body: listenXml, accept: "application/xml", contentType: "application/xml" }))
  );
  console.log(`  listenOperationId = ${listenOperationId}`);

  console.log(`\n7. Creating ${PROVIDER.label} template process`);
  const processXml = buildNewTemplateProcessXml(`${PROVIDER.label} Template Process`, providerFolderId, PROVIDER.label, providerFolderFullPath, connectionId, operationId, listenOperationId);
  const processId = extractComponentId(
    assertOk("Create process", await boomiRequest("POST", "/Component", { body: processXml, accept: "application/xml", contentType: "application/xml" }))
  );
  console.log(`  processId = ${processId}`);

  console.log(`\n8. Packaging the template process (not deploying it yet — same as the app's own Create Template)`);
  await packageComponent("Template process", processId);

  console.log(`\n9. Creating the API Service (webservice) component, seeded with the "${INITIAL_URL_PATH}" route`);
  const webserviceName = `${rootFolderName} API Service`;
  const webserviceXml = buildNewWebserviceXml(webserviceName, apiServicesFolderId, "API Services", apiServicesFolderFullPath, ACCOUNT_ID, {
    processId,
    objectName: PROVIDER.tag,
    urlPath: INITIAL_URL_PATH
  });
  const webserviceComponentId = extractComponentId(
    assertOk("Create webservice", await boomiRequest("POST", "/Component", { body: webserviceXml, accept: "application/xml", contentType: "application/xml" }))
  );
  console.log(`  webserviceComponentId = ${webserviceComponentId}`);

  console.log(`\n10. Finding the "${ENVIRONMENT_CLASSIFICATION}" environment`);
  const environmentId = await findEnvironmentId();

  console.log(`\n11. Packaging + deploying the API Service`);
  const packageId = await packageComponent("API Service", webserviceComponentId);
  await deployPackage("API Service", environmentId, packageId);

  console.log(`\nDone. Account "${ACCOUNT_ID}" now has a deployed API Service (urlPath="${ACCOUNT_ID}") with one seed route:`);
  console.log(`  POST .../${ACCOUNT_ID}/salesforce/${INITIAL_URL_PATH} -> process ${processId} (no credentials yet)`);
  console.log(`\nNext: reload the Custom UI — "Create Template" should now get past "No deployed webservice components found."`);
  console.log(`Note: only "${PROVIDER.tag}" has a seed route. The first-ever template for any other provider (Xero, Dynamics 365) will still`);
  console.log(`hit "No existing API route found..." until it gets a seed route the same way this script gave Salesforce one.`);
}

main().catch((error) => {
  console.error("\nBootstrap failed:", error.message || error);
  process.exitCode = 1;
});
