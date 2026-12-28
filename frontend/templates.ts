// Process and connection templates: the Salesforce and Microsoft upload scripts,
// the blueprint for a new template, and the connection defaults kept inside a script.
// No screen code and no shared state. Moved out of index.ts unchanged.

import type {
  MicrosoftConnectionInfo,
  MicrosoftTemplateSettings,
  OAuthField,
  Provider,
  TemplateBlueprint
} from "./types";
import {
  escapeXmlText,
  extractOAuthEncryptedStatus,
  extractOAuthFields,
  findElementByLocalNames,
  parseXmlDocument
} from "./boomi-xml";

// "Create Connection" builds a new process by copying a template process,
// the same way Copy Process copies a selected one. Set a provider tag to the
// component id of a dedicated template process to use that instead of the
// default, which is the first process the gateway already routes to for that
// provider — e.g. { salesforce: "3f2a…" }.
export const TEMPLATE_PROCESS_IDS: Record<string, string> = {};

// "Create Connection" picks its own provider rather than following the
// dropdown above it. Each tag has to match the objectName the gateway's
// routes use for that provider, which is also its OpenAPI tag.
export const CREATE_CONNECTION_PROVIDERS: Provider[] = [
  { tag: "salesforce", label: "Salesforce" },
  { tag: "xero", label: "Xero" },
  // Microsoft: one template per API. Graph puts the file in a SharePoint
  // document library; Dataverse stores it as a Note on a Dynamics record.
  { tag: "dynamics365graph", label: "Dynamics 365 Graph" },
  { tag: "dynamics365dataverse", label: "Dynamics 365 Dataverse" }
];

// Template connections are created credential-less on purpose: real OAuth2
// values are filled in per customer, later, through the same connector
// editor Create Connection already uses (buildUpdatedConnectionXml) —
// exactly why buildCopyConnectionXml (above) strips credentials from copies
// too. url is left blank here for the same reason; the person authoring the
// template fills in the provider's real endpoint by hand afterwards.
// What every account's copy of a provider's connection shares, so the
// template is ready to test without retyping it: the generic login host
// endpoints and scope. The org-specific part (the connection url, client id
// and secret) stays empty for each account to fill; the generic Salesforce
// hosts are swapped for the org's own at run time (resolveProviderOAuthUrl).
export const NEW_CONNECTION_OAUTH2_DEFAULTS: Record<string, { authorizeUrl: string; tokenUrl: string; scope: string }> = {
  salesforce: {
    authorizeUrl: "https://login.salesforce.com/services/oauth2/authorize",
    tokenUrl: "https://login.salesforce.com/services/oauth2/token",
    scope: "api refresh_token"
  }
};

// Verbatim from the Salesforce ContentVersion-upload template: builds the
// multipart/form-data body by hand (title/filename/accountId/boundary),
// then sets the "sf_content_type" DDP the operation's Content-Type header
// is meant to pick up. Not templated per provider/customer — kept exactly
// as supplied, CRLF entities included, since Boomi stores it as literal
// script text either way.
export const SALESFORCE_TEMPLATE_UPLOAD_SCRIPT =
  "import java.nio.charset.StandardCharsets&#xD;\nimport java.io.ByteArrayOutputStream&#xD;\nimport java.io.ByteArrayInputStream&#xD;\n&#xD;\nString esc(String s) {&#xD;\n    if (s == null) return \"\"&#xD;\n    return s.replace(\"\\\\\", \"\\\\\\\\\").replace(\"\\\"\", \"\\\\\\\"\")&#xD;\n}&#xD;\n&#xD;\nbyte[] readAllBytes(InputStream input) {&#xD;\n    ByteArrayOutputStream buffer = new ByteArrayOutputStream()&#xD;\n    byte[] chunk = new byte[8192]&#xD;\n    int read&#xD;\n    while ((read = input.read(chunk)) != -1) {&#xD;\n        buffer.write(chunk, 0, read)&#xD;\n    }&#xD;\n    return buffer.toByteArray()&#xD;\n}&#xD;\n&#xD;\nString safeFileName(String rawName) {&#xD;\n    if (rawName == null || rawName.trim().isEmpty()) return \"upload.pdf\"&#xD;\n    String v = rawName.trim()&#xD;\n    v = v.replace(\"\\\\\", \"/\")&#xD;\n    if (v.contains(\"/\")) v = v.substring(v.lastIndexOf(\"/\") + 1)&#xD;\n    return v&#xD;\n}&#xD;\n&#xD;\nString titleFromFileName(String fileName) {&#xD;\n    int dot = fileName.lastIndexOf(\".\")&#xD;\n    return (dot &gt; 0) ? fileName.substring(0, dot) : fileName&#xD;\n}&#xD;\n&#xD;\nfor (int i = 0; i &lt; dataContext.getDataCount(); i++) {&#xD;\n    InputStream input = dataContext.getStream(i)&#xD;\n    Properties props = dataContext.getProperties(i)&#xD;\n&#xD;\n    String boundary  = \"boomiboundary123\"&#xD;\n    String accountId = props.getProperty(\"document.dynamic.userdefined.inheader_X-WSS-accountId\", props.getProperty(\"document.dynamic.userdefined.inheader_x-wss-accountid\", props.getProperty(\"document.dynamic.userdefined.X-WSS-accountId\", \"\"))).trim()&#xD;\n    String crlf      = \"\\r\\n\"&#xD;\n&#xD;\n    // Read inbound header (with fallbacks)&#xD;\n    String rawHeaderFileName =&#xD;\n        props.getProperty(\"document.dynamic.userdefined.inheader_X-WSS-fileName\",&#xD;\n        props.getProperty(\"document.dynamic.userdefined.inheader_x-wss-filename\",&#xD;\n        props.getProperty(\"document.dynamic.userdefined.X-WSS-fileName\", \"upload.pdf\")))&#xD;\n&#xD;\n    String fileName = safeFileName(rawHeaderFileName)&#xD;\n    String title    = titleFromFileName(fileName)&#xD;\n&#xD;\n    byte[] fileBytes = readAllBytes(input)&#xD;\n&#xD;\n    String entityJson =&#xD;\n        \"{\\\"Title\\\":\\\"\" + esc(title) +&#xD;\n        \"\\\",\\\"PathOnClient\\\":\\\"\" + esc(fileName) +&#xD;\n        (accountId ? \"\\\",\\\"FirstPublishLocationId\\\":\\\"\" + esc(accountId) : \"\") +&#xD;\n        \"\\\",\\\"ContentLocation\\\":\\\"S\\\"}\"&#xD;\n&#xD;\n    ByteArrayOutputStream out = new ByteArrayOutputStream()&#xD;\n    def w = { String s -&gt; out.write(s.getBytes(StandardCharsets.UTF_8)) }&#xD;\n&#xD;\n    w(\"--${boundary}${crlf}\")&#xD;\n    w(\"Content-Disposition: form-data; name=\\\"entity_content\\\"${crlf}\")&#xD;\n    w(\"Content-Type: application/json${crlf}${crlf}\")&#xD;\n    w(entityJson + crlf)&#xD;\n&#xD;\n    w(\"--${boundary}${crlf}\")&#xD;\n    w(\"Content-Disposition: form-data; name=\\\"VersionData\\\"; filename=\\\"${fileName}\\\"${crlf}\")&#xD;\n    w(\"Content-Type: application/pdf${crlf}${crlf}\")&#xD;\n    out.write(fileBytes)&#xD;\n    w(crlf)&#xD;\n&#xD;\n    w(\"--${boundary}--${crlf}\")&#xD;\n&#xD;\n    String accessToken = props.getProperty(\"document.dynamic.userdefined.inheader_X-WSS-accessToken\", props.getProperty(\"document.dynamic.userdefined.inheader_x-wss-accesstoken\", props.getProperty(\"document.dynamic.userdefined.X-WSS-accessToken\", \"\"))).trim()&#xD;\n    String authValue = accessToken ? (\"Bearer \" + accessToken) : \"\"&#xD;\n    for (String n : [\"Authorization\", \"sf_authorization\"]) { props.setProperty(\"document.dynamic.userdefined.\" + n, authValue) }&#xD;\n    props.setProperty(\"document.dynamic.userdefined.sf_content_type\", \"multipart/form-data; boundary=${boundary}\")&#xD;\n    dataContext.storeStream(new ByteArrayInputStream(out.toByteArray()), props)&#xD;\n}";

export function isMicrosoftProvider(tag: string): boolean {
  return tag === "dynamics365graph" || tag === "dynamics365dataverse";
}

// Helpers both Microsoft scripts share. hdr() takes the literal
// "X-WSS-<Name>" so the upload test can still discover the header names
// from the script text (extractDynamicHeaderNames).
// Boomi's "groovy" script language is Groovy 1.5: no groovy.json, so the
// JSON is written by hand (toJson below).
export const MICROSOFT_SCRIPT_HELPERS = String.raw`import java.io.ByteArrayInputStream
import java.io.ByteArrayOutputStream
import java.net.URLEncoder

String hdr(Properties p, String name, String fallback) {
    String v = p.getProperty("document.dynamic.userdefined.inheader_" + name,
        p.getProperty("document.dynamic.userdefined.inheader_" + name.toLowerCase(),
        p.getProperty("document.dynamic.userdefined." + name, "")))
    v = (v == null) ? "" : v.trim()
    return v ? v : fallback
}

byte[] readAllBytes(InputStream input) {
    ByteArrayOutputStream buffer = new ByteArrayOutputStream()
    byte[] chunk = new byte[8192]
    int read
    while ((read = input.read(chunk)) != -1) {
        buffer.write(chunk, 0, read)
    }
    return buffer.toByteArray()
}

String safeFileName(String raw) {
    String v = (raw == null) ? "" : raw.trim().replace("\\", "/")
    if (v.contains("/")) v = v.substring(v.lastIndexOf("/") + 1)
    return v ? v : "upload.pdf"
}

String jsonString(String v) {
    StringBuilder out = new StringBuilder("\"")
    for (int i = 0; i < v.length(); i++) {
        char c = v.charAt(i)
        if (c == (char) '"') out.append("\\\"")
        else if (c == (char) '\\') out.append("\\\\")
        else if (c == (char) '\n') out.append("\\n")
        else if (c == (char) '\r') out.append("\\r")
        else if (c == (char) '\t') out.append("\\t")
        else if (c < (char) 0x20) out.append(String.format("\\u%04x", [(int) c] as Object[]))
        else out.append(c)
    }
    return out.append("\"").toString()
}

String toJson(Object v) {
    if (v == null) return "null"
    if (v instanceof Map) {
        List parts = []
        v.each { k, x -> parts.add(jsonString(String.valueOf(k)) + ":" + toJson(x)) }
        return "{" + parts.join(",") + "}"
    }
    if (v instanceof List) {
        List parts = []
        v.each { x -> parts.add(toJson(x)) }
        return "[" + parts.join(",") + "]"
    }
    return jsonString(String.valueOf(v))
}

String mimeType(String fileName) {
    String ext = fileName.contains(".") ? fileName.substring(fileName.lastIndexOf(".") + 1).toLowerCase() : ""
    Map types = [pdf: "application/pdf", txt: "text/plain", csv: "text/csv", png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg",
        gif: "image/gif", doc: "application/msword", xls: "application/vnd.ms-excel",
        docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"]
    return types[ext] ?: "application/octet-stream"
}
`;

// X-WSS-site: the SharePoint site: contoso.sharepoint.com (the root site),
// contoso.sharepoint.com/sites/Sales, or https://contoso.sharepoint.com/sites/Sales
// (its default document library is used). A bare host is addressed as
// /sites/root: Graph misreads /sites/{host}/drive/root:/...:/content.
// X-WSS-folderPath: folder inside that library, e.g. "Dynamics Test".
export const MICROSOFT_GRAPH_UPLOAD_SCRIPT = String.raw`
String siteRef(String raw) {
    String s = raw.trim().replaceFirst('^https?://', '').replaceAll('/+$', '')
    if (!s) return 'root'
    if (s.contains(':')) return s
    List parts = s.split('/').findAll { it }
    if (parts.size() < 3) return 'root'
    return parts[0] + ':/' + parts[1] + '/' + URLEncoder.encode(parts[2], 'UTF-8').replace('+', '%20') + ':'
}

String encodePath(String path) {
    return path.split("/").findAll { it }.collect { URLEncoder.encode(it, "UTF-8").replace("+", "%20") }.join("/")
}

for (int i = 0; i < dataContext.getDataCount(); i++) {
    InputStream input = dataContext.getStream(i)
    Properties props = dataContext.getProperties(i)

    String fileName = safeFileName(hdr(props, "X-WSS-fileName", "upload.pdf"))
    String site = hdr(props, "X-WSS-site", "")
    String folder = hdr(props, "X-WSS-folderPath", "")
    String itemPath = encodePath((folder ? folder + "/" : "") + fileName)
    String url = "/sites/" + siteRef(site) + "/drive/root:/" + itemPath + ":/content?@microsoft.graph.conflictBehavior=replace"

    byte[] fileBytes = readAllBytes(input)
    Map request = [id: "1", method: "PUT", url: url, headers: ["Content-Type": mimeType(fileName)], body: fileBytes.encodeBase64().toString()]
    String body = toJson([requests: [request]])

    dataContext.storeStream(new ByteArrayInputStream(body.getBytes("UTF-8")), props)
}
`;

// X-WSS-recordId: the record the Note is attached to (its GUID).
// X-WSS-entity: that record's table, e.g. account (default), contact, lead.
// The note's text names the Boomi user who sent the file: every caller logs
// in to the gateway with their own Boomi user and token, so this is proven
// by the login, not claimed by a header. Only the user name is read, never
// the token.
export const MICROSOFT_DATAVERSE_UPLOAD_SCRIPT = String.raw`
String uploaderOf(Properties p) {
    for (String key : p.stringPropertyNames()) {
        if (key.toLowerCase().endsWith("authenticated_user")) {
            String v = p.getProperty(key)
            if (v != null && v.trim()) return v.trim()
        }
    }
    String auth = hdr(p, "Authorization", "")
    if (auth.toLowerCase().startsWith("basic ")) {
        try {
            String pair = new String(auth.substring(6).trim().decodeBase64(), "UTF-8")
            int colon = pair.indexOf(":")
            if (colon > 0) return pair.substring(0, colon)
        } catch (Exception ignored) {
        }
    }
    return ""
}

String uploadNote(Properties p) {
    String who = uploaderOf(p)
    if (who) return "Uploaded by " + who + " through Boomi"
    List names = []
    for (String key : p.stringPropertyNames()) {
        if (key.toLowerCase().contains("user") || key.toLowerCase().contains("auth")) names.add(key)
    }
    return "Uploaded through Boomi (the caller's user name was not passed" + (names ? "; properties: " + names.join(", ") : "") + ")"
}

String entitySetOf(String entity) {
    if (entity.endsWith("y") && !entity.endsWith("ey")) return entity.substring(0, entity.length() - 1) + "ies"
    if (entity.endsWith("s")) return entity + "es"
    return entity + "s"
}

for (int i = 0; i < dataContext.getDataCount(); i++) {
    InputStream input = dataContext.getStream(i)
    Properties props = dataContext.getProperties(i)

    String fileName = safeFileName(hdr(props, "X-WSS-fileName", "upload.pdf"))
    String recordId = hdr(props, "X-WSS-recordId", "").replaceAll("[{}]", "")
    String entity = hdr(props, "X-WSS-entity", "account").toLowerCase()
    String title = fileName.contains(".") ? fileName.substring(0, fileName.lastIndexOf(".")) : fileName

    byte[] fileBytes = readAllBytes(input)
    Map note = [subject: title, notetext: uploadNote(props), filename: fileName, mimetype: mimeType(fileName), documentbody: fileBytes.encodeBase64().toString()]
    if (recordId) {
        note.put("objectid_" + entity + "@odata.bind", "/" + entitySetOf(entity) + "(" + recordId + ")")
    }
    String body = toJson(note)

    dataContext.storeStream(new ByteArrayInputStream(body.getBytes("UTF-8")), props)
}
`;

// What a new template is made of, per provider. Salesforce and Xero keep the
// original shape (authorization-code grant, multipart upload).
export function buildTemplateBlueprint(providerTag: string, microsoft?: MicrosoftTemplateSettings): TemplateBlueprint {
  if (isMicrosoftProvider(providerTag)) {
    if (!microsoft) {
      throw new Error("Enter the Microsoft tenant ID and client ID.");
    }
    const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(microsoft.tenantId)}/oauth2/v2.0/token`;
    if (providerTag === "dynamics365graph") {
      return {
        connection: {
          grantType: "client_credentials",
          url: "https://graph.microsoft.com/v1.0/$batch",
          authorizeUrl: "",
          tokenUrl,
          scope: "https://graph.microsoft.com/.default",
          clientId: microsoft.clientId
        },
        operation: { dataContentType: "application/json", staticHeaders: [["Accept", "application/json"]] },
        script: escapeXmlText(MICROSOFT_SCRIPT_HELPERS + MICROSOFT_GRAPH_UPLOAD_SCRIPT),
        usesGenerate: false
      };
    }
    return {
      connection: {
        grantType: "client_credentials",
        // return=representation (below) makes Dataverse answer with the new
        // Note's id instead of an empty 204; $select keeps the file out of it.
        url: `${microsoft.orgUrl}/api/data/v9.2/annotations?$select=annotationid,filename,subject`,
        authorizeUrl: "",
        tokenUrl,
        scope: `${microsoft.orgUrl}/.default`,
        clientId: microsoft.clientId
      },
      operation: {
        dataContentType: "application/json",
        staticHeaders: [
          ["Accept", "application/json"],
          ["OData-Version", "4.0"],
          ["Prefer", "return=representation"]
        ]
      },
      script: escapeXmlText(MICROSOFT_SCRIPT_HELPERS + MICROSOFT_DATAVERSE_UPLOAD_SCRIPT),
      usesGenerate: false
    };
  }
  const defaults = NEW_CONNECTION_OAUTH2_DEFAULTS[providerTag] || { authorizeUrl: "", tokenUrl: "", scope: "" };
  return {
    connection: { grantType: "code", url: "", authorizeUrl: defaults.authorizeUrl, tokenUrl: defaults.tokenUrl, scope: defaults.scope, clientId: "" },
    operation: { dataContentType: "multipart/form-data; boundary=boomiboundary123", staticHeaders: [] },
    script: SALESFORCE_TEMPLATE_UPLOAD_SCRIPT,
    usesGenerate: true
  };
}

export const ENTRA_APP_LIST_URL = "https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade";

export const entraAppUrl = (clientId: string, page: "Overview" | "Credentials" | "CallAnAPI"): string =>
  `https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationMenuBlade/~/${page}/appId/${encodeURIComponent(clientId)}`;

export const POWER_PLATFORM_ENVIRONMENTS_URL = "https://admin.powerplatform.microsoft.com/environments";

// Reads what a Microsoft (client credentials) connection already holds;
// null for any other connection.
export function readMicrosoftConnectionInfo(connectionXml: string | null): MicrosoftConnectionInfo | null {
  if (!connectionXml || !/grantType="client_credentials"/.test(connectionXml) || !/login\.microsoftonline\.com/i.test(connectionXml)) {
    return null;
  }
  const doc = parseXmlDocument(connectionXml);
  const credentials = findElementByLocalNames(doc, ["credentials"]);
  const tokenEndpoint = findElementByLocalNames(doc, ["accessTokenEndpoint"]);
  const scopeEl = findElementByLocalNames(doc, ["scope"]);
  const tokenUrl = tokenEndpoint ? tokenEndpoint.getAttribute("url") || "" : "";
  const scope = scopeEl ? (scopeEl.textContent || "").trim() : "";
  const tenantMatch = /login\.microsoftonline\.com\/([^/]+)\//i.exec(tokenUrl);
  const orgMatch = /^(https:\/\/[^/]+\.dynamics\.com)/i.exec(scope);
  return {
    kind: /graph\.microsoft\.com/i.test(scope) ? "graph" : "dataverse",
    tenantId: tenantMatch ? decodeURIComponent(tenantMatch[1]) : "",
    clientId: credentials ? (credentials.getAttribute("clientId") || "").trim() : "",
    orgUrl: orgMatch ? orgMatch[1] : "",
    secretSet: extractOAuthEncryptedStatus(connectionXml).clientSecretIsSet
  };
}

// Dataverse table name -> its Web API entity set (same rule as the upload
// script's entitySetOf) and the column holding a record's display name.
export function dataverseEntitySet(entity: string): string {
  if (entity.endsWith("y") && !entity.endsWith("ey")) return `${entity.slice(0, -1)}ies`;
  if (entity.endsWith("s")) return `${entity}es`;
  return `${entity}s`;
}

export const DATAVERSE_NAME_COLUMNS: Record<string, string> = { account: "name", contact: "fullname", lead: "fullname", opportunity: "name" };

// Placeholders for the upload test's X-WSS-* fields of the Microsoft scripts.
export const UPLOAD_HEADER_HINTS: Record<string, string> = {
  site: "SharePoint site: contoso.sharepoint.com (root site) or contoso.sharepoint.com/sites/Sales",
  folderPath: "Folder in its Documents library, e.g. Dynamics Test (empty = top level)",
  recordId: "Record GUID: open the record in Dynamics, copy id= from its address",
  entity: "Record's table: account (default), contact, lead, opportunity…",
  fileName: "Name to save the file as (default: the picked file's name)"
};

// The process shell itself: Listen -> Custom Scripting (multipart build) ->
// HTTP Send -> Return Documents. Shape layout/ids/coordinates match the
// Salesforce template process supplied by hand; only name, folder, and the
// new connection/operation ids are parameterized.
export function buildNewTemplateProcessXml(
  name: string,
  folderId: string,
  folderName: string,
  folderFullPath: string,
  connectionId: string,
  operationId: string,
  listenOperationId: string,
  script: string = SALESFORCE_TEMPLATE_UPLOAD_SCRIPT
): string {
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
                                    <script>${script}</script>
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

// Reads one value out of the panel's current inputs by where it came from in
// the connection XML.
export function findConnectorValue(values: OAuthField[], source: OAuthField["source"], attribute: string): string {
  const field = values.find((entry) => entry.source === source && entry.attribute === attribute);
  return field ? field.value.trim() : "";
}

// The current script for a Microsoft template whose stored script differs
// from it (older version); null when it is up to date or not Microsoft.
export function currentMicrosoftScriptFor(scriptText: string): string | null {
  const current = /X-WSS-recordId/.test(scriptText)
    ? MICROSOFT_SCRIPT_HELPERS + MICROSOFT_DATAVERSE_UPLOAD_SCRIPT
    : /X-WSS-site/.test(scriptText)
      ? MICROSOFT_SCRIPT_HELPERS + MICROSOFT_GRAPH_UPLOAD_SCRIPT
      : null;
  const normalise = (text: string): string => text.replace(CONNECTION_DEFAULTS_BLOCK, "").replace(/\s+/g, " ").trim();
  return current && normalise(current) !== normalise(scriptText) ? current : null;
}

// Per-connection defaults. Connections made from one template share its
// connector (one license), but each has its own process, so its upload
// script can carry its own defaults: a table/record or site/folder used
// when a request leaves that X-WSS-* header out, and a file name prefix.
// They live in two marked lines inside the script's per-document loop.
export const CONNECTION_DEFAULTS_MARK = "// ind1-connection-defaults:";

export const CONNECTION_DEFAULTS_END = "// ind1-connection-defaults-end";

export const CONNECTION_DEFAULTS_BLOCK = /\n[ \t]*\/\/ ind1-connection-defaults:[^\n]*\n[^\n]*\/\/ ind1-connection-defaults-end[^\n]*/g;

export const CONNECTION_DEFAULTS_ANCHOR = /Properties props = dataContext\.getProperties\(i\)[^\n]*/;

export function supportsConnectionDefaults(scriptText: string): boolean {
  return /String hdr\(Properties /.test(scriptText) && CONNECTION_DEFAULTS_ANCHOR.test(scriptText);
}

export function readConnectionDefaults(scriptText: string): Record<string, string> {
  const line = scriptText.split("\n").find((text) => text.includes(CONNECTION_DEFAULTS_MARK));
  if (!line) {
    return {};
  }
  try {
    const parsed: unknown = JSON.parse(line.slice(line.indexOf(CONNECTION_DEFAULTS_MARK) + CONNECTION_DEFAULTS_MARK.length).trim());
    return parsed && typeof parsed === "object" ? (parsed as Record<string, string>) : {};
  } catch {
    return {};
  }
}

// Single-quoted Groovy strings: no ${} interpolation to worry about.
export function groovyString(value: string): string {
  return `'${value.replace(/\\/g, "\\\\").replace(/'/g, "\\'")}'`;
}

export function applyConnectionDefaults(scriptText: string, defaults: Record<string, string>): string {
  const clean = scriptText.replace(CONNECTION_DEFAULTS_BLOCK, "");
  const values: Record<string, string> = {};
  Object.keys(defaults).forEach((key) => {
    const value = (defaults[key] || "").replace(/[\r\n]+/g, " ").trim();
    if (value) {
      values[key] = value;
    }
  });
  if (!Object.keys(values).length) {
    return clean;
  }
  if (!CONNECTION_DEFAULTS_ANCHOR.test(clean)) {
    throw new Error("This connection's upload script has no place for defaults.");
  }
  const headerEntries = Object.keys(values).filter((key) => key !== "namePrefix");
  const map = headerEntries.length ? `[${headerEntries.map((key) => `${groovyString(key)}: ${groovyString(values[key])}`).join(", ")}]` : "[:]";
  const code =
    `Map ind1Defaults = ${map}; ` +
    `for (Object k : ind1Defaults.keySet()) { if (!hdr(props, "X-WSS-" + k, "")) props.setProperty("document.dynamic.userdefined.inheader_X-WSS-" + k, String.valueOf(ind1Defaults.get(k))) }; ` +
    `String ind1Prefix = ${groovyString(values.namePrefix || "")}; String ind1Name = hdr(props, "X-WSS-fileName", ""); ` +
    `if (ind1Prefix && ind1Name && !ind1Name.startsWith(ind1Prefix)) props.setProperty("document.dynamic.userdefined.inheader_X-WSS-fileName", ind1Prefix + ind1Name)`;
  return clean.replace(
    CONNECTION_DEFAULTS_ANCHOR,
    (anchor) => `${anchor}\n    ${CONNECTION_DEFAULTS_MARK} ${JSON.stringify(values)}\n    ${code} ${CONNECTION_DEFAULTS_END}`
  );
}

// The current script, keeping this connection's own defaults.
export function upgradeScriptKeepingDefaults(script: string): string {
  const fresh = currentMicrosoftScriptFor(script);
  return fresh ? applyConnectionDefaults(fresh, readConnectionDefaults(script)) : script;
}

// What still has to be done on a template's connection before connections can
// share it; "" when it is ready. "Saved" is all Boomi reveals: whether the
// credentials work is what the template's Test Upload is for.
export function describeMissingTemplateSetup(connectionXml: string): string {
  let fields: OAuthField[];
  try {
    fields = extractOAuthFields(connectionXml);
  } catch {
    return ""; // No OAuth 2.0 block: nothing to save.
  }
  const status = extractOAuthEncryptedStatus(connectionXml);
  if (!findConnectorValue(fields, "httpSettings", "url")) {
    return "no Connection URL saved";
  }
  if (/grantType="client_credentials"/.test(connectionXml)) {
    return status.clientSecretIsSet ? "" : "no client secret saved";
  }
  return status.accessTokenIsSet ? "" : "token not generated in Boomi yet";
}
