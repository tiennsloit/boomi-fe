// Reading and building Boomi component XML.
// No screen code and no shared state: every function works only on its arguments.
// Moved out of index.ts unchanged.

import type { OAuthEncryptedStatus, OAuthField, TemplateBlueprint } from "./types";

export const OAUTH_ACCESS_TOKEN_PATH = "//HttpSettings/OAuth2Settings/credentials/@accessToken";

export const OAUTH_CLIENT_SECRET_PATH = "//HttpSettings/OAuth2Settings/credentials/@clientSecret";

// Boomi never returns real plaintext for these two — the GET value is
// already the encrypted-at-rest blob. Resubmitting it unchanged on POST
// still gets treated as "here is a new plaintext secret" and re-encrypted
// into a different value every time, corrupting the credential. Only send
// a value for these when the user actually typed a new one.
export const ENCRYPTED_CREDENTIAL_ATTRIBUTES = new Set(["accessToken", "clientSecret"]);

// How a new template authenticates to the provider.
//  true  = Boomi's own OAuth2 connector holds and refreshes the token: the
//          connection is OAUTH2 and the HTTP operation sends no Authorization
//          header of its own. Callers of the gateway need only Boomi credentials.
//  false = the earlier workaround: connection auth NONE, and the caller passes
//          the provider token in X-WSS-accessToken, which the process turns
//          into an Authorization header.
const BOOMI_NATIVE_OAUTH2 = true;

// Boomi never returns a saved secret or token, so those inputs load empty,
// which reads as "missing". Say in the placeholder what is really there.
// The value stays empty on purpose: empty means "keep the stored one" on
// Update, and anything typed replaces it.
export function applyStoredCredentialPlaceholders(fields: OAuthField[], inputs: HTMLInputElement[], connectionXml: string | null): void {
  if (!connectionXml) {
    return;
  }
  const status = extractOAuthEncryptedStatus(connectionXml);
  const credentialsEl = findElementByLocalNames(parseXmlDocument(connectionXml), ["credentials"]);
  const sharesTemplateToken = !status.accessTokenIsSet && !!(credentialsEl && (credentialsEl.getAttribute("accessTokenKey") || "").trim());
  const stored = "••••••••  Saved in Boomi (hidden). Leave empty to keep it.";

  fields.forEach((field, index) => {
    const input = inputs[index];
    if (!input || field.source !== "credentials" || input.value) {
      return;
    }
    // accessToken is not shown as a setting; its token status line says
    // where the token is.
    let text = "";
    if (field.attribute === "clientSecret") {
      // Client credentials (Microsoft): Boomi fetches its own token with
      // this secret, so it is always needed and never "shared".
      const clientCredentials = /grantType="client_credentials"/.test(connectionXml);
      text = status.clientSecretIsSet
        ? stored
        : clientCredentials
          ? "Required: paste the app's client secret Value (see the Microsoft setup guide above), then Update."
          : sharesTemplateToken
            ? "Not needed here: this connection uses its template's token."
            : "";
    }
    if (text) {
      input.placeholder = text;
      input.title = text;
    }
  });
}

// The connection's own URL (HttpSettings url), e.g. the Salesforce
// ContentVersion endpoint the gateway's process posts to.
export function readConnectionUrl(connectionXml: string | null): string {
  if (!connectionXml) {
    return "";
  }
  const httpSettings = findElementByLocalNames(parseXmlDocument(connectionXml), ["HttpSettings"]);
  return httpSettings ? (httpSettings.getAttribute("url") || "").trim() : "";
}

// Strips componentId (a create request must not carry one) and applies the
// new name, leaving every other attribute/shape as fetched. Both the process
// copy and the connector copy start from this.
function prepareComponentCopyDocument(xmlText: string, newName: string): Document {
  const doc = parseXmlDocument(xmlText);
  const root = doc.documentElement;

  if (!root) {
    throw new Error("Component XML has no root element.");
  }

  root.removeAttribute("componentId");
  root.setAttribute("name", newName);

  return doc;
}

// Every connectorAction that pointed at the source connection is repointed
// at the copy's own connection, so editing the copy's credentials can never
// reach the process it was copied from.
export function buildCopyProcessXml(
  xmlText: string,
  newName: string,
  sourceConnectionId: string | null,
  newConnectionId: string | null,
  origin?: { mode: "create" | "copy"; name: string; id: string }
): string {
  const doc = prepareComponentCopyDocument(xmlText, newName);

  // Boomi keeps no "copied from" link, so the copy says it in its own
  // description; Load Connection reads it back (readProcessOrigin).
  if (origin && doc.documentElement) {
    const root = doc.documentElement;
    let description = Array.from(root.children).find((child) => (child.localName || "").toLowerCase() === "description");
    if (!description) {
      description = doc.createElementNS(root.namespaceURI, root.prefix ? `${root.prefix}:description` : "description");
      root.insertBefore(description, root.firstElementChild);
    }
    description.textContent = formatProcessOrigin(origin.mode, origin.name, origin.id);
  }

  if (sourceConnectionId && newConnectionId) {
    collectElementsByLocalName(doc, "connectoraction").forEach((element) => {
      if (element.getAttribute("connectionId") === sourceConnectionId) {
        element.setAttribute("connectionId", newConnectionId);
      }
    });
  }

  return serializeXmlNode(doc);
}

// Boomi treats a submitted accessToken/clientSecret as fresh plaintext, so
// carrying the source's encrypted-at-rest blobs into the copy would store an
// unusable credential. They are dropped here — along with the
// <bns:encryptedValues> flags describing them — and typed back in by hand in
// the copy panel's connector stage.
export function buildCopyConnectionXml(xmlText: string, newName: string): string {
  const doc = prepareComponentCopyDocument(xmlText, newName);

  collectElementsByLocalName(doc, "encryptedvalues").forEach((element) => {
    if (element.parentNode) {
      element.parentNode.removeChild(element);
    }
  });

  const credentials = findElementByLocalNames(doc, ["credentials"]);
  if (credentials) {
    ENCRYPTED_CREDENTIAL_ATTRIBUTES.forEach((attribute) => {
      credentials.removeAttribute(attribute);
    });
  }

  return serializeXmlNode(doc);
}

// Every process needs a Listen shape pointing at a real "Web Services
// Server" connector-action component — there is no account-wide shared one
// (verified against a second, brand-new account: the id every existing
// template on the original account points at turned out to belong to that
// account only, not to Boomi generally — BOOMI_SHARED_WEB_SERVER_ATOM_ID
// above has the same account-specific shape). Create Template authors a
// fresh one per template rather than trying to discover/reuse an existing
// one, since discovery would need a gateway route to search from, which a
// brand-new provider/account may not have yet. The only real prerequisite
// is that the atom's Shared Web Server is already configured — true for
// every account with a working API gateway already.
export function buildNewWssListenOperationXml(
  name: string,
  folderId: string,
  folderName: string,
  folderFullPath: string,
  objectName: string
): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="connector-action" subType="wss">
    <bns:description></bns:description>
    <bns:object>
        <Operation xmlns="">
            <Archiving directory="" enabled="false"/>
            <Configuration>
                <WebServicesServerListenAction inputType="singledata" mediaType="application/binary" objectName="${objectName}" operationType="GET" outputType="singledata"/>
            </Configuration>
            <Tracking>
                <TrackedFields/>
            </Tracking>
            <Caching/>
        </Operation>
    </bns:object>
</bns:Component>`;
}

// Authentication is NONE on purpose: with OAUTH2 the HTTP connector hung for
// ~2 minutes without sending the request. The OAuth2 fields below still hold
// the credentials the Settings tab edits; the process script adds the
// Authorization header from the X-WSS-accessToken request header instead.
export function buildNewOAuth2ConnectionXml(
  name: string,
  folderId: string,
  folderName: string,
  folderFullPath: string,
  settings: TemplateBlueprint["connection"]
): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="connector-settings" subType="http">
    <bns:encryptedValues/>
    <bns:description></bns:description>
    <bns:object>
        <HttpSettings xmlns="" authenticationType="${BOOMI_NATIVE_OAUTH2 ? "OAUTH2" : "NONE"}" url="${escapeXmlAttr(settings.url)}">
            <AuthSettings user=""/>
            <OAuthSettings accessToken="" accessTokenURL="" authorizationURL="" consumerKey="" realm="" requestTokenURL="" signatureMethod="SHA256" suppressBlankAccessToken="false"/>
            <OAuth2Settings grantType="${escapeXmlAttr(settings.grantType)}" refreshAuthScheme="req_body_params_auth">
                <credentials accessToken="" accessTokenKey="" clientId="${escapeXmlAttr(settings.clientId)}" clientSecret=""/>
                <authorizationTokenEndpoint url="${escapeXmlAttr(settings.authorizeUrl)}">
                    <sslOptions/>
                </authorizationTokenEndpoint>
                <authorizationParameters>
                    <parameter name="" value=""/>
                </authorizationParameters>
                <accessTokenEndpoint url="${escapeXmlAttr(settings.tokenUrl)}">
                    <sslOptions/>
                </accessTokenEndpoint>
                <accessTokenParameters/>
                <scope>${escapeXmlText(settings.scope)}</scope>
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

// NONE/NONE profiles because the process's own Groovy step builds the
// multipart body itself; nothing here reshapes it. The Content-Type is fixed
// to that body's boundary (boomiboundary123), since a variable Content-Type
// header never took effect and the operation default (application/json) was
// sent instead. Authorization is a variable header filled from the DDPs the
// script sets (verified against a request catcher: it arrives as
// "Authorization: Bearer <X-WSS-accessToken>"). The connection uses auth
// NONE because the connector's own OAuth2 step hung for ~2 minutes and sent
// nothing.
export function buildNewHttpOperationXml(
  name: string,
  folderId: string,
  folderName: string,
  folderFullPath: string,
  settings: TemplateBlueprint["operation"]
): string {
  const fixedHeaders = settings.staticHeaders
    .map(([headerName, value], index) => `<header headerName="${escapeXmlAttr(headerName)}" headerValue="${escapeXmlAttr(value)}" isVariable="false" key="${2000001 + index}"/>`)
    .join("");
  const variableHeaders = BOOMI_NATIVE_OAUTH2 ? "" : `<header headerName="Authorization" headerValue="" isVariable="true" key="1000001"/>`;
  const requestHeaders = fixedHeaders || variableHeaders ? `<requestHeaders>${variableHeaders}${fixedHeaders}</requestHeaders>` : "<requestHeaders/>";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="connector-action" subType="http">
    <bns:description></bns:description>
    <bns:object>
        <Operation xmlns="">
            <Archiving directory="" enabled="false"/>
            <Configuration>
                <HttpSendAction dataContentType="${escapeXmlAttr(settings.dataContentType)}" followRedirects="false" methodType="POST" requestProfileType="NONE" responseProfileType="NONE" requestProfile="" responseProfile="" returnErrors="true" returnMimeResponse="false" returnResponses="true">
                    ${requestHeaders}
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

export function escapeXmlText(value: string): string {
  return value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function escapeXmlAttr(value: string): string {
  return escapeXmlText(value).replace(/"/g, "&quot;");
}

// Boomi assigns the new id and returns the created Component's XML
// representation as the create response body.
export function extractComponentId(xmlText: string): string {
  const doc = parseXmlDocument(xmlText);
  const componentId = doc.documentElement ? doc.documentElement.getAttribute("componentId") : null;

  if (!componentId) {
    throw new Error("Component ID not found in create-component response.");
  }

  return componentId;
}

// A brand-new, route-less API Service (webservice) component. Routes are
// added afterwards by buildAddApiRouteXml as providers publish endpoints, so
// this starts as an empty <restApi> the providers all reuse. <metaInfo>
// carries the Published API Title / Version Number: both are required, and
// without them the gateway deploys the service but serves none of it (404).
export function buildApiServiceWebserviceXml(
  name: string,
  folderId: string,
  folderName: string,
  folderFullPath: string,
  urlPath: string
): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<bns:Component xmlns:bns="http://api.platform.boomi.com/" folderId="${folderId}" folderName="${folderName}" folderFullPath="${folderFullPath}" name="${name}" type="webservice">
    <bns:encryptedValues/>
    <bns:description></bns:description>
    <bns:object>
        <webservice xmlns="" urlPath="${urlPath}">
            <restApi/>
            <metaInfo contactEmail="" contactName="" contactUrl="" licenseName="" licenseUrl="" title="${name}" version="1.0">
                <description/>
                <termsOfService/>
            </metaInfo>
        </webservice>
    </bns:object>
</bns:Component>`;
}

// Each saved edit increments the component's version, so comparing versions
// says whether Boomi stored an update at all.
export function getComponentVersion(xmlText: string): string {
  const doc = parseXmlDocument(xmlText);
  return doc.documentElement ? doc.documentElement.getAttribute("version") || "" : "";
}

// Drops one <bns:encryptedValue> flag by the path it describes.
export function removeEncryptedValueEntry(doc: Document, path: string): void {
  if (!path) {
    return;
  }

  collectElementsByLocalName(doc, "encryptedvalue").forEach((element) => {
    if ((element.getAttribute("path") || "").trim() !== path) {
      return;
    }

    if (element.parentNode) {
      element.parentNode.removeChild(element);
    }
  });
}

export function serializeXmlNode(node: Node): string {
  return new XMLSerializer().serializeToString(node);
}

export function parseXmlDocument(xmlText: string): Document {
  const doc = new DOMParser().parseFromString(xmlText, "application/xml");
  const parserError = doc.getElementsByTagName("parsererror")[0];

  if (parserError) {
    throw new Error("Failed to parse XML response.");
  }

  return doc;
}

export function findElementByLocalNames(root: Document | Element, localNames: string[]): Element | null {
  const wanted = localNames.map((name) => name.toLowerCase());
  const elements = root.getElementsByTagName("*");

  for (let index = 0; index < elements.length; index += 1) {
    const element = elements[index];
    const localName = (element.localName || element.tagName || "").toLowerCase();
    if (wanted.indexOf(localName) >= 0) {
      return element;
    }
  }

  return null;
}

export function collectElementsByLocalName(root: Document | Element, localName: string): Element[] {
  const wanted = localName.toLowerCase();
  const elements = root.getElementsByTagName("*");
  const matches: Element[] = [];

  for (let index = 0; index < elements.length; index += 1) {
    const element = elements[index];
    if ((element.localName || element.tagName || "").toLowerCase() === wanted) {
      matches.push(element);
    }
  }

  return matches;
}

export function getFirstChildByLocalName(parent: Element, localName: string): Element | null {
  const wanted = localName.toLowerCase();
  const children = parent.getElementsByTagName("*");

  for (let index = 0; index < children.length; index += 1) {
    const child = children[index];
    const childName = (child.localName || child.tagName || "").toLowerCase();
    if (childName === wanted) {
      return child;
    }
  }

  return null;
}

export function extractConnectionId(xmlText: string): string {
  const doc = parseXmlDocument(xmlText);
  const connectorActions = doc.getElementsByTagName("*");
  let connectionId: string | null = null;

  for (let index = 0; index < connectorActions.length; index += 1) {
    const element = connectorActions[index];
    const localName = (element.localName || element.tagName || "").toLowerCase();
    if (localName !== "connectoraction") {
      continue;
    }

    connectionId = element.getAttribute("connectionId");
    if (connectionId) {
      break;
    }
  }

  if (!connectionId) {
    throw new Error("Connection ID not found in component XML.");
  }

  return connectionId;
}

// The process's Custom Scripting step embeds its Groovy source as decoded
// element text (XML entities like &gt; are unescaped by the parser), e.g.
// <dataprocessscript><script>...</script></dataprocessscript>.
export function extractProcessScriptText(processXml: string): string {
  const doc = parseXmlDocument(processXml);
  const scriptEl = findElementByLocalNames(doc, ["script"]);
  return scriptEl ? scriptEl.textContent || "" : "";
}

// Scans a process's Groovy script for
// props.getProperty("document.dynamic.userdefined.inheader_X-WSS-<Name>", ...)
// reads (and its lowercase/unprefixed fallback variants) and returns the
// distinct header names it depends on, e.g. ["fileName", "id"]. This is how
// the Test Upload File fields are discovered instead of hardcoded.
export function extractDynamicHeaderNames(scriptText: string): string[] {
  const pattern = /X-WSS-([A-Za-z][A-Za-z0-9]*)/g;
  const byLowerKey = new Map<string, string>();
  let match: RegExpExecArray | null;

  while ((match = pattern.exec(scriptText)) !== null) {
    const name = match[1];
    const lowerKey = name.toLowerCase();
    const existing = byLowerKey.get(lowerKey);

    // Prefer a mixed-case spelling ("fileName") over an all-lowercase
    // fallback variant ("filename") so the field label reads naturally.
    if (!existing || (existing === existing.toLowerCase() && name !== name.toLowerCase())) {
      byLowerKey.set(lowerKey, name);
    }
  }

  return Array.from(byLowerKey.values());
}

// Reads <bns:encryptedValues> and reports whether the accessToken and
// clientSecret credentials are actually populated on the connection.
export function extractOAuthEncryptedStatus(xmlText: string): OAuthEncryptedStatus {
  const doc = parseXmlDocument(xmlText);
  const elements = doc.getElementsByTagName("*");
  let accessTokenIsSet = false;
  let clientSecretIsSet = false;

  for (let index = 0; index < elements.length; index += 1) {
    const element = elements[index];
    const localName = (element.localName || element.tagName || "").toLowerCase();
    if (localName !== "encryptedvalue") {
      continue;
    }

    const path = (element.getAttribute("path") || "").trim();
    const isSet = (element.getAttribute("isSet") || "").trim().toLowerCase() === "true";

    if (path === OAUTH_ACCESS_TOKEN_PATH) {
      accessTokenIsSet = isSet;
    } else if (path === OAUTH_CLIENT_SECRET_PATH) {
      clientSecretIsSet = isSet;
    }
  }

  return {
    accessTokenIsSet,
    clientSecretIsSet,
    isConfigured: accessTokenIsSet && clientSecretIsSet
  };
}

// Discovers the editable values in a connection: the connection url, every
// attribute on <credentials>, both endpoint urls, and <scope>. Labels are the
// XML's own names, so a connector with different attributes still renders.
export function extractOAuthFields(xmlText: string): OAuthField[] {
  const doc = parseXmlDocument(xmlText);
  const httpSettings = findElementByLocalNames(doc, ["HttpSettings"]);

  if (!httpSettings) {
    throw new Error("HttpSettings not found in connection XML.");
  }

  const oauth2Settings = findElementByLocalNames(httpSettings, ["OAuth2Settings"]);
  if (!oauth2Settings) {
    throw new Error("OAuth2Settings not found in connection XML.");
  }

  const fields: OAuthField[] = [];
  const url = httpSettings.getAttribute("url");

  if (url !== null) {
    fields.push({ source: "httpSettings", attribute: "url", label: "url", value: url });
  }

  const credentials = getFirstChildByLocalName(oauth2Settings, "credentials");
  if (credentials) {
    const present = new Set<string>();

    for (let index = 0; index < credentials.attributes.length; index += 1) {
      const attribute = credentials.attributes.item(index);
      if (!attribute) {
        continue;
      }

      present.add(attribute.name);
      fields.push({
        source: "credentials",
        attribute: attribute.name,
        label: attribute.name,
        value: attribute.value
      });
    }

    // A connection that has never been authorised carries no accessToken
    // attribute at all, and a copied one carries no clientSecret either —
    // the attribute only appears once a value has been stored. They still
    // need an empty field each, or there is nowhere to type a secret and
    // nowhere for Login to put the token it fetches.
    ENCRYPTED_CREDENTIAL_ATTRIBUTES.forEach((attribute) => {
      if (!present.has(attribute)) {
        fields.push({ source: "credentials", attribute, label: attribute, value: "" });
      }
    });
  }

  (["authorizationTokenEndpoint", "accessTokenEndpoint"] as const).forEach((name) => {
    const element = getFirstChildByLocalName(oauth2Settings, name);
    if (element) {
      fields.push({
        source: name,
        attribute: "url",
        label: name,
        value: element.getAttribute("url") || ""
      });
    }
  });

  const scopeEl = getFirstChildByLocalName(oauth2Settings, "scope");
  if (scopeEl) {
    fields.push({
      source: "scope",
      attribute: "",
      label: "scope",
      value: (scopeEl.textContent || "").trim()
    });
  }

  return fields;
}

function formatProcessOrigin(mode: "create" | "copy", name: string, id: string): string {
  return `${mode === "create" ? "Created from template" : "Copied from"}: ${name} (${id})`;
}

// The same fields "Show Connector" edits, but with the encrypted ones blank:
// the copy was created without them, so there is nothing to prefill and a
// stale value would only be re-encrypted into a broken credential.
export function extractOAuthFieldsForCopy(connectionXml: string): OAuthField[] {
  return extractOAuthFields(connectionXml).map((field) =>
    field.source === "credentials" && ENCRYPTED_CREDENTIAL_ATTRIBUTES.has(field.attribute)
      ? { ...field, value: "" }
      : field
  );
}

// Templates tab: Deploy/Undeploy and a gateway upload test for one
// template, so a new template can be tried before any connection is made
// from it. The route URL comes from the gateway, the X-WSS-* fields from the
// template's own script.
// Microsoft templates made before the Groovy 1.5 fix import groovy.json,
// which Boomi's "groovy" runtime does not have: every run fails with
// "unable to resolve class groovy.json.JsonOutput". Offers to put the
// current script into the process (the connection and its secret stay).
export function decodeXmlEntities(text: string): string {
  return text
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_m, code: string) => String.fromCharCode(Number(code)))
    .replace(/&amp;/g, "&");
}

export function getSharedWebServerUserElements(doc: Document): Element[] {
  const result: Element[] = [];
  const all = doc.getElementsByTagName("*");
  for (let i = 0; i < all.length; i++) {
    const el = all[i];
    const localName = (el.localName || el.tagName || "").toLowerCase();
    if (localName === "users" && el.hasAttribute("username")) {
      result.push(el);
    }
  }
  return result;
}

export function extractTokenForUsername(doc: Document, targetUsername: string): string | null {
  const userEls = getSharedWebServerUserElements(doc);
  for (const el of userEls) {
    if ((el.getAttribute("username") || "") === targetUsername) {
      return el.getAttribute("token");
    }
  }
  return null;
}

export function buildUpdatedSharedWebServerXml(xmlText: string, targetUsername: string, newToken: string): string {
  const doc = parseXmlDocument(xmlText);
  const userEls = getSharedWebServerUserElements(doc);
  let found = false;

  for (const el of userEls) {
    if ((el.getAttribute("username") || "") === targetUsername) {
      el.setAttribute("token", newToken);
      found = true;
      break;
    }
  }

  if (!found) {
    throw new Error(`User "${targetUsername}" not found in SharedWebServer XML.`);
  }

  return new XMLSerializer().serializeToString(doc);
}
