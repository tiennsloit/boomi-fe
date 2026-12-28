// boomi-xml.ts: reading and changing Boomi component XML.

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadApp } from "./helpers.mjs";

const { xml } = loadApp();
const NS = 'xmlns:bns="http://api.platform.boomi.com/"';

// A connection as the Component API returns it. Options switch parts on and off.
function connectionXml(options = {}) {
  const { accessTokenIsSet = "true", clientSecretIsSet = "true", credentials = 'accessToken="enc-token" accessTokenKey="key-1" clientId="client-1" clientSecret="enc-secret"' } = options;
  return (
    `<bns:Component ${NS} version="2" name="Salesforce Connection 1" type="connector-settings" componentId="conn-1" folderId="f1">` +
    "<bns:encryptedValues>" +
    `<bns:encryptedValue path="//HttpSettings/OAuth2Settings/credentials/@accessToken" isSet="${accessTokenIsSet}"/>` +
    `<bns:encryptedValue path="//HttpSettings/OAuth2Settings/credentials/@clientSecret" isSet="${clientSecretIsSet}"/>` +
    "</bns:encryptedValues><bns:object>" +
    '<HttpSettings xmlns="" authenticationType="OAUTH2" url="https://example.my.salesforce.com">' +
    '<OAuth2Settings grantType="code">' +
    `<credentials ${credentials}/>` +
    '<authorizationTokenEndpoint url="https://login.example.com/authorize"/>' +
    '<accessTokenEndpoint url="https://login.example.com/token"/>' +
    "<scope> api refresh_token </scope>" +
    "</OAuth2Settings></HttpSettings></bns:object></bns:Component>"
  );
}

const PROCESS_XML =
  `<bns:Component ${NS} version="7" name="Salesforce Upload 1" type="process" componentId="proc-1">` +
  '<bns:object><process xmlns=""><shapes>' +
  '<shape><configuration><connectoraction connectionId="conn-1" operationId="op-1"/></configuration></shape>' +
  "<shape><configuration><dataprocess><step><dataprocessscript><script>def a = 1 &lt; 2</script></dataprocessscript></step></dataprocess></configuration></shape>" +
  "</shapes></process></bns:object></bns:Component>";

const SHARED_WEB_SERVER_XML =
  `<bns:SharedWebServer ${NS} atomId="atom-1" url="https://gw.example.com">` +
  "<bns:userManagement>" +
  '<bns:users username="alice@acme" token="token-alice"/>' +
  '<bns:users username="bob@acme" token="token-bob"/>' +
  '<bns:users note="no username here"/>' +
  "</bns:userManagement></bns:SharedWebServer>";

test("parseXmlDocument reads well-formed XML and rejects broken XML", () => {
  assert.equal(xml.parseXmlDocument("<a><b/></a>").documentElement.tagName, "a");
  assert.throws(() => xml.parseXmlDocument("<a><b></a>"), /Failed to parse XML response/);
  assert.throws(() => xml.parseXmlDocument("this is not xml"), /Failed to parse XML response/);
});

test("findElementByLocalNames ignores the namespace prefix and letter case", () => {
  const doc = xml.parseXmlDocument(connectionXml());
  assert.equal(xml.findElementByLocalNames(doc, ["httpsettings"]).getAttribute("url"), "https://example.my.salesforce.com");
  assert.equal(xml.findElementByLocalNames(doc, ["EncryptedValues"]).tagName, "bns:encryptedValues");
  assert.equal(xml.findElementByLocalNames(doc, ["nothing-like-this"]), null);
});

test("findElementByLocalNames returns the first match in document order, whichever name it is", () => {
  const doc = xml.parseXmlDocument("<r><second/><first/></r>");
  assert.equal(xml.findElementByLocalNames(doc, ["first", "second"]).tagName, "second");
});

test("collectElementsByLocalName finds every element with that name", () => {
  const doc = xml.parseXmlDocument(connectionXml());
  assert.equal(xml.collectElementsByLocalName(doc, "encryptedvalue").length, 2);
  assert.equal(xml.collectElementsByLocalName(doc, "missing").length, 0);
});

test("extractConnectionId reads the connection a process uses", () => {
  assert.equal(xml.extractConnectionId(PROCESS_XML), "conn-1");
  assert.throws(() => xml.extractConnectionId(connectionXml()), /Connection ID not found/);
});

test("extractComponentId and getComponentVersion read the root attributes", () => {
  assert.equal(xml.extractComponentId(PROCESS_XML), "proc-1");
  assert.equal(xml.getComponentVersion(PROCESS_XML), "7");
  assert.throws(() => xml.extractComponentId("<a/>"), /Component ID not found/);
  assert.equal(xml.getComponentVersion("<a/>"), "");
});

test("extractProcessScriptText returns the script with entities decoded", () => {
  assert.equal(xml.extractProcessScriptText(PROCESS_XML), "def a = 1 < 2");
  assert.equal(xml.extractProcessScriptText(connectionXml()), "");
});

test("readConnectionUrl gives the connection's URL, or nothing", () => {
  assert.equal(xml.readConnectionUrl(connectionXml()), "https://example.my.salesforce.com");
  assert.equal(xml.readConnectionUrl(null), "");
  assert.equal(xml.readConnectionUrl("<a/>"), "");
});

test("extractOAuthEncryptedStatus: configured only when both secrets are set", () => {
  assert.deepEqual(xml.extractOAuthEncryptedStatus(connectionXml()), { accessTokenIsSet: true, clientSecretIsSet: true, isConfigured: true });
  assert.deepEqual(xml.extractOAuthEncryptedStatus(connectionXml({ accessTokenIsSet: "false" })), {
    accessTokenIsSet: false,
    clientSecretIsSet: true,
    isConfigured: false
  });
  assert.deepEqual(xml.extractOAuthEncryptedStatus(connectionXml({ clientSecretIsSet: "false" })), {
    accessTokenIsSet: true,
    clientSecretIsSet: false,
    isConfigured: false
  });
});

test("extractOAuthEncryptedStatus: no encryptedValues block means nothing is set", () => {
  assert.deepEqual(xml.extractOAuthEncryptedStatus(PROCESS_XML), { accessTokenIsSet: false, clientSecretIsSet: false, isConfigured: false });
});

test("extractOAuthEncryptedStatus accepts isSet in any letter case and ignores other paths", () => {
  const text =
    `<bns:Component ${NS}><bns:encryptedValues>` +
    '<bns:encryptedValue path="//HttpSettings/OAuth2Settings/credentials/@accessToken" isSet=" TRUE "/>' +
    '<bns:encryptedValue path="//Something/else" isSet="true"/>' +
    "</bns:encryptedValues></bns:Component>";
  assert.deepEqual(xml.extractOAuthEncryptedStatus(text), { accessTokenIsSet: true, clientSecretIsSet: false, isConfigured: false });
});

test("extractOAuthFields lists the editable values in a fixed order", () => {
  const fields = xml.extractOAuthFields(connectionXml());
  assert.deepEqual(
    fields.map((f) => `${f.source}.${f.attribute}=${f.value}`),
    [
      "httpSettings.url=https://example.my.salesforce.com",
      "credentials.accessToken=enc-token",
      "credentials.accessTokenKey=key-1",
      "credentials.clientId=client-1",
      "credentials.clientSecret=enc-secret",
      "authorizationTokenEndpoint.url=https://login.example.com/authorize",
      "accessTokenEndpoint.url=https://login.example.com/token",
      "scope.=api refresh_token"
    ]
  );
});

test("extractOAuthFields adds empty accessToken and clientSecret fields when the XML has none", () => {
  // A connection never authorised has no such attributes, but the form still
  // needs somewhere to type them.
  const fields = xml.extractOAuthFields(connectionXml({ credentials: 'clientId="client-1"' }));
  const credentialFields = fields.filter((f) => f.source === "credentials").map((f) => `${f.attribute}=${f.value}`);
  assert.deepEqual(credentialFields, ["clientId=client-1", "accessToken=", "clientSecret="]);
});

test("extractOAuthFields says what is missing", () => {
  assert.throws(() => xml.extractOAuthFields("<a/>"), /HttpSettings not found/);
  assert.throws(() => xml.extractOAuthFields('<HttpSettings url="x"/>'), /OAuth2Settings not found/);
});

test("buildCopyConnectionXml drops the saved secrets and the encryptedValues block", () => {
  const copy = xml.buildCopyConnectionXml(connectionXml(), "Copy of connection");
  const doc = xml.parseXmlDocument(copy);
  const credentials = xml.findElementByLocalNames(doc, ["credentials"]);
  assert.equal(credentials.hasAttribute("accessToken"), false);
  assert.equal(credentials.hasAttribute("clientSecret"), false);
  assert.equal(credentials.getAttribute("clientId"), "client-1", "non-secret values are kept");
  assert.equal(xml.collectElementsByLocalName(doc, "encryptedvalues").length, 0);
  assert.equal(doc.documentElement.getAttribute("name"), "Copy of connection");
  assert.ok(!copy.includes("enc-token") && !copy.includes("enc-secret"), "no stored secret is carried into the copy");
});

test("removeEncryptedValueEntry removes only the entry for that path", () => {
  const doc = xml.parseXmlDocument(connectionXml());
  xml.removeEncryptedValueEntry(doc, xml.OAUTH_ACCESS_TOKEN_PATH);
  const left = xml.collectElementsByLocalName(doc, "encryptedvalue");
  assert.equal(left.length, 1);
  assert.equal(left[0].getAttribute("path"), xml.OAUTH_CLIENT_SECRET_PATH);
  xml.removeEncryptedValueEntry(doc, "");
  assert.equal(xml.collectElementsByLocalName(doc, "encryptedvalue").length, 1, "an empty path removes nothing");
});

test("Shared Web Server: only <users> with a username count", () => {
  const doc = xml.parseXmlDocument(SHARED_WEB_SERVER_XML);
  assert.deepEqual(
    xml.getSharedWebServerUserElements(doc).map((el) => el.getAttribute("username")),
    ["alice@acme", "bob@acme"]
  );
});

test("extractTokenForUsername matches the username exactly", () => {
  const doc = xml.parseXmlDocument(SHARED_WEB_SERVER_XML);
  assert.equal(xml.extractTokenForUsername(doc, "bob@acme"), "token-bob");
  assert.equal(xml.extractTokenForUsername(doc, "BOB@acme"), null);
  assert.equal(xml.extractTokenForUsername(doc, "nobody"), null);
});

test("buildUpdatedSharedWebServerXml changes one user's token and nothing else", () => {
  const updated = xml.buildUpdatedSharedWebServerXml(SHARED_WEB_SERVER_XML, "bob@acme", "new-token");
  const doc = xml.parseXmlDocument(updated);
  assert.equal(xml.extractTokenForUsername(doc, "bob@acme"), "new-token");
  assert.equal(xml.extractTokenForUsername(doc, "alice@acme"), "token-alice");
  assert.equal(doc.documentElement.getAttribute("url"), "https://gw.example.com");
  assert.throws(() => xml.buildUpdatedSharedWebServerXml(SHARED_WEB_SERVER_XML, "nobody", "x"), /User "nobody" not found/);
});

test("escapeXmlText and decodeXmlEntities are opposites for text", () => {
  const text = 'a < b && c > "d"';
  assert.equal(xml.escapeXmlText(text), 'a &lt; b &amp;&amp; c &gt; "d"');
  assert.equal(xml.decodeXmlEntities(xml.escapeXmlText(text)), text);
});

test("decodeXmlEntities handles quotes, numeric entities, and does not decode twice", () => {
  assert.equal(xml.decodeXmlEntities("&quot;x&quot; &apos;y&apos; &#65;"), "\"x\" 'y' A");
  assert.equal(xml.decodeXmlEntities("&amp;lt;"), "&lt;", "an escaped ampersand stays one level decoded");
});

test("extractDynamicHeaderNames finds the X-WSS-* headers a script reads", () => {
  const script = 'h("X-WSS-fileName"); h("X-WSS-parentId"); h("X-WSS-filename"); h("X-Other-thing")';
  assert.deepEqual(xml.extractDynamicHeaderNames(script), ["fileName", "parentId"]);
  assert.deepEqual(xml.extractDynamicHeaderNames("no headers here"), []);
});

test("extractDynamicHeaderNames prefers the mixed-case spelling whichever comes first", () => {
  assert.deepEqual(xml.extractDynamicHeaderNames("X-WSS-filename X-WSS-fileName"), ["fileName"]);
  assert.deepEqual(xml.extractDynamicHeaderNames("X-WSS-fileName X-WSS-filename"), ["fileName"]);
});
