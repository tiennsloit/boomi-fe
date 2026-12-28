// templates.ts: what a new template is made of, and the per-connection
// defaults written into a connection's upload script.

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadApp } from "./helpers.mjs";

const { templates, xml } = loadApp();
const NS = 'xmlns:bns="http://api.platform.boomi.com/"';

test("only the two Dynamics templates count as Microsoft", () => {
  assert.equal(templates.isMicrosoftProvider("dynamics365graph"), true);
  assert.equal(templates.isMicrosoftProvider("dynamics365dataverse"), true);
  assert.equal(templates.isMicrosoftProvider("salesforce"), false);
  assert.equal(templates.isMicrosoftProvider("Dynamics365Graph"), false, "the tag is matched exactly");
});

test("every provider offered under Create Connection has a tag and a label", () => {
  assert.deepEqual(templates.CREATE_CONNECTION_PROVIDERS.map((p) => p.tag), ["salesforce", "xero", "dynamics365graph", "dynamics365dataverse"]);
  assert.ok(templates.CREATE_CONNECTION_PROVIDERS.every((p) => p.label));
});

test("a Salesforce template uses the login flow and the generic Salesforce endpoints", () => {
  const blueprint = templates.buildTemplateBlueprint("salesforce");
  assert.deepEqual(blueprint.connection, {
    grantType: "code",
    url: "",
    authorizeUrl: "https://login.salesforce.com/services/oauth2/authorize",
    tokenUrl: "https://login.salesforce.com/services/oauth2/token",
    scope: "api refresh_token",
    clientId: ""
  });
  assert.equal(blueprint.usesGenerate, true);
  assert.equal(blueprint.operation.dataContentType, "multipart/form-data; boundary=boomiboundary123");
  assert.equal(blueprint.script, templates.SALESFORCE_TEMPLATE_UPLOAD_SCRIPT);
});

test("a provider with no known defaults gets empty endpoints, never another provider's", () => {
  const blueprint = templates.buildTemplateBlueprint("xero");
  assert.equal(blueprint.connection.authorizeUrl, "");
  assert.equal(blueprint.connection.tokenUrl, "");
  assert.equal(blueprint.connection.scope, "");
});

test("a Microsoft template needs the tenant and client id", () => {
  assert.throws(() => templates.buildTemplateBlueprint("dynamics365graph"), /Enter the Microsoft tenant ID and client ID/);
});

const MICROSOFT = { tenantId: "tenant 1", clientId: "client-1", orgUrl: "https://contoso.crm.dynamics.com" };

test("a Graph template: client credentials against Microsoft Graph", () => {
  const blueprint = templates.buildTemplateBlueprint("dynamics365graph", MICROSOFT);
  assert.deepEqual(blueprint.connection, {
    grantType: "client_credentials",
    url: "https://graph.microsoft.com/v1.0/$batch",
    authorizeUrl: "",
    tokenUrl: "https://login.microsoftonline.com/tenant%201/oauth2/v2.0/token",
    scope: "https://graph.microsoft.com/.default",
    clientId: "client-1"
  });
  assert.equal(blueprint.usesGenerate, false);
  assert.match(blueprint.script, /X-WSS-site/);
});

test("a Dataverse template: client credentials against the org's own URL", () => {
  const blueprint = templates.buildTemplateBlueprint("dynamics365dataverse", MICROSOFT);
  assert.equal(blueprint.connection.url, "https://contoso.crm.dynamics.com/api/data/v9.2/annotations?$select=annotationid,filename,subject");
  assert.equal(blueprint.connection.scope, "https://contoso.crm.dynamics.com/.default");
  assert.deepEqual(blueprint.operation.staticHeaders.map((h) => h[0]), ["Accept", "OData-Version", "Prefer"]);
  assert.match(blueprint.script, /X-WSS-recordId/);
});

test("a Microsoft script is XML-escaped so it can sit inside the component XML", () => {
  const { script } = templates.buildTemplateBlueprint("dynamics365graph", MICROSOFT);
  assert.ok(!/<(?![a-zA-Z/!?])/.test(script.replace(/&lt;/g, "")), "no raw < left");
  assert.equal(xml.decodeXmlEntities(script), templates.MICROSOFT_SCRIPT_HELPERS + templates.MICROSOFT_GRAPH_UPLOAD_SCRIPT);
});

test("Entra links point at the right page for the app", () => {
  assert.equal(
    templates.entraAppUrl("abc 123", "Credentials"),
    "https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationMenuBlade/~/Credentials/appId/abc%20123"
  );
});

test("Dataverse table names are turned into entity sets", () => {
  assert.equal(templates.dataverseEntitySet("account"), "accounts");
  assert.equal(templates.dataverseEntitySet("opportunity"), "opportunities");
  assert.equal(templates.dataverseEntitySet("journey"), "journeys", "-ey keeps its y");
  assert.equal(templates.dataverseEntitySet("address"), "addresses");
});

function microsoftConnectionXml({ scope, secretSet = "true" }) {
  return (
    `<bns:Component ${NS} name="Conn"><bns:encryptedValues>` +
    `<bns:encryptedValue path="//HttpSettings/OAuth2Settings/credentials/@clientSecret" isSet="${secretSet}"/>` +
    "</bns:encryptedValues><bns:object>" +
    '<HttpSettings xmlns="" url="https://x"><OAuth2Settings grantType="client_credentials">' +
    '<credentials clientId=" client-1 "/>' +
    '<accessTokenEndpoint url="https://login.microsoftonline.com/tenant%201/oauth2/v2.0/token"/>' +
    `<scope> ${scope} </scope></OAuth2Settings></HttpSettings></bns:object></bns:Component>`
  );
}

test("a Graph connection is read back: tenant, client, and whether the secret is saved", () => {
  assert.deepEqual(templates.readMicrosoftConnectionInfo(microsoftConnectionXml({ scope: "https://graph.microsoft.com/.default" })), {
    kind: "graph",
    tenantId: "tenant 1",
    clientId: "client-1",
    orgUrl: "",
    secretSet: true
  });
});

test("a Dataverse connection is read back with its org URL", () => {
  const info = templates.readMicrosoftConnectionInfo(microsoftConnectionXml({ scope: "https://contoso.crm.dynamics.com/.default", secretSet: "false" }));
  assert.equal(info.kind, "dataverse");
  assert.equal(info.orgUrl, "https://contoso.crm.dynamics.com");
  assert.equal(info.secretSet, false);
});

test("a connection that is not Microsoft client-credentials is not read as one", () => {
  assert.equal(templates.readMicrosoftConnectionInfo(null), null);
  assert.equal(templates.readMicrosoftConnectionInfo('<HttpSettings><OAuth2Settings grantType="code"/></HttpSettings>'), null);
  assert.equal(templates.readMicrosoftConnectionInfo('<HttpSettings><OAuth2Settings grantType="client_credentials"/></HttpSettings>'), null, "not a Microsoft login host");
});

test("findConnectorValue returns the trimmed value of one field, or nothing", () => {
  const fields = [{ source: "httpSettings", attribute: "url", label: "url", value: " https://x " }];
  assert.equal(templates.findConnectorValue(fields, "httpSettings", "url"), "https://x");
  assert.equal(templates.findConnectorValue(fields, "credentials", "clientId"), "");
});

// --- per-connection defaults inside the upload script ---

const GRAPH_SCRIPT = templates.MICROSOFT_SCRIPT_HELPERS + templates.MICROSOFT_GRAPH_UPLOAD_SCRIPT;
const DATAVERSE_SCRIPT = templates.MICROSOFT_SCRIPT_HELPERS + templates.MICROSOFT_DATAVERSE_UPLOAD_SCRIPT;

test("the Microsoft scripts have a place for defaults; the Salesforce one does not", () => {
  assert.equal(templates.supportsConnectionDefaults(GRAPH_SCRIPT), true);
  assert.equal(templates.supportsConnectionDefaults(DATAVERSE_SCRIPT), true);
  assert.equal(templates.supportsConnectionDefaults(xml.decodeXmlEntities(templates.SALESFORCE_TEMPLATE_UPLOAD_SCRIPT)), false);
});

test("defaults written into a script can be read back", () => {
  const defaults = { site: "contoso.sharepoint.com/sites/Sales", folderPath: "Scans", namePrefix: "ACME-" };
  const script = templates.applyConnectionDefaults(GRAPH_SCRIPT, defaults);
  assert.deepEqual(templates.readConnectionDefaults(script), defaults);
  assert.notEqual(script, GRAPH_SCRIPT);
});

test("a script with no defaults reads as none", () => {
  assert.deepEqual(templates.readConnectionDefaults(GRAPH_SCRIPT), {});
  assert.deepEqual(templates.readConnectionDefaults("// ind1-connection-defaults: not json"), {});
});

test("applying defaults twice replaces them instead of stacking them", () => {
  const once = templates.applyConnectionDefaults(GRAPH_SCRIPT, { site: "first" });
  const twice = templates.applyConnectionDefaults(once, { site: "second" });
  assert.deepEqual(templates.readConnectionDefaults(twice), { site: "second" });
  assert.equal(twice.split(templates.CONNECTION_DEFAULTS_MARK).length - 1, 1, "one defaults block");
  assert.ok(!twice.includes("first"));
});

test("clearing every default restores the original script exactly", () => {
  const withDefaults = templates.applyConnectionDefaults(GRAPH_SCRIPT, { site: "x", namePrefix: "P-" });
  assert.equal(templates.applyConnectionDefaults(withDefaults, {}), GRAPH_SCRIPT);
  assert.equal(templates.applyConnectionDefaults(withDefaults, { site: "  ", namePrefix: "" }), GRAPH_SCRIPT, "blank values count as cleared");
});

test("values are trimmed and line breaks are flattened, so they cannot break out of their line", () => {
  const script = templates.applyConnectionDefaults(GRAPH_SCRIPT, { folderPath: "  Scans\nevil()  " });
  assert.deepEqual(templates.readConnectionDefaults(script), { folderPath: "Scans evil()" });
});

test("quotes and backslashes in a value are escaped in the generated Groovy", () => {
  assert.equal(templates.groovyString("it's"), "'it\\'s'");
  assert.equal(templates.groovyString("a\\b"), "'a\\\\b'");
  assert.equal(templates.groovyString("${danger}"), "'${danger}'", "single quotes: Groovy does not interpolate");
  const script = templates.applyConnectionDefaults(GRAPH_SCRIPT, { folderPath: "O'Brien\\Scans" });
  assert.ok(script.includes("'folderPath': 'O\\'Brien\\\\Scans'"));
  assert.deepEqual(templates.readConnectionDefaults(script), { folderPath: "O'Brien\\Scans" });
});

test("the file-name prefix is kept apart from the header defaults", () => {
  const script = templates.applyConnectionDefaults(GRAPH_SCRIPT, { namePrefix: "ACME-" });
  assert.ok(script.includes("Map ind1Defaults = [:];"), "no header defaults");
  assert.ok(script.includes("String ind1Prefix = 'ACME-';"));
});

test("a script with nowhere to put defaults is refused, unless there is nothing to put", () => {
  assert.throws(() => templates.applyConnectionDefaults("println 1", { site: "x" }), /no place for defaults/);
  assert.equal(templates.applyConnectionDefaults("println 1", {}), "println 1");
});

test("an up-to-date Microsoft script needs no upgrade, with or without defaults", () => {
  assert.equal(templates.currentMicrosoftScriptFor(GRAPH_SCRIPT), null);
  assert.equal(templates.currentMicrosoftScriptFor(templates.applyConnectionDefaults(GRAPH_SCRIPT, { site: "x" })), null);
  assert.equal(templates.currentMicrosoftScriptFor(GRAPH_SCRIPT.replace(/\n/g, "\r\n  ")), null, "whitespace differences do not count");
});

test("an older Microsoft script is offered the current one of the same kind", () => {
  assert.equal(templates.currentMicrosoftScriptFor('old script reading hdr(props, "X-WSS-site", "")'), GRAPH_SCRIPT);
  assert.equal(templates.currentMicrosoftScriptFor('old script reading hdr(props, "X-WSS-recordId", "")'), DATAVERSE_SCRIPT);
  assert.equal(templates.currentMicrosoftScriptFor("a Salesforce script"), null);
});

test("upgrading a script keeps the connection's own defaults", () => {
  const old = 'old script X-WSS-site\n    Properties props = dataContext.getProperties(i)\n    // ind1-connection-defaults: {"site":"contoso.sharepoint.com","namePrefix":"A-"}\n    old code // ind1-connection-defaults-end';
  const upgraded = templates.upgradeScriptKeepingDefaults(old);
  assert.deepEqual(templates.readConnectionDefaults(upgraded), { site: "contoso.sharepoint.com", namePrefix: "A-" });
  assert.equal(templates.applyConnectionDefaults(upgraded, {}), GRAPH_SCRIPT, "everything else is the current script");
  assert.equal(templates.upgradeScriptKeepingDefaults(GRAPH_SCRIPT), GRAPH_SCRIPT, "a current script is returned as it is");
});

// --- is a template's connection ready to be shared? ---

function templateConnectionXml({ url = "https://x", grantType = "code", accessTokenIsSet = "true", clientSecretIsSet = "true" } = {}) {
  return (
    `<bns:Component ${NS}><bns:encryptedValues>` +
    `<bns:encryptedValue path="//HttpSettings/OAuth2Settings/credentials/@accessToken" isSet="${accessTokenIsSet}"/>` +
    `<bns:encryptedValue path="//HttpSettings/OAuth2Settings/credentials/@clientSecret" isSet="${clientSecretIsSet}"/>` +
    `</bns:encryptedValues><bns:object><HttpSettings xmlns="" url="${url}"><OAuth2Settings grantType="${grantType}"><credentials clientId="c"/></OAuth2Settings></HttpSettings></bns:object></bns:Component>`
  );
}

test("a template connection that is fully set up reports nothing missing", () => {
  assert.equal(templates.describeMissingTemplateSetup(templateConnectionXml()), "");
  assert.equal(templates.describeMissingTemplateSetup(templateConnectionXml({ grantType: "client_credentials", accessTokenIsSet: "false" })), "", "client credentials needs no saved token");
});

test("what is missing on a template connection is named, the URL first", () => {
  assert.equal(templates.describeMissingTemplateSetup(templateConnectionXml({ url: " ", accessTokenIsSet: "false" })), "no Connection URL saved");
  assert.equal(templates.describeMissingTemplateSetup(templateConnectionXml({ accessTokenIsSet: "false" })), "token not generated in Boomi yet");
  assert.equal(templates.describeMissingTemplateSetup(templateConnectionXml({ grantType: "client_credentials", clientSecretIsSet: "false" })), "no client secret saved");
});

test("a connection with no OAuth block has nothing to set up", () => {
  assert.equal(templates.describeMissingTemplateSetup("<a/>"), "");
});
