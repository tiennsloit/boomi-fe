
// Mocking DOM interfaces for standalone Node execution.
// Mirrors extractOAuthEncryptedStatus() in index.ts: the OAuth 2.0 fields are
// only shown when BOTH accessToken and clientSecret report isSet="true".

const OAUTH_ACCESS_TOKEN_PATH = "//HttpSettings/OAuth2Settings/credentials/@accessToken";
const OAUTH_CLIENT_SECRET_PATH = "//HttpSettings/OAuth2Settings/credentials/@clientSecret";

function extractOAuthEncryptedStatus(doc) {
  const elements = doc.getElementsByTagName("*");
  let accessTokenIsSet = false;
  let clientSecretIsSet = false;

  for (let index = 0; index < elements.length; index += 1) {
    const element = elements[index];
    const localName = (element.localName || element.tagName || "").toLowerCase();
    if (localName !== "encryptedvalue") continue;

    const path = (element.getAttribute("path") || "").trim();
    const isSet = (element.getAttribute("isSet") || "").trim().toLowerCase() === "true";

    if (path === OAUTH_ACCESS_TOKEN_PATH) accessTokenIsSet = isSet;
    else if (path === OAUTH_CLIENT_SECRET_PATH) clientSecretIsSet = isSet;
  }

  return { accessTokenIsSet, clientSecretIsSet, isConfigured: accessTokenIsSet && clientSecretIsSet };
}

function assert(condition, message) {
  if (!condition) throw new Error("FAILED: " + message);
  console.log("PASSED: " + message);
}

function encryptedValue(path, isSet) {
  return {
    localName: "encryptedValue",
    getAttribute: (name) => (name === "path" ? path : name === "isSet" ? isSet : null)
  };
}

function docOf(...elements) {
  return { getElementsByTagName: () => elements };
}

const bothSet = docOf(
  encryptedValue(OAUTH_ACCESS_TOKEN_PATH, "true"),
  encryptedValue(OAUTH_CLIENT_SECRET_PATH, "true")
);
const secretUnset = docOf(
  encryptedValue(OAUTH_ACCESS_TOKEN_PATH, "true"),
  encryptedValue(OAUTH_CLIENT_SECRET_PATH, "false")
);
const tokenUnset = docOf(
  encryptedValue(OAUTH_ACCESS_TOKEN_PATH, "false"),
  encryptedValue(OAUTH_CLIENT_SECRET_PATH, "true")
);
const neitherSet = docOf(
  encryptedValue(OAUTH_ACCESS_TOKEN_PATH, "false"),
  encryptedValue(OAUTH_CLIENT_SECRET_PATH, "false")
);
const missingBlock = docOf({ localName: "HttpSettings", getAttribute: () => null });
const otherPathsOnly = docOf(encryptedValue("//HttpSettings/AuthSettings/@password", "true"));
const mixedCase = docOf(
  encryptedValue(OAUTH_ACCESS_TOKEN_PATH, "TRUE"),
  encryptedValue(OAUTH_CLIENT_SECRET_PATH, " True ")
);

try {
  assert(extractOAuthEncryptedStatus(bothSet).isConfigured === true, "Both isSet=true shows the OAuth fields");
  assert(extractOAuthEncryptedStatus(secretUnset).isConfigured === false, "clientSecret isSet=false shows 'No Oauth2 setup'");
  assert(extractOAuthEncryptedStatus(tokenUnset).isConfigured === false, "accessToken isSet=false shows 'No Oauth2 setup'");
  assert(extractOAuthEncryptedStatus(neitherSet).isConfigured === false, "Neither isSet shows 'No Oauth2 setup'");
  assert(extractOAuthEncryptedStatus(missingBlock).isConfigured === false, "Missing encryptedValues shows 'No Oauth2 setup'");
  assert(extractOAuthEncryptedStatus(otherPathsOnly).isConfigured === false, "Unrelated encrypted paths are ignored");
  assert(extractOAuthEncryptedStatus(mixedCase).isConfigured === true, "isSet comparison is case- and whitespace-insensitive");

  const partial = extractOAuthEncryptedStatus(secretUnset);
  assert(
    partial.accessTokenIsSet === true && partial.clientSecretIsSet === false,
    "Per-credential flags are reported individually"
  );

  console.log("\nAll tests passed successfully!");
} catch (e) {
  console.error(e.message);
  process.exit(1);
}
