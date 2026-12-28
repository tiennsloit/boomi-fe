"use strict";
// What gets synced, and where it lands in a customer folder.
//
// The default describes the usual customer layout (a UI app plus a messaging
// API). Override it with sync-tool/sync-map.json (git-ignored) for a customer
// whose folders are named differently; see sync-map.example.json.

const fs = require("node:fs");
const path = require("node:path");

const DEFAULT_MAP = {
  name: "custom-ui layout",
  // Shared code only. UI markup, styles, vendor files and settings belong to the
  // customer folder and are never synced.
  // devOnly: the local messaging API, used only with npm run dev. A production
  // build (npm run build) needs the frontend files alone.
  files: [
    { from: "frontend/index.ts", to: "custom-ui-app/src/custom-ui/index.ts" },
    { from: "frontend/constants.ts", to: "custom-ui-app/src/custom-ui/constants.ts" },
    { from: "frontend/record-crypto.ts", to: "custom-ui-app/src/custom-ui/record-crypto.ts" },
    { from: "frontend/shared-web-server-users.ts", to: "custom-ui-app/src/custom-ui/shared-web-server-users.ts" },
    { from: "frontend/account-setup.ts", to: "custom-ui-app/src/custom-ui/account-setup.ts" },
    { from: "frontend/api-gateway.ts", to: "custom-ui-app/src/custom-ui/api-gateway.ts" },
    { from: "frontend/boomi-api.ts", to: "custom-ui-app/src/custom-ui/boomi-api.ts" },
    { from: "frontend/boomi-replies.ts", to: "custom-ui-app/src/custom-ui/boomi-replies.ts" },
    { from: "frontend/boomi-requests.ts", to: "custom-ui-app/src/custom-ui/boomi-requests.ts" },
    { from: "frontend/boomi-xml.ts", to: "custom-ui-app/src/custom-ui/boomi-xml.ts" },
    { from: "frontend/components.ts", to: "custom-ui-app/src/custom-ui/components.ts" },
    { from: "frontend/custom-ui-styles.ts", to: "custom-ui-app/src/custom-ui/custom-ui-styles.ts" },
    { from: "frontend/deployments.ts", to: "custom-ui-app/src/custom-ui/deployments.ts" },
    { from: "frontend/master-records.ts", to: "custom-ui-app/src/custom-ui/master-records.ts" },
    { from: "frontend/oauth.ts", to: "custom-ui-app/src/custom-ui/oauth.ts" },
    { from: "frontend/state.ts", to: "custom-ui-app/src/custom-ui/state.ts" },
    { from: "frontend/templates.ts", to: "custom-ui-app/src/custom-ui/templates.ts" },
    { from: "frontend/types.ts", to: "custom-ui-app/src/custom-ui/types.ts" },
    { from: "frontend/upload-results.ts", to: "custom-ui-app/src/custom-ui/upload-results.ts" },
    { from: "frontend/util.ts", to: "custom-ui-app/src/custom-ui/util.ts" },
    { from: "server/server.js", to: "custom-messaging-api/server.js", devOnly: true },
    { from: "server/constants.js", to: "custom-messaging-api/constants.js", devOnly: true },
    { from: "server/dev.js", to: "custom-messaging-api/dev.js", devOnly: true }
  ],
  // Read to learn which VITE_* variables the app uses.
  constantsFile: "frontend/constants.ts",
  // In the customer folder.
  envFile: ".env",
  buildScript: "custom-ui-app/build-bundle.mjs",
  // Used only while developing; never shipped to a customer's browser bundle.
  devOnlyKeys: ["VITE_MESSAGING_API", "VITE_CORPORATE_PROXY_URL", "VITE_BOOMI_MOCK_API_ROOT"],
  // New customer: the stylesheet whose --color tokens the form edits, and the
  // page whose ?v= cache-buster is bumped when the stylesheet changes.
  themeFile: "custom-ui-app/src/custom-ui/index.css",
  themeHtml: "custom-ui-app/src/custom-ui/index.html",
  // Never put into the customer template (on top of .env*, node_modules, build
  // output and backups, which are always left out): old copies and leftovers.
  templateExclude: [
    "boomi-settings-main/",
    "custom/",
    "standalone-test/",
    "custom-ui-app/src/custom-ui/index.js",
    // One-off admin script with account-specific fallbacks; not for new customers.
    "custom-messaging-api/scripts/",
    "custom-ui-app/scripts/",
    "custom-ui-app/eslint.config.js",
    "custom-ui-app/public/icons.svg",
    "custom-ui-app/public/favicon.svg",
    "custom-messaging-api/constant.js",
    "custom-messaging-api/boomi-test.xml"
  ]
};

// Where the customer template lives. Private bucket; the template is never
// committed to git. Override in the app (or with --bucket/--region/--profile).
const DEFAULT_TEMPLATE_STORE = {
  bucket: "boomi-customer-template",
  region: "ap-southeast-1",
  key: "template/boomi-customer-template.zip",
  profile: ""
};

// Files that must never be synced or bundled, whatever the map says.
const FORBIDDEN_PATH = /(^|\/)(\.env[^/]*|node_modules|\.git|\.sync-backup)(\/|$)/i;

// The customer's look and platform settings. These belong to the customer folder
// (a customer has its own theme) and are never synced from this project, whose
// own theme is generic.
const THEME_PATH = /(\.css$|(^|\/)index\.html?$|(^|\/)(vendor|settings|public)\/)/i;

function validateMap(map) {
  const problems = [];
  if (!map || !Array.isArray(map.files) || !map.files.length) {
    return ["The map has no files."];
  }
  const seen = new Set();
  map.files.forEach((entry, index) => {
    for (const side of ["from", "to"]) {
      const value = entry && entry[side];
      if (typeof value !== "string" || !value.trim()) {
        problems.push(`files[${index}].${side} is missing.`);
        continue;
      }
      const normalized = value.replace(/\\/g, "/");
      if (path.isAbsolute(value) || /^[a-zA-Z]:/.test(value) || normalized.split("/").includes("..")) {
        problems.push(`files[${index}].${side} must be a relative path inside the folder: ${value}`);
      }
      if (FORBIDDEN_PATH.test(normalized)) {
        problems.push(`files[${index}].${side} points at something that must never be synced: ${value}`);
      }
      if (side === "to" && THEME_PATH.test(normalized)) {
        problems.push(`files[${index}].to is part of the customer's own theme or settings and is never synced: ${value}`);
      }
    }
    if (entry && typeof entry.to === "string") {
      if (seen.has(entry.to)) {
        problems.push(`Two entries write to the same file: ${entry.to}`);
      }
      seen.add(entry.to);
    }
  });
  return problems;
}

function loadMap(toolDir) {
  const overridePath = path.join(toolDir, "sync-map.json");
  let map = DEFAULT_MAP;
  let source = "built-in default";
  if (fs.existsSync(overridePath)) {
    map = { ...DEFAULT_MAP, ...JSON.parse(fs.readFileSync(overridePath, "utf8")) };
    source = overridePath;
  }
  return { map, source, problems: validateMap(map) };
}

// Words that must not appear in anything sent to a customer (for example
// another customer's name). Kept in a local, git-ignored file so the words
// themselves are never committed.
function loadGuardWords(toolDir) {
  const guardPath = path.join(toolDir, "guard.local.json");
  if (!fs.existsSync(guardPath)) {
    return [];
  }
  const data = JSON.parse(fs.readFileSync(guardPath, "utf8"));
  return (Array.isArray(data) ? data : data.words || []).filter((word) => typeof word === "string" && word.trim());
}

// The same map without the dev-only entries: what a production build needs.
const frontendOnly = (map) => ({ ...map, files: map.files.filter((entry) => !entry.devOnly) });

module.exports = { DEFAULT_MAP, DEFAULT_TEMPLATE_STORE, frontendOnly, FORBIDDEN_PATH, THEME_PATH, validateMap, loadMap, loadGuardWords };
