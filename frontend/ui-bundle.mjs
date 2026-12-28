// Shared by build-dist.mjs (npm run build) and build-boomi.mjs
// (npm run build:boomi): bundles index.ts and its imports into one browser
// script.
//
// esbuild does not know about import.meta.env, so the VITE_* values from the
// project-root env file are inlined here: the same file and variables the Vite
// dev server uses (see vite.config.js / constants.ts). The output therefore
// contains those values: deploy it, never commit it.

import { build } from "esbuild";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";
import { missingSecrets } from "./load-secrets.mjs";

export const here = dirname(fileURLToPath(import.meta.url));

// ENV_FILE=.env.<company> builds for that company from that file ALONE
// (default .env). Nothing falls back to another company's values, so a
// missing variable shows up as a missing-env error instead of a wrong account.
export const envFile = process.env.ENV_FILE || ".env";

// Only what the deployed UI needs. The other VITE_* values are local dev only
// (VITE_CORPORATE_PROXY_URL carries the proxy password, VITE_MESSAGING_API is
// the dev backend) and must never be shipped to a customer.
const PRODUCTION_ENV_KEYS = [
  "VITE_BOOMI_MASTER_ACCOUNT_ID",
  "VITE_BOOMI_MASTER_USER_EMAIL",
  "VITE_BOOMI_MASTER_API_TOKEN",
  "VITE_RECORD_ENCRYPTION_KEY",
  "VITE_PRODUCTION_SETUP_USER_EMAIL",
  "VITE_TEST_ONLY_SETUP_USER_EMAIL"
];

// Every KEY=value of the env file (quotes removed).
export function readEnv() {
  const env = {};
  for (const line of readFileSync(join(here, "..", envFile), "utf8").split(/\r?\n/)) {
    const m = line.match(/^\s*([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*?)\s*$/);
    if (m) env[m[1]] = m[2].replace(/^(['"])(.*)\1$/, "$2");
  }
  return env;
}

// Writes the bundle to outfile; returns how many VITE_* values went in.
export async function bundleUi(outfile) {
  // The env file wins; .env.secrets only fills in what it does not set.
  const own = readEnv();
  const all = { ...missingSecrets(here, own).values, ...own };
  const env = Object.fromEntries(PRODUCTION_ENV_KEYS.filter((key) => key in all).map((key) => [key, all[key]]));
  await build({
    entryPoints: [join(here, "index.ts")],
    bundle: true,
    format: "iife",
    target: "es2019",
    outfile,
    define: { "import.meta.env": JSON.stringify(env) }
  });
  return Object.keys(env).length;
}
