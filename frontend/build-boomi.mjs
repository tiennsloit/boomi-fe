// Deployed Boomi bundle (npm run build:boomi).
//
// esbuild does not know about import.meta.env, so the VITE_* values from the
// project-root .env are inlined here — the same file and variables the Vite
// dev server uses (see vite.config.js / constants.ts).

import { build } from "esbuild";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";

const here = dirname(fileURLToPath(import.meta.url));

// ENV_FILE=.env.<company> builds the bundle for that company from that file
// ALONE (default .env). Nothing falls back to another company's values, so a
// missing variable shows up as a missing-env error instead of a wrong account.
const envFile = process.env.ENV_FILE || ".env";
// Only what the deployed UI needs. The other VITE_* values are local dev only
// (VITE_CORPORATE_PROXY_URL carries the proxy password, VITE_MESSAGING_API is the
// dev backend) and must never be shipped to a customer.
const PRODUCTION_ENV_KEYS = [
  "VITE_BOOMI_MASTER_ACCOUNT_ID",
  "VITE_BOOMI_MASTER_USER_EMAIL",
  "VITE_BOOMI_MASTER_API_TOKEN",
  "VITE_RECORD_ENCRYPTION_KEY",
  "VITE_PRODUCTION_SETUP_USER_EMAIL",
  "VITE_TEST_ONLY_SETUP_USER_EMAIL"
];

const env = {};
for (const line of readFileSync(join(here, "..", envFile), "utf8").split(/\r?\n/)) {
  const m = line.match(/^\s*(VITE_[A-Za-z0-9_]+)\s*=\s*(.*?)\s*$/);
  if (m && PRODUCTION_ENV_KEYS.includes(m[1])) env[m[1]] = m[2].replace(/^(['"])(.*)\1$/, "$2");
}

await build({
  entryPoints: [join(here, "index.ts")],
  bundle: true,
  format: "iife",
  target: "es2019",
  outfile: join(here, "build", "index.js"),
  define: { "import.meta.env": JSON.stringify(env) }
});

console.log(`build/index.js built with ${Object.keys(env).length} VITE_* value(s) from ${envFile}`);
