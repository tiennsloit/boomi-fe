// Configuration for the local dev servers.
//
// Loaded from the project-root .env (copy .env.example to .env) via dotenv.
// There are no fallback values: each server asks for the variables it needs
// with requireEnv(), which stops it at startup naming every missing one —
// rather than silently running against some other account.

import dotenv from "dotenv";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";

const here = dirname(fileURLToPath(import.meta.url));
// ENV_FILE selects another env file in the project root (e.g. ENV_FILE=.env.acme
// to run against a specific company); default is .env.
dotenv.config({ path: join(here, "..", process.env.ENV_FILE || ".env") });

// Returns { NAME: value } for each name; throws listing all that are missing.
export function requireEnv(...names) {
  const values = {};
  const missing = [];

  names.forEach((name) => {
    const value = (process.env[name] || "").trim();
    if (!value) {
      missing.push(name);
    }
    values[name] = value;
  });

  if (missing.length) {
    throw new Error(`Missing ${missing.join(", ")} in .env (see .env.example).`);
  }

  return values;
}
