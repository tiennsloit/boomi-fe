// The master Boomi credentials may also live in a separate .env.secrets file,
// shared by every app in a larger checkout (custom-ui/.env.secrets), so an
// app's own .env can keep only its ports and URLs.
//
// The env file in use wins: .env.secrets only fills in keys it does not set.
// Here each launcher profile (.env, .env.<company>) carries its own master
// account, and a stale shared .env.secrets must never replace a working one.
// With no .env.secrets at all, nothing changes.
//
// Lookup: SECRETS_FILE if set, otherwise the nearest .env.secrets walking up
// from the app folder.
import { existsSync, readFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";

export const SECRETS_FILE_NAME = ".env.secrets";

export function findSecretsFile(startDir) {
  if (process.env.SECRETS_FILE) {
    return resolve(process.env.SECRETS_FILE);
  }
  let dir = resolve(startDir);
  for (;;) {
    const candidate = join(dir, SECRETS_FILE_NAME);
    if (existsSync(candidate)) {
      return candidate;
    }
    const parent = dirname(dir);
    if (parent === dir) {
      return null;
    }
    dir = parent;
  }
}

// Every KEY=value of the file (quotes removed, comments and blanks skipped).
export function parseEnvFile(path) {
  const values = {};
  for (const line of readFileSync(path, "utf8").split(/\r?\n/)) {
    const m = line.match(/^\s*([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.*?)\s*$/);
    if (m) values[m[1]] = m[2].replace(/^(['"])(.*)\1$/, "$2");
  }
  return values;
}

// The values of .env.secrets that `present` (the env file's own values) does
// not have, or has empty. Returns { file, values }; file is null when there is
// no .env.secrets. A SECRETS_FILE that does not exist is an error.
export function missingSecrets(startDir, present) {
  const file = findSecretsFile(startDir);
  if (!file || !existsSync(file)) {
    if (process.env.SECRETS_FILE) {
      throw new Error(`SECRETS_FILE points to ${file}, which does not exist.`);
    }
    return { file: null, values: {} };
  }
  const values = {};
  for (const [key, value] of Object.entries(parseEnvFile(file))) {
    const own = present[key] !== undefined ? present[key] : process.env[key];
    if (own === undefined || String(own).trim() === "") {
      values[key] = value;
    }
  }
  return { file, values };
}
