// Boomi configuration used by the web UI (live api.boomi.com).
//
// Values come from the project-root .env (copy .env.example to .env). Vite
// loads that file automatically and exposes the VITE_* variables here as
// import.meta.env.*. The deployed Boomi build (npm run build:boomi,
// build-boomi.mjs) inlines the same VITE_* values from that .env.
//
// There are no fallback values. A missing required variable is collected in
// MISSING_ENV, and initialize() in index.ts shows it on the page instead of
// starting — rather than silently using some other account.
//
// The customer account's own API token is not configured here either: it is
// read from the master account record (or entered on the setup form), see
// ensureAccountSetup() in index.ts. The logged-in user comes from the
// messaging library (server/server.js in local dev), and the account id is
// that user id with its trailing ".<atom>" segment trimmed
// ("acme-ABC123.XYZ789" -> "acme-ABC123"), see getBoomiAccountId().
// The API gateway base URL comes from the runtime's Shared Web Server.

// Names of required variables that are missing or blank in .env.
export const MISSING_ENV: string[] = [];

function readEnv(name: string): string {
  const raw = import.meta.env?.[name] as string | undefined;
  return typeof raw === "string" ? raw.trim() : "";
}

function requireEnv(name: string): string {
  const value = readEnv(name);
  if (!value) {
    MISSING_ENV.push(name);
  }
  return value;
}

// Master account that records which customer accounts have been set up: one
// folder per account, named "<accountId>-<apiToken>", holding a child folder
// named after the account's admin email. A dedicated master account will
// replace the current one later.
export const BOOMI_MASTER_ACCOUNT_ID = requireEnv("VITE_BOOMI_MASTER_ACCOUNT_ID");

// Platform user ("BOOMI_TOKEN.<email>") + API token for the master account.
export const BOOMI_MASTER_USER_EMAIL = requireEnv("VITE_BOOMI_MASTER_USER_EMAIL");
export const BOOMI_MASTER_API_TOKEN = requireEnv("VITE_BOOMI_MASTER_API_TOKEN");

// Optional: these users set up accounts they are not on the mail domain of, so
// the setup form also asks for the account id. The first may create Test and
// Production environments, the second only Test. Unset means nobody has that
// role; a reserved ".invalid" address stands in so an empty logged-in mail can
// never match. This is a UI convenience only, not an access control: it is
// checked in the browser, so Boomi itself must enforce who may do what.
const UNSET_SETUP_USER = "unset-setup-user@example.invalid";
export const PRODUCTION_SETUP_USER_EMAIL = readEnv("VITE_PRODUCTION_SETUP_USER_EMAIL") || UNSET_SETUP_USER;
export const TEST_ONLY_SETUP_USER_EMAIL = readEnv("VITE_TEST_ONLY_SETUP_USER_EMAIL") || UNSET_SETUP_USER;

// Secret that encrypts the customer API token in master record folder names
// (see record-crypto.ts). Changing it makes existing encrypted records
// unreadable.
export const RECORD_ENCRYPTION_KEY = requireEnv("VITE_RECORD_ENCRYPTION_KEY");

// Optional, local dev only: HTTP proxy for outbound Boomi calls on networks
// where api.boomi.com is not reachable directly, as a URL with credentials if
// needed: "http://user:password@proxy-host:9090". Unset means no proxy.
export const CORPORATE_PROXY_URL = readEnv("VITE_CORPORATE_PROXY_URL");
