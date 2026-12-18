"use strict";
// The "Boomi account" form in the launcher: every setting a project profile
// (.env / .env.<name> at the project root) needs, so a new Boomi account can be
// entered without a text editor. Project profiles always run this project's own
// frontend, i.e. the generic theme.
//
// Secrets go one way: the window may send them here to be written, but this
// module never hands a saved secret back; it only says which ones are set.

const fs = require("node:fs");
const path = require("node:path");
const { parseEnv } = require("node:util");
const { isEnvName } = require("./vault");
const { THEME_KEY } = require("./themes");

const API_ROOT = "https://api.boomi.com/api/rest/v1";
const TOKEN_PREFIX = "BOOMI_TOKEN.";

const ACCOUNT_GROUPS = [
  {
    title: "Boomi master account (keeps the record of every set-up customer)",
    fields: [
      { key: "VITE_BOOMI_MASTER_ACCOUNT_ID", label: "Account ID", required: true, placeholder: "yourcompany-AB12CD", help: "Settings → Account Information and Setup → Account ID." },
      { key: "VITE_BOOMI_MASTER_USER_EMAIL", label: "User email", required: true, type: "email", placeholder: "you@example.com", help: "The user who owns the API token. BOOMI_TOKEN. is added for you." },
      { key: "VITE_BOOMI_MASTER_API_TOKEN", label: "Platform API token", required: true, secret: true, help: "In Boomi: Settings → Account Information and Setup → Platform API Tokens → Add Token. Sign in there as the user above: a token only works with its own user." },
      {
        key: "VITE_RECORD_ENCRYPTION_KEY",
        label: "Record encryption key",
        required: true,
        secret: true,
        generate: true,
        help: "Encrypts the customer tokens saved in the master account. A new account can use a new key; changing it later makes saved records unreadable."
      }
    ]
  },
  {
    title: "Signed-in user for local runs",
    fields: [
      {
        key: "BOOMI_VALIDATE_USER_ID",
        label: "Device login user",
        required: true,
        type: "login",
        placeholder: "admin@yourcompany-AB12CD.ABC123",
        help: "What the printer would report: <name>@<customer account ID>.<6 letters or digits>. Its account is the one templates and connections are made in."
      }
    ]
  },
  {
    title: "Setup users (optional)",
    fields: [
      { key: "VITE_PRODUCTION_SETUP_USER_EMAIL", label: "May set up Test and Production", type: "email", help: "For users not on the customer's mail domain." },
      { key: "VITE_TEST_ONLY_SETUP_USER_EMAIL", label: "May set up Test only", type: "email" }
    ]
  },
  {
    title: "This computer",
    fields: [
      { key: "WEB_DEV_PORT", label: "UI port", type: "port", required: true, default: "5180" },
      { key: "MESSAGING_API_PORT", label: "Messaging API port", type: "port", required: true, default: "5002" },
      { key: "VITE_CORPORATE_PROXY_URL", label: "Corporate proxy URL", secret: true, help: "Only on a corporate network." }
    ]
  }
];

const FIELDS = ACCOUNT_GROUPS.flatMap((group) => group.fields);
const DERIVED_KEYS = ["VITE_MESSAGING_API", "BOOMI_MASTER_API_TOKEN"];

const SECRET_KEYS = FIELDS.filter((field) => field.secret).map((field) => field.key);
const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
// The same rule the UI uses to find the customer account in the login.
const LOGIN = /^[^\s@]+@([A-Za-z0-9._-]+)\.[A-Z0-9]{6}$/;

function readEnv(file) {
  try {
    return parseEnv(fs.readFileSync(file, "utf8"));
  } catch {
    return {};
  }
}

// "" or "Default" means .env; anything else .env.<name>.
function accountFile(name) {
  const clean = String(name || "").trim();
  const file = !clean || clean.toLowerCase() === "default" ? ".env" : `.env.${clean}`;
  if (!isEnvName(file)) {
    throw new Error("Use only letters, digits, '-' and '_' in the name (and not example, local or from-vault).");
  }
  return file;
}

const bareEmail = (value) => String(value || "").trim().replace(/^BOOMI_TOKEN\./i, "");

// What the form shows for a file (a name in root, or a full path): plain values, and only whether each secret is set.
function accountForm(root, file) {
  const example = readEnv(path.join(root, ".env.example"));
  const current = file ? readEnv(path.resolve(root, file)) : {};
  const values = {};
  const secretsSet = [];
  for (const field of FIELDS) {
    if (field.secret) {
      if (String(current[field.key] || "").trim()) {
        secretsSet.push(field.key);
      }
      continue;
    }
    values[field.key] = String(current[field.key] || example[field.key] || field.default || "").trim();
  }
  values.VITE_BOOMI_MASTER_USER_EMAIL = bareEmail(values.VITE_BOOMI_MASTER_USER_EMAIL);
  return { groups: ACCOUNT_GROUPS, values, secretsSet };
}

// The full set of values to write. A secret left blank keeps the file's current
// one. Problems name the setting, never its value.
function resolveAccount(input, existing = {}) {
  const values = {};
  for (const field of FIELDS) {
    const typed = typeof input[field.key] === "string" ? input[field.key].trim() : "";
    values[field.key] = typed || (field.secret ? String(existing[field.key] || "").trim() : "") || field.default || "";
  }
  const problems = [];
  for (const field of FIELDS) {
    const value = values[field.key];
    if (!value) {
      if (field.required) problems.push(`${field.label} is required.`);
      continue;
    }
    if (/[\r\n]/.test(value)) {
      problems.push(`${field.label} must be one line.`);
    } else if (field.type === "email" && !EMAIL.test(bareEmail(value))) {
      problems.push(`${field.label} is not an email address.`);
    } else if (field.type === "port" && !(/^\d+$/.test(value) && Number(value) > 0 && Number(value) < 65536)) {
      problems.push(`${field.label} must be a port number.`);
    } else if (field.type === "login" && !LOGIN.test(value)) {
      problems.push(`${field.label} must look like name@<account ID>.ABC123 (6 capital letters or digits at the end).`);
    }
  }
  if (values.WEB_DEV_PORT && values.WEB_DEV_PORT === values.MESSAGING_API_PORT) {
    problems.push("The UI and messaging API ports must differ.");
  }
  values.VITE_BOOMI_MASTER_USER_EMAIL = values.VITE_BOOMI_MASTER_USER_EMAIL && TOKEN_PREFIX + bareEmail(values.VITE_BOOMI_MASTER_USER_EMAIL);
  // Derived: the UI's messaging address, and the older copy of the token that
  // .env.example still lists.
  values.VITE_MESSAGING_API = values.MESSAGING_API_PORT ? `http://localhost:${values.MESSAGING_API_PORT}/message` : "";
  values.BOOMI_MASTER_API_TOKEN = values.VITE_BOOMI_MASTER_API_TOKEN;
  return { values, problems };
}

function quoteEnv(value) {
  if (!/[#\s"'`\\]/.test(value)) return value;
  return value.includes("'") ? `"${value}"` : `'${value}'`;
}

function renderAccountEnv(values, { name = "", createdAt = new Date(), others = {} } = {}) {
  const lines = [
    `# Boomi account settings${name ? ` (${name})` : ""}, runs the generic theme.`,
    `# Written by the Boomi Launcher on ${createdAt.toISOString().slice(0, 10)}.`,
    "# Holds real credentials: git-ignored, never commit or send this file.",
    ""
  ];
  const line = (key) => lines.push(values[key] ? `${key}=${quoteEnv(values[key])}` : `# ${key}=`);
  for (const group of ACCOUNT_GROUPS) {
    lines.push(`# ${group.title}`);
    group.fields.forEach((field) => line(field.key));
    lines.push("");
  }
  lines.push("# Derived");
  line("VITE_MESSAGING_API");
  line("BOOMI_MASTER_API_TOKEN");
  lines.push("");
  // Settings the form does not manage (the theme, anything added by hand) stay.
  const kept = Object.entries(others).filter(([key, value]) => value !== "" && /^[A-Za-z_][A-Za-z0-9_]*$/.test(key));
  if (kept.length) {
    lines.push("# Other settings");
    kept.forEach(([key, value]) => lines.push(`${key}=${quoteEnv(String(value))}`));
    lines.push("");
  }
  return lines.join("\n");
}

// Writes the file, keeping the old one as <file>.bak-<time> (never listed as a
// profile). Returns the backup's name, or "" if there was nothing to keep.
function writeAccount(root, file, input, { name = "", now = Date.now() } = {}) {
  const target = path.join(root, file);
  const existing = readEnv(target);
  const { values, problems } = resolveAccount(input, existing);
  if (problems.length) {
    throw new Error(problems.join(" "));
  }
  let backup = "";
  if (fs.existsSync(target)) {
    backup = `${file}.bak-${now}`;
    fs.copyFileSync(target, path.join(root, backup));
  }
  const managed = new Set([...FIELDS.map((field) => field.key), ...DERIVED_KEYS]);
  const others = Object.fromEntries(Object.entries(existing).filter(([key]) => !managed.has(key)));
  fs.writeFileSync(target, renderAccountEnv(values, { name, createdAt: new Date(now), others }), { mode: 0o600 });
  return { file, backup, values };
}

// Changes a customer folder's own .env: only the settings that differ, so its
// comments and layout stay. The old file goes to backupDir, outside the folder,
// because a customer's .gitignore may not cover a .env.bak file.
function updateAccount(file, input, { backupDir, now = Date.now() }) {
  const existing = readEnv(file);
  const { values, problems } = resolveAccount(input, existing);
  if (problems.length) {
    throw new Error(problems.join(" "));
  }
  const changes = {};
  for (const field of FIELDS) {
    const value = values[field.key];
    const same = field.type === "email" ? bareEmail(value) === bareEmail(existing[field.key]) : value === (existing[field.key] || "");
    if (!same && !(value === field.default && !existing[field.key])) {
      changes[field.key] = value;
    }
  }
  if (changes.MESSAGING_API_PORT) {
    changes.VITE_MESSAGING_API = values.VITE_MESSAGING_API;
  }
  // The older copy of the token follows it, so a revoked one is not left behind.
  if (existing.BOOMI_MASTER_API_TOKEN && existing.BOOMI_MASTER_API_TOKEN !== values.BOOMI_MASTER_API_TOKEN) {
    changes.BOOMI_MASTER_API_TOKEN = values.BOOMI_MASTER_API_TOKEN;
  }
  if (!Object.keys(changes).length) {
    return { changed: [], backup: "" };
  }
  fs.mkdirSync(backupDir, { recursive: true, mode: 0o700 });
  const backup = path.join(backupDir, `${path.basename(path.dirname(file))}.env.bak-${now}`);
  fs.copyFileSync(file, backup);
  fs.chmodSync(backup, 0o600);
  Object.entries(changes).forEach(([key, value]) => setEnvValue(file, key, value));
  return { changed: Object.keys(changes), backup };
}

// Sets one setting in a settings file, keeping every other line as it is.
// An empty value removes the setting.
function setEnvValue(file, key, value) {
  const text = fs.existsSync(file) ? fs.readFileSync(file, "utf8") : "";
  const pattern = new RegExp(`^\\s*(export\\s+)?${key}\\s*=.*$`);
  const lines = text.split(/\r?\n/);
  const at = lines.findIndex((line) => pattern.test(line));
  const out = lines.filter((line) => !pattern.test(line));
  while (out.length && out[out.length - 1] === "") {
    out.pop();
  }
  if (value) {
    out.splice(at < 0 ? out.length : at, 0, `${key}=${quoteEnv(value)}`);
  }
  fs.writeFileSync(file, `${out.join("\n")}\n`, { mode: 0o600 });
}

// themes: the list from listThemes() for this project.
function setTheme(file, theme, themes) {
  if (!themes.some((item) => item.id === theme)) {
    throw new Error(`Unknown theme: ${theme}`);
  }
  // Generic is the default, so it is stored as no setting at all.
  setEnvValue(file, THEME_KEY, theme === "generic" ? "" : theme);
}

// Signs in to the master account with the typed (or saved) token.
async function checkMaster(values, fetchImpl = fetch) {
  const account = values.VITE_BOOMI_MASTER_ACCOUNT_ID;
  const auth = Buffer.from(`${values.VITE_BOOMI_MASTER_USER_EMAIL}:${values.VITE_BOOMI_MASTER_API_TOKEN}`).toString("base64");
  let response;
  try {
    response = await fetchImpl(`${API_ROOT}/${encodeURIComponent(account)}/Account/${encodeURIComponent(account)}`, {
      headers: { Authorization: `Basic ${auth}`, Accept: "application/json" }
    });
  } catch (error) {
    return { ok: false, message: `Could not reach Boomi: ${error.message || error}` };
  }
  const text = await response.text();
  if (!response.ok) {
    const reason = (/<Data>([^<]*)<\/Data>/.exec(text) || [])[1] || (() => { try { return JSON.parse(text).message; } catch { return ""; } })();
    return { ok: false, message: `Boomi refused the master account sign-in (HTTP ${response.status})${reason ? `: ${reason}` : "."}` };
  }
  let data = {};
  try {
    data = JSON.parse(text);
  } catch {
    // An unexpected body still means the sign-in worked.
  }
  return {
    ok: true,
    message: `Signed in to ${data.name ? `"${data.name}" (${account})` : account}${data.status ? `, status ${data.status}` : ""}${data.expirationDate ? `, expires ${String(data.expirationDate).slice(0, 10)}` : ""}.`
  };
}

module.exports = { setTheme, setEnvValue, ACCOUNT_GROUPS, SECRET_KEYS, accountFile, accountForm, resolveAccount, renderAccountEnv, writeAccount, updateAccount, checkMaster, readEnv };
