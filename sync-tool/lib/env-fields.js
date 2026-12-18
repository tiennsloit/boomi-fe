"use strict";
// The settings a customer folder's .env holds, for the "New customer" form.
// Names only live here; values are typed in by the user and written straight
// to the new folder's .env. A test checks this list covers every variable the
// code reads, so it cannot fall behind.

const ENV_GROUPS = [
  {
    id: "production",
    title: "Customer (built into the deployed UI)",
    fields: [
      { key: "VITE_BOOMI_MASTER_ACCOUNT_ID", label: "Boomi master account ID", required: true, placeholder: "account-123456" },
      { key: "VITE_BOOMI_MASTER_USER_EMAIL", label: "Boomi master user email", required: true, type: "email" },
      { key: "VITE_BOOMI_MASTER_API_TOKEN", label: "Boomi master API token", required: true, secret: true },
      {
        key: "VITE_RECORD_ENCRYPTION_KEY",
        label: "Record encryption key",
        required: true,
        secret: true,
        generate: true,
        help: "Encrypts the customer tokens kept in the master account. Keep it: changing it later makes saved records unreadable."
      },
      { key: "VITE_PRODUCTION_SETUP_USER_EMAIL", label: "Setup user (may create Test and Production)", type: "email" },
      { key: "VITE_TEST_ONLY_SETUP_USER_EMAIL", label: "Setup user (Test only)", type: "email" }
    ]
  },
  {
    id: "dev",
    title: "Local development only (npm run dev; never shipped)",
    fields: [
      { key: "BOOMI_VALIDATE_USER_ID", label: "Dev login user (reported by the local messaging API)", type: "email", devRequired: true },
      { key: "WEB_DEV_PORT", label: "UI dev port", type: "port", default: "5173", devRequired: true },
      { key: "MESSAGING_API_PORT", label: "Messaging API port", type: "port", default: "5002", devRequired: true },
      { key: "VITE_MESSAGING_API", label: "Messaging API URL", default: "http://localhost:{MESSAGING_API_PORT}/message", devRequired: true },
      // Belongs to a network, not to a customer: never copied from another folder.
      { key: "VITE_CORPORATE_PROXY_URL", label: "Corporate proxy URL (only on a corporate network)", secret: true, noCopy: true }
    ]
  }
];

const ALL_FIELDS = ENV_GROUPS.flatMap((group) => group.fields.map((field) => ({ ...field, group: group.id })));

const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

// Fills defaults (including {OTHER_KEY} references) and checks the values.
// Returns { values, problems }. Problems name the setting, never its value.
function resolveEnvValues(input) {
  const values = {};
  for (const field of ALL_FIELDS) {
    const raw = typeof input[field.key] === "string" ? input[field.key].trim() : "";
    values[field.key] = raw;
  }
  for (const field of ALL_FIELDS) {
    if (!values[field.key] && field.default) {
      values[field.key] = field.default.replace(/\{([A-Z0-9_]+)\}/g, (_m, key) => values[key] || "");
    }
  }
  const problems = [];
  for (const field of ALL_FIELDS) {
    const value = values[field.key];
    if (!value) {
      if (field.required) {
        problems.push(`${field.label} is required.`);
      }
      continue;
    }
    if (/[\r\n]/.test(value)) {
      problems.push(`${field.label} must be one line.`);
    } else if (field.type === "email" && !EMAIL.test(value)) {
      problems.push(`${field.label} is not an email address.`);
    } else if (field.type === "port" && !(/^\d+$/.test(value) && Number(value) > 0 && Number(value) < 65536)) {
      problems.push(`${field.label} must be a port number.`);
    }
  }
  return { values, problems };
}

// dotenv cuts an unquoted value at " #", so quote anything unusual. Single
// quotes keep the value exactly as typed.
function quoteEnv(value) {
  if (!/[#\s"'`\\]/.test(value)) {
    return value;
  }
  return value.includes("'") ? `"${value}"` : `'${value}'`;
}

// .env text for a new customer folder.
function renderEnv(values, { customerName = "", createdAt = new Date() } = {}) {
  const lines = [
    `# Boomi custom UI settings${customerName ? ` for ${customerName}` : ""}.`,
    `# Made by Boomi Customer Sync on ${createdAt.toISOString().slice(0, 10)}.`,
    "# Holds real credentials: never commit or send this file.",
    ""
  ];
  for (const group of ENV_GROUPS) {
    lines.push(`# ${group.title}`);
    for (const field of group.fields) {
      if (field.help) {
        lines.push(`# ${field.help}`);
      }
      const value = values[field.key] || "";
      lines.push(value ? `${field.key}=${quoteEnv(value)}` : `# ${field.key}=`);
    }
    lines.push("");
  }
  return lines.join("\n");
}

module.exports = { ENV_GROUPS, ALL_FIELDS, resolveEnvValues, renderEnv };
