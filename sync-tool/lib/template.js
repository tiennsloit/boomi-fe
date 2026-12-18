"use strict";
// The customer template: a customer folder with everything customer-specific
// taken out (.env, build output, leftovers). It is kept in a private S3 bucket,
// never in git. "New customer" unpacks it into a new folder, writes that
// customer's .env from the form, applies their colours and copies the latest
// shared code from this project.

const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");
const { FORBIDDEN_PATH } = require("./config");
const { makeZip } = require("./zip");
const { readZip } = require("./unzip");
const { resolveEnvValues, renderEnv } = require("./env-fields");

// Always left out of a template, whatever the map says.
const ALWAYS_EXCLUDED = /(^|\/)(\.env[^/]*|node_modules|\.git|\.sync-backup|dist|dist-ssr|\.preview-dist|\.vscode|\.idea|\.claude|\.DS_Store|Thumbs\.db)(\/|$)|\.(zip|log)$/i;

const TEMPLATE_INFO = "template.json";

function isExcluded(relative, extra) {
  if (ALWAYS_EXCLUDED.test(relative)) {
    return true;
  }
  return extra.some((rule) => (rule.endsWith("/") ? relative.startsWith(rule) : relative === rule));
}

// Files of a customer folder that belong in the template: [{ name, data }].
function collectTemplateFiles(folder, map) {
  const extra = map.templateExclude || [];
  const files = [];
  const walk = (dir) => {
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      const full = path.join(dir, entry.name);
      const relative = path.relative(folder, full).split(path.sep).join("/");
      if (isExcluded(entry.isDirectory() ? `${relative}/` : relative, extra) || isExcluded(relative, extra)) {
        continue;
      }
      if (entry.isDirectory()) {
        walk(full);
      } else if (entry.isFile()) {
        files.push({ name: relative, data: fs.readFileSync(full) });
      }
    }
  };
  walk(folder);
  return files.sort((a, b) => a.name.localeCompare(b.name));
}

const HARDCODED_SECRET = /(token|password|passwd|secret|api[_-]?key)\w*["']?\s*[:=|][^\n]{0,60}["'`][0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}["'`]/i;

// Values from the folder's own .env that must not end up in the template.
// Returns the names of the settings found and where; never the values.
function secretScan(folder, files) {
  let envText = "";
  try {
    envText = fs.readFileSync(path.join(folder, ".env"), "utf8");
  } catch {
    envText = "";
  }
  const secrets = [];
  for (const line of envText.split(/\r?\n/)) {
    const match = line.match(/^\s*([A-Za-z0-9_]+)\s*=\s*(.*?)\s*$/);
    if (!match || line.trim().startsWith("#")) {
      continue;
    }
    const value = match[2].replace(/^["']|["']$/g, "");
    // Ports, flags and local URLs are not secret and appear in code legitimately.
    if (value.length >= 8 && !/^\d+$/.test(value) && !/^https?:\/\/(localhost|127\.0\.0\.1)(:\d+)?(\/|$)/i.test(value)) {
      secrets.push({ key: match[1], value });
    }
  }
  const hits = [];
  for (const file of files) {
    const text = file.data.toString("latin1");
    // A token, password or key written straight into the code (Boomi API tokens are UUIDs).
    if (HARDCODED_SECRET.test(text)) {
      hits.push({ file: file.name, key: "a hard-coded token or password" });
    }
    if (/\.(png|gif|jpe?g|ico|woff2?|ttf)$/i.test(file.name)) {
      continue;
    }
    for (const secret of secrets) {
      if (text.includes(secret.value)) {
        hits.push({ file: file.name, key: secret.key });
      }
    }
  }
  return hits;
}

// Zip for upload, plus a summary. Refuses if a setting value is found in a file.
function buildTemplate(folder, map, { sourceCommit = "unknown", now = new Date() } = {}) {
  if (!fs.existsSync(path.join(folder, map.themeFile))) {
    throw new Error(`This does not look like a customer folder: ${map.themeFile} is missing.`);
  }
  const files = collectTemplateFiles(folder, map);
  const hits = secretScan(folder, files);
  if (hits.length) {
    throw new Error(
      "Refusing to make the template: values from this folder's .env were found in " +
        hits.map((hit) => `${hit.file} (${hit.key})`).join(", ") +
        ". Remove them from those files first."
    );
  }
  const info = {
    createdAt: now.toISOString(),
    sourceCommit,
    files: files.length,
    bytes: files.reduce((sum, file) => sum + file.data.length, 0)
  };
  const zip = makeZip([...files, { name: TEMPLATE_INFO, data: Buffer.from(JSON.stringify(info, null, 2) + "\n") }]);
  return { zip, info, files: files.map((file) => ({ name: file.name, bytes: file.data.length })) };
}

function readTemplate(zipBuffer) {
  const entries = readZip(zipBuffer);
  for (const entry of entries) {
    const normalized = entry.name.replace(/\\/g, "/");
    if (normalized.startsWith("/") || /^[a-zA-Z]:/.test(normalized) || normalized.split("/").includes("..") || FORBIDDEN_PATH.test(normalized)) {
      throw new Error(`The template contains a path that is not allowed: ${entry.name}`);
    }
  }
  const infoEntry = entries.find((entry) => entry.name === TEMPLATE_INFO);
  return {
    info: infoEntry ? JSON.parse(infoEntry.data.toString("utf8")) : {},
    files: entries.filter((entry) => entry.name !== TEMPLATE_INFO)
  };
}

// ---- Colours -------------------------------------------------------------

const COLOR_LABELS = {
  "--brand-primary": "Main colour (buttons, active tab, links)",
  "--brand-primary-dark": "Main colour, darker (hover, pressed)",
  "--brand-ink": "Text",
  "--brand-slate": "Secondary text",
  "--brand-panel": "Panels and cards",
  "--brand-border": "Borders",
  "--brand-surface": "Light background areas",
  "--brand-danger": "Errors",
  "--page-bg-top": "Page background (top)",
  "--page-bg-bottom": "Page background (bottom)"
};

const expandHex = (hex) => {
  const h = hex.toLowerCase().replace("#", "");
  return "#" + (h.length === 3 ? h.split("").map((c) => c + c).join("") : h);
};
const rgbOf = (hex) => {
  const h = expandHex(hex).slice(1);
  return [0, 2, 4].map((i) => parseInt(h.slice(i, i + 2), 16));
};

// The stylesheet's colour tokens (--name: #hex), in order: [{ name, value, label }].
function readThemeColors(css) {
  const colors = [];
  const seen = new Set();
  for (const match of css.matchAll(/(--[a-z0-9-]+)\s*:\s*(#[0-9a-f]{6}|#[0-9a-f]{3})\b\s*;/gi)) {
    if (!seen.has(match[1])) {
      seen.add(match[1]);
      colors.push({ name: match[1], value: expandHex(match[2]), label: COLOR_LABELS[match[1]] || match[1] });
    }
  }
  return colors;
}

// Sets new token values. rgba() shades written from a token's colour (for
// example a faint tint of the main colour) follow it.
function applyThemeColors(css, changes) {
  const current = readThemeColors(css);
  let out = css;
  for (const color of current) {
    const next = changes[color.name];
    if (!next || !/^#[0-9a-f]{6}$/i.test(next) || expandHex(next) === color.value) {
      continue;
    }
    const pattern = new RegExp(`(${color.name.replace(/-/g, "\\-")}\\s*:\\s*)#[0-9a-fA-F]{3,6}\\b`, "g");
    out = out.replace(pattern, `$1${next.toLowerCase()}`);
    const sharesRgb = current.some((other) => other !== color && other.value === color.value);
    if (!sharesRgb) {
      const [r, g, b] = rgbOf(color.value);
      const [nr, ng, nb] = rgbOf(next);
      out = out.replace(new RegExp(`rgba\\(\\s*${r}\\s*,\\s*${g}\\s*,\\s*${b}\\s*,`, "g"), `rgba(${nr},${ng},${nb},`);
    }
  }
  return out;
}

// index.html loads the stylesheet as index.css?v=N; a new N makes browsers and
// the CDN fetch the new colours.
const bumpCssVersion = (html) => html.replace(/(index\.css\?v=)(\d+)/, (_m, prefix, n) => `${prefix}${Number(n) + 1}`);

// ---- New customer --------------------------------------------------------

const slugify = (name) =>
  name
    .toLowerCase()
    .normalize("NFKD")
    .replace(/[^\w\s-]/g, "")
    .trim()
    .replace(/[\s_]+/g, "-")
    .replace(/-+/g, "-")
    .slice(0, 60);

function createCustomer({ templateZip, parentDir, folderName, customerName, env, colors, sourceRoot, map, copyLatest = true, now = new Date() }) {
  if (!folderName || /[\\/:*?"<>|]/.test(folderName) || folderName.startsWith(".")) {
    throw new Error("Choose a simple folder name (letters, numbers, dashes).");
  }
  if (!parentDir || !fs.statSync(parentDir).isDirectory()) {
    throw new Error("The folder to create it in does not exist.");
  }
  const dest = path.join(parentDir, folderName);
  if (fs.existsSync(dest) && fs.readdirSync(dest).length) {
    throw new Error(`${dest} already exists and is not empty. Pick another name.`);
  }
  const { values, problems } = resolveEnvValues(env || {});
  if (problems.length) {
    throw new Error(problems.join(" "));
  }
  const template = readTemplate(templateZip);

  fs.mkdirSync(dest, { recursive: true });
  for (const file of template.files) {
    const target = path.join(dest, ...file.name.split("/"));
    fs.mkdirSync(path.dirname(target), { recursive: true });
    fs.writeFileSync(target, file.data);
  }

  // Colours.
  const cssPath = path.join(dest, map.themeFile);
  let colorsChanged = 0;
  if (fs.existsSync(cssPath) && colors && Object.keys(colors).length) {
    const before = fs.readFileSync(cssPath, "utf8");
    const after = applyThemeColors(before, colors);
    if (after !== before) {
      fs.writeFileSync(cssPath, after);
      colorsChanged = readThemeColors(before).filter((c, i) => c.value !== readThemeColors(after)[i].value).length;
      const htmlPath = path.join(dest, map.themeHtml);
      if (fs.existsSync(htmlPath)) {
        fs.writeFileSync(htmlPath, bumpCssVersion(fs.readFileSync(htmlPath, "utf8")));
      }
    }
  }

  // Latest shared code from this project, so the folder starts current.
  const copied = [];
  if (copyLatest && sourceRoot) {
    for (const entry of map.files) {
      const from = path.join(sourceRoot, entry.from);
      if (fs.existsSync(from)) {
        const to = path.join(dest, ...entry.to.split("/"));
        fs.mkdirSync(path.dirname(to), { recursive: true });
        fs.writeFileSync(to, fs.readFileSync(from, "latin1").replace(/\r\n/g, "\n"), "latin1");
        copied.push(entry.to);
      }
    }
  }

  // The customer's settings, readable by the owner only where the OS allows it.
  fs.writeFileSync(path.join(dest, ".env"), renderEnv(values, { customerName, createdAt: now }), { mode: 0o600 });

  return {
    folder: dest,
    files: template.files.length,
    templateCreatedAt: template.info.createdAt || null,
    colorsChanged,
    copied,
    envKeysSet: Object.keys(values).filter((key) => values[key]).length
  };
}

// A random record encryption key, as the .env comment describes.
const newRecordKey = () => crypto.randomBytes(32).toString("base64url");

module.exports = {
  ALWAYS_EXCLUDED,
  collectTemplateFiles,
  secretScan,
  buildTemplate,
  readTemplate,
  readThemeColors,
  applyThemeColors,
  bumpCssVersion,
  slugify,
  createCustomer,
  newRecordKey
};
