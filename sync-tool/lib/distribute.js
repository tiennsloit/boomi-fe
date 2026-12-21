"use strict";
// "Prepare for distribute": a ready-to-run copy of the project for one company,
// for a customer's computer (Windows 11 included). It holds:
//   .env        that company's settings, so nothing has to be set up there
//   server/     the local dev messaging API (only for development)
//   frontend/   the UI, with the company's theme if one is chosen
//   START-HERE.md
// The customer runs "npm run start" in server/ and in frontend/; packages
// install on the first start. "npm run build" in frontend/ makes the bundle to
// deploy, which calls the host's own messaging library (no server/).
//
// The folder holds secrets: it is meant to be zipped, sent and then deleted.

const fs = require("node:fs");
const path = require("node:path");
const { parseEnv } = require("node:util");
const { THEME_FILE } = require("./themes");

const PARTS = ["frontend", "server"];
const ROOT_FILES = [".env.example", ".gitignore", ".gitattributes"];

// Never copied: installed packages, build output, assistant memory, local
// tool files, one-off dumps, and themes (only the chosen one is added).
const SKIP_NAMES = new Set(["node_modules", "dist", "dist.new", "build", ".claude-memory", ".gu-memory", ".claude", ".DS_Store", ".git", "themes"]);
const SKIP_PATTERNS = [/^_verify_/, /^sf_.*\.xml$/, /^\.env(\..*)?$/, /\.log$/];

// This computer only: the corporate proxy (it carries a password) and the
// local tool's choice of env file.
const DROP_KEYS = new Set(["VITE_CORPORATE_PROXY_URL", "HTTPS_PROXY", "HTTP_PROXY", "https_proxy", "http_proxy", "ENV_FILE"]);

function skipped(name) {
  return SKIP_NAMES.has(name) || SKIP_PATTERNS.some((pattern) => pattern.test(name));
}

function copyTree(from, to, copied, base) {
  fs.mkdirSync(to, { recursive: true });
  for (const entry of fs.readdirSync(from, { withFileTypes: true })) {
    if (skipped(entry.name) || entry.isSymbolicLink()) {
      continue;
    }
    const source = path.join(from, entry.name);
    const target = path.join(to, entry.name);
    if (entry.isDirectory()) {
      copyTree(source, target, copied, base);
    } else if (entry.isFile()) {
      fs.copyFileSync(source, target);
      copied.push(path.relative(base, target).split(path.sep).join("/"));
    }
  }
}

// The company's settings file, ready for the customer: this computer's proxy
// removed, the chosen theme set. Other lines (and comments) are kept as they are.
function customerEnv(text, theme) {
  // Commented-out lines count too: "# VITE_CORPORATE_PROXY_URL=http://user:pass@…"
  // still carries the proxy password.
  const lines = text.split(/\r?\n/).filter((line) => {
    const key = (/^[\s#]*(?:export\s+)?([A-Za-z_][A-Za-z0-9_]*)\s*=/.exec(line.replace(/^\s*#\s*\([^)]*\)\s*/, "# ")) || [])[1];
    if (/:\/\/[^\s/@:]+:[^\s/@]+@/.test(line)) {
      return false; // any URL with a user:password in it
    }
    return !key || (!DROP_KEYS.has(key) && key !== "VITE_UI_THEME");
  });
  while (lines.length && !lines[lines.length - 1].trim()) {
    lines.pop();
  }
  if (theme && theme !== "generic") {
    lines.push("", "# Look of the UI: frontend/themes/" + theme + ".css", `VITE_UI_THEME=${theme}`);
  }
  return (
    "# Settings for this copy of Boomi Settings. Ready to use: no setup needed.\n" +
    "# Holds secrets (the Boomi API token): never commit it or share it further.\n\n" +
    lines.join("\n") +
    "\n"
  );
}

// Scripts the customer runs. "start" installs packages on the first run.
// "build" makes dist/ the way this project always has: index.html, css/
// (UI kit *.mdpi.min.css + index.css) and js/ (UI kit *.sm.ui.min.js +
// index.js); the page loads the platform's messaging library (MESSAGING_LIB_URL).
// "build:boomi" makes the single-file bundle for the Boomi platform.
function customerScripts(part, scripts) {
  const next = { ...scripts };
  next.prestart = "node scripts/ensure-packages.mjs";
  if (part === "frontend") {
    next.start = "vite";
    next.prebuild = "node scripts/ensure-packages.mjs";
    next.build = "node build-dist.mjs";
    next["build:boomi"] = "node build-boomi.mjs";
  } else {
    next.start = "node server.js";
    delete next.dev;
  }
  return next;
}

function guide({ name, uiPort, apiPort, theme }) {
  return `# Boomi Settings: ${name}

Everything is set up: the settings are in \`.env\` next to this file.

## Run it (Windows, macOS or Linux)

You need **Node.js 20 or newer** (https://nodejs.org, the LTS version).

1. Open a terminal in the \`server\` folder and run:

       npm run start

2. Open a second terminal in the \`frontend\` folder and run:

       npm run start

3. Open http://localhost:${uiPort}/ in your browser.

The first start installs the packages (a minute or two). After that it starts
right away. Keep both terminals open while you work; Ctrl+C stops each one.

## Develop

Edit the files in \`frontend/\`; the page reloads by itself. \`server/\` is only
the local stand-in for Boomi's messaging library (port ${apiPort}); it is not
deployed.

## Build for your server

In \`frontend/\` run:

    npm run build

This makes \`frontend/dist/\`:

    dist/index.html
    dist/css/   the UI kit's *.mdpi.min.css and index.css (the theme's own file, or the generic styles)
    dist/js/    the UI kit's *.sm.ui.min.js and index.js (the app)

Put the contents of \`dist/\` on your web server. The page talks to Boomi
through your platform's messaging library (\`MESSAGING_LIB_URL\` in \`.env\`),
so \`server/\` is not used there.

For the Boomi platform's custom UI (one script file), run
\`npm run build:boomi\` instead: it makes \`frontend/build/index.js\`.${theme && theme !== "generic" ? `\n\nThe look comes from \`frontend/themes/${theme}.css\` (\`VITE_UI_THEME\` in \`.env\`).` : ""}

## Keep it safe

\`.env\` holds the Boomi API token. Do not commit it, share it or put it on a
public server.
`;
}

/**
 * Writes the copy. root: the project folder; envFile: the company's settings
 * file; theme: its theme id; dest: the folder to put the copy in; name: the
 * company's name. Returns { dir, files }.
 */
function prepareDistribution({ root, envFile, theme, dest, name }) {
  if (!root || !fs.existsSync(path.join(root, "frontend", "package.json")) || !fs.existsSync(path.join(root, "server", "server.js"))) {
    throw new Error("The project folder has no frontend and server folders.");
  }
  if (!envFile || !fs.existsSync(envFile)) {
    throw new Error("This company's settings file is missing. Use Load from vault first.");
  }
  if (!dest || !fs.existsSync(dest)) {
    throw new Error("Choose a folder to put the copy in.");
  }
  const safeName = String(name || "company").replace(/[^A-Za-z0-9._-]+/g, "-").replace(/^-+|-+$/g, "") || "company";
  const dir = path.join(dest, `${safeName}-boomi-settings`);
  if (fs.existsSync(dir)) {
    throw new Error(`${dir} already exists. Delete it or choose another folder.`);
  }
  if (path.resolve(dir).startsWith(path.resolve(root) + path.sep)) {
    throw new Error("Choose a folder outside the project.");
  }

  const themeId = String(theme || "generic").trim().toLowerCase() || "generic";
  let themeFile = "";
  if (themeId !== "generic") {
    if (!THEME_FILE.test(`${themeId}.css`)) {
      throw new Error(`"${themeId}" is not a theme name.`);
    }
    themeFile = path.join(root, "frontend", "themes", `${themeId}.css`);
    if (!fs.existsSync(themeFile)) {
      throw new Error(`Theme "${themeId}" is not on this computer (frontend/themes/${themeId}.css). Use Load from vault first.`);
    }
  }

  const env = parseEnv(fs.readFileSync(envFile, "utf8"));
  const uiPort = Number(env.WEB_DEV_PORT) || 0;
  const apiPort = Number(env.MESSAGING_API_PORT) || 0;
  if (!uiPort || !apiPort) {
    throw new Error("The settings file has no WEB_DEV_PORT or MESSAGING_API_PORT.");
  }

  const files = [];
  fs.mkdirSync(dir);
  try {
    for (const part of PARTS) {
      copyTree(path.join(root, part), path.join(dir, part), files, dir);
      const pkgFile = path.join(dir, part, "package.json");
      const pkg = JSON.parse(fs.readFileSync(pkgFile, "utf8"));
      pkg.scripts = customerScripts(part, pkg.scripts || {});
      fs.writeFileSync(pkgFile, JSON.stringify(pkg, null, 2) + "\n");
      if (!fs.existsSync(path.join(dir, part, "scripts", "ensure-packages.mjs"))) {
        throw new Error(`${part}/scripts/ensure-packages.mjs is missing from the project.`);
      }
    }
    if (themeFile) {
      fs.mkdirSync(path.join(dir, "frontend", "themes"), { recursive: true });
      fs.copyFileSync(themeFile, path.join(dir, "frontend", "themes", `${themeId}.css`));
      files.push(`frontend/themes/${themeId}.css`);
    }
    for (const file of ROOT_FILES) {
      if (fs.existsSync(path.join(root, file))) {
        fs.copyFileSync(path.join(root, file), path.join(dir, file));
        files.push(file);
      }
    }
    fs.writeFileSync(path.join(dir, ".env"), customerEnv(fs.readFileSync(envFile, "utf8"), themeId));
    files.push(".env");
    fs.writeFileSync(path.join(dir, "START-HERE.md"), guide({ name: name || safeName, uiPort, apiPort, theme: themeId }));
    files.push("START-HERE.md");
  } catch (error) {
    fs.rmSync(dir, { recursive: true, force: true });
    throw error;
  }
  return { dir, files: files.sort() };
}

module.exports = { prepareDistribution, customerEnv, customerScripts, skipped };
