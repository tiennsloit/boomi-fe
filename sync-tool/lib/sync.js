"use strict";
// Compare, check and bundle the shared code for a customer folder.
// Everything here is read-only against both folders except exportBundle, which
// writes only inside the output folder it is given.

const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");
const { execFileSync } = require("node:child_process");
const { FORBIDDEN_PATH, THEME_PATH } = require("./config");
const { makeZip } = require("./zip");
const { APPLY_PS1, APPLY_CMD, bundleReadme } = require("./applier");

const sha256 = (buffer) => crypto.createHash("sha256").update(buffer).digest("hex");
const toLf = (text) => text.replace(/\r\n/g, "\n");
const lfBuffer = (buffer) => Buffer.from(toLf(buffer.toString("latin1")), "latin1");

function readIfFile(file) {
  try {
    return fs.statSync(file).isFile() ? fs.readFileSync(file) : null;
  } catch {
    return null;
  }
}

// Rough size of the difference: lines present on one side and not the other.
function lineDelta(sourceText, targetText) {
  const counts = new Map();
  for (const line of toLf(targetText).split("\n")) {
    counts.set(line, (counts.get(line) || 0) + 1);
  }
  let added = 0;
  for (const line of toLf(sourceText).split("\n")) {
    const left = counts.get(line) || 0;
    if (left > 0) {
      counts.set(line, left - 1);
    } else {
      added += 1;
    }
  }
  let removed = 0;
  counts.forEach((left) => {
    removed += left;
  });
  return { added, removed };
}

// status: identical | eol-only | different | missing-in-target | missing-in-source
function compare(sourceRoot, targetRoot, map) {
  return map.files.map((entry) => {
    const source = readIfFile(path.join(sourceRoot, entry.from));
    const target = targetRoot ? readIfFile(path.join(targetRoot, entry.to)) : null;
    const row = {
      from: entry.from,
      to: entry.to,
      sourceBytes: source ? source.length : 0,
      targetBytes: target ? target.length : 0,
      added: 0,
      removed: 0
    };
    if (!source) {
      return { ...row, status: "missing-in-source" };
    }
    if (!target) {
      return { ...row, status: "missing-in-target" };
    }
    if (sha256(source) === sha256(target)) {
      return { ...row, status: "identical" };
    }
    if (sha256(lfBuffer(source)) === sha256(lfBuffer(target))) {
      return { ...row, status: "eol-only" };
    }
    const delta = lineDelta(source.toString("utf8"), target.toString("utf8"));
    return { ...row, status: "different", added: delta.added, removed: delta.removed };
  });
}

// Files that need to be brought to the customer.
const needsSync = (row) => row.status === "different" || row.status === "missing-in-target";

function readSettingNames(sourceRoot, map) {
  const text = (readIfFile(path.join(sourceRoot, map.constantsFile)) || Buffer.alloc(0)).toString("utf8");
  const required = new Set();
  const optional = new Set();
  for (const match of text.matchAll(/requireEnv\(\s*["'](VITE_[A-Z0-9_]+)["']\s*\)/g)) {
    required.add(match[1]);
  }
  for (const match of text.matchAll(/readEnv\(\s*["'](VITE_[A-Z0-9_]+)["']\s*\)/g)) {
    if (!required.has(match[1])) {
      optional.add(match[1]);
    }
  }
  const all = [...required, ...optional];
  return {
    required: [...required],
    optional: [...optional],
    production: all.filter((key) => !map.devOnlyKeys.includes(key))
  };
}

// Variable names that have a value in an env file. Values are never returned.
function parseEnvNames(text) {
  const names = {};
  for (const line of toLf(text).split("\n")) {
    const match = line.match(/^\s*([A-Za-z0-9_]+)\s*=\s*(.*?)\s*$/);
    if (match && !line.trim().startsWith("#")) {
      // KEY="" counts as empty, like KEY=
      names[match[1]] = match[2].replace(/^["']+|["']+$/g, "").length > 0 ? "set" : "empty";
    }
  }
  return names;
}

function parseAllowlist(text) {
  const match = text.match(/PRODUCTION_ENV_KEYS\s*=\s*\[([\s\S]*?)\]/);
  if (!match) {
    return null;
  }
  return [...match[1].matchAll(/["'](VITE_[A-Z0-9_]+)["']/g)].map((m) => m[1]);
}

// Will the customer folder work with the new code? Reports names only.
function checkTarget(sourceRoot, targetRoot, map) {
  const names = readSettingNames(sourceRoot, map);
  const envBuffer = readIfFile(path.join(targetRoot, map.envFile));
  const env = envBuffer ? parseEnvNames(envBuffer.toString("utf8")) : {};
  const scriptBuffer = readIfFile(path.join(targetRoot, map.buildScript));
  const allowlist = scriptBuffer ? parseAllowlist(scriptBuffer.toString("utf8")) : null;

  const problems = [];
  const keys = [...names.required.map((key) => [key, true]), ...names.optional.map((key) => [key, false])].map(
    ([key, required]) => {
      const envState = envBuffer ? env[key] || "missing" : "no-env-file";
      const production = names.production.includes(key);
      const shipped = allowlist ? allowlist.includes(key) : null;
      if (required && envState !== "set") {
        problems.push(`${key} is required but is ${envState === "no-env-file" ? "not set (no env file found)" : envState} in ${map.envFile}.`);
      }
      if (production && envState === "set" && shipped === false) {
        problems.push(`${key} is set but is not in PRODUCTION_ENV_KEYS in ${map.buildScript}, so the deployed bundle will not have it.`);
      }
      return { key, required, env: envState, production, shipped };
    }
  );
  if (!envBuffer) {
    problems.unshift(`No ${map.envFile} found in the target folder.`);
  }
  return {
    envFile: map.envFile,
    envFound: Boolean(envBuffer),
    buildScriptFound: Boolean(scriptBuffer),
    allowlistFound: allowlist !== null,
    keys,
    problems
  };
}

// Words that must not appear in anything bundled for a customer.
function guardScan(sourceRoot, rows, words) {
  const hits = [];
  if (!words.length) {
    return hits;
  }
  const lowered = words.map((word) => word.toLowerCase());
  for (const row of rows) {
    const buffer = readIfFile(path.join(sourceRoot, row.from));
    if (!buffer) {
      continue;
    }
    const text = buffer.toString("utf8").toLowerCase();
    lowered.forEach((word, index) => {
      if (text.includes(word)) {
        hits.push({ file: row.from, word: words[index] });
      }
    });
  }
  return hits;
}

function gitCommit(sourceRoot) {
  try {
    return execFileSync("git", ["-C", sourceRoot, "rev-parse", "--short", "HEAD"], { encoding: "utf8", stdio: ["ignore", "pipe", "ignore"] }).trim();
  } catch {
    return "unknown";
  }
}

const stamp = (date = new Date()) => {
  const p = (n) => String(n).padStart(2, "0");
  return `${date.getFullYear()}${p(date.getMonth() + 1)}${p(date.getDate())}-${p(date.getHours())}${p(date.getMinutes())}${p(date.getSeconds())}`;
};

// Writes <outDir>/customer-sync-<stamp>/ and customer-sync-<stamp>.zip.
// all=false bundles only files that need syncing (when a target is known).
function exportBundle(sourceRoot, map, outDir, { rows = null, all = false, guardWords = [], now = new Date() } = {}) {
  const comparison = rows || compare(sourceRoot, null, map);
  const chosen = all || !rows ? comparison : comparison.filter(needsSync);
  const usable = chosen.filter((row) => row.status !== "missing-in-source");
  if (!usable.length) {
    throw new Error("Nothing to bundle: every file is already identical in the target.");
  }
  for (const row of usable) {
    const from = row.from.replace(/\\/g, "/");
    const to = row.to.replace(/\\/g, "/");
    if (FORBIDDEN_PATH.test(from) || FORBIDDEN_PATH.test(to)) {
      throw new Error(`Refusing to bundle ${row.from}: it must never be synced.`);
    }
    if (THEME_PATH.test(to)) {
      throw new Error(`Refusing to bundle ${row.to}: it is part of the customer's own theme or settings.`);
    }
  }
  const hits = guardScan(sourceRoot, usable, guardWords);
  if (hits.length) {
    throw new Error(
      "Refusing to bundle: guarded words found in " +
        hits.map((hit) => `${hit.file} ("${hit.word}")`).join(", ") +
        ". Remove them or edit guard.local.json."
    );
  }

  const names = readSettingNames(sourceRoot, map);
  const files = usable.map((row) => {
    const data = lfBuffer(fs.readFileSync(path.join(sourceRoot, row.from)));
    return { from: row.from, target: row.to.replace(/\\/g, "/"), sha256: sha256(data), bytes: data.length, data };
  });
  const manifest = {
    tool: "sync-tool",
    createdAt: now.toISOString(),
    sourceCommit: gitCommit(sourceRoot),
    envFile: map.envFile,
    buildScript: map.buildScript,
    requiredKeys: names.required,
    optionalKeys: names.optional,
    productionKeys: names.production,
    files: files.map(({ data, ...rest }) => rest)
  };

  const name = `customer-sync-${stamp(now)}`;
  const bundleDir = path.join(outDir, name);
  fs.mkdirSync(bundleDir, { recursive: true });
  const entries = [];
  const add = (relative, data) => {
    const dest = path.join(bundleDir, relative);
    fs.mkdirSync(path.dirname(dest), { recursive: true });
    fs.writeFileSync(dest, data);
    entries.push({ name: relative.replace(/\\/g, "/"), data });
  };
  files.forEach((file) => add(path.join("files", file.target), file.data));
  add("manifest.json", Buffer.from(JSON.stringify(manifest, null, 2) + "\n"));
  add("apply.ps1", Buffer.from(APPLY_PS1.replace(/\r?\n/g, "\r\n")));
  add("apply.cmd", Buffer.from(APPLY_CMD));
  add("README.txt", Buffer.from(bundleReadme(manifest)));

  const zipPath = path.join(outDir, `${name}.zip`);
  fs.writeFileSync(zipPath, makeZip(entries));
  return { bundleDir, zipPath, manifest };
}

module.exports = {
  sha256,
  toLf,
  compare,
  needsSync,
  readSettingNames,
  parseEnvNames,
  parseAllowlist,
  checkTarget,
  guardScan,
  gitCommit,
  exportBundle
};
