#!/usr/bin/env node
"use strict";
// Command-line version of the sync tool (no Electron needed).
//
//   node cli.js list
//   node cli.js compare <customer-folder>
//   node cli.js check   <customer-folder>
//   node cli.js export  [<customer-folder>] [--out <dir>] [--all]
//
// Add --frontend-only to compare or export to leave out the dev-only messaging
// API files: a production build (npm run build) needs the frontend alone.
//
//   node cli.js template info
//   node cli.js template publish <customer-folder> [--yes]
//
// The customer template lives in a private S3 bucket (see lib/config.js);
// --bucket, --region and --profile pick another. Uses your normal AWS sign-in.
//
// export with a customer folder bundles only what differs; without one, or with
// --all, it bundles every file in the map.

const path = require("node:path");
const { loadMap, loadGuardWords, frontendOnly } = require("./lib/config");
const sync = require("./lib/sync");

const toolDir = __dirname;
const sourceRoot = path.resolve(toolDir, "..");

function parseArgs(argv) {
  const positional = [];
  const flags = {};
  for (let i = 0; i < argv.length; i += 1) {
    if (["--out", "--bucket", "--region", "--profile"].includes(argv[i])) {
      flags[argv[i].slice(2)] = argv[(i += 1)];
    } else if (argv[i].startsWith("--")) {
      flags[argv[i].slice(2)] = true;
    } else {
      positional.push(argv[i]);
    }
  }
  return { command: positional[0], target: positional[1], extra: positional[2], flags };
}

const LABEL = {
  identical: "same",
  "eol-only": "same (line endings differ)",
  different: "DIFFERENT",
  "missing-in-target": "MISSING in customer folder",
  "missing-in-source": "MISSING in source (check the map)"
};

function printRows(rows) {
  for (const row of rows) {
    const delta = row.status === "different" ? `  (+${row.added} / -${row.removed} lines)` : "";
    console.log(`  ${LABEL[row.status].padEnd(30)} ${row.to}${delta}`);
  }
  const todo = rows.filter(sync.needsSync);
  console.log(`\n${todo.length} of ${rows.length} file(s) need to be brought to the customer folder.`);
}

function printCheck(check) {
  console.log("\nSettings in the customer folder (names only):");
  if (!check.envFound) {
    console.log(`  no ${check.envFile} found`);
  }
  for (const key of check.keys) {
    const shipped = key.production ? (key.shipped === null ? "" : key.shipped ? ", shipped" : ", NOT in production allowlist") : ", dev only";
    console.log(`  ${key.env.padEnd(8)} ${key.key}${key.required ? " (required)" : ""}${shipped}`);
  }
  if (check.problems.length) {
    console.log("\nProblems:");
    check.problems.forEach((problem) => console.log(`  - ${problem}`));
  } else {
    console.log("\nNo problems found.");
  }
}

async function templateCommand(action, folder, flags, map) {
  const s3 = require("./lib/s3");
  const template = require("./lib/template");
  const store = { bucket: flags.bucket, region: flags.region, profile: flags.profile };
  if (action === "info") {
    const info = await s3.templateInfo(store);
    console.log(info.exists ? `${info.location}\n  uploaded ${info.lastModified}, ${info.files || "?"} files, ${info.bytes} bytes, from commit ${info.sourceCommit || "?"}` : `No template yet at ${info.location}`);
    return;
  }
  if (action === "publish" && folder) {
    const built = template.buildTemplate(path.resolve(folder), map, { sourceCommit: sync.gitCommit(sourceRoot) });
    built.files.forEach((file) => console.log(`  ${file.name}  (${file.bytes} bytes)`));
    console.log(`\n${built.files.length} files, ${built.zip.length} bytes zipped. Left out: .env*, node_modules, build output, backups and the map's templateExclude list.`);
    if (!flags.yes) {
      console.log("Nothing uploaded. Run again with --yes to replace the template in S3 (the old one is kept as a previous version).");
      return;
    }
    const result = await s3.uploadTemplate(store, built.zip, built.info);
    console.log(`Uploaded to ${result.location}${result.versionId ? ` (version ${result.versionId})` : ""}`);
    return;
  }
  console.error("Usage: node cli.js template info | template publish <customer-folder> [--yes]");
  process.exit(1);
}

async function main() {
  const { command, target, extra, flags } = parseArgs(process.argv.slice(2));
  const loaded = loadMap(toolDir);
  const { source, problems } = loaded;
  const map = flags["frontend-only"] ? frontendOnly(loaded.map) : loaded.map;
  if (problems.length) {
    console.error(`The sync map (${source}) is not usable:\n  - ${problems.join("\n  - ")}`);
    process.exit(1);
  }
  if (command === "template") {
    await templateCommand(target, extra, flags, loaded.map);
    return;
  }
  const targetRoot = target ? path.resolve(target) : null;

  if (command === "list") {
    console.log(`Map: ${map.name} (${source})\nSource: ${sourceRoot}\n`);
    map.files.forEach((file) => console.log(`  ${file.from}  ->  ${file.to}${file.devOnly ? "   (dev only)" : ""}`));
    return;
  }
  if ((command === "compare" || command === "check") && !targetRoot) {
    console.error(`Usage: node cli.js ${command} <customer-folder>`);
    process.exit(1);
  }
  if (command === "compare") {
    printRows(sync.compare(sourceRoot, targetRoot, map));
    return;
  }
  if (command === "check") {
    const check = sync.checkTarget(sourceRoot, targetRoot, map);
    printCheck(check);
    process.exit(check.problems.length ? 2 : 0);
  }
  if (command === "export") {
    const rows = targetRoot ? sync.compare(sourceRoot, targetRoot, map) : null;
    const outDir = path.resolve(flags.out || path.join(toolDir, "out"));
    const result = sync.exportBundle(sourceRoot, map, outDir, { rows, all: Boolean(flags.all), guardWords: loadGuardWords(toolDir) });
    console.log(`Bundle folder: ${result.bundleDir}\nBundle zip:    ${result.zipPath}\n`);
    result.manifest.files.forEach((file) => console.log(`  ${file.target}  (${file.bytes} bytes)`));
    console.log("\nOn the customer's Windows machine: unzip it, then run apply.cmd");
    return;
  }
  console.error("Commands: list | compare <folder> | check <folder> | export [<folder>] [--out <dir>] [--all] [--frontend-only] | template info | template publish <folder> [--yes]");
  process.exit(1);
}

main().catch((error) => {
  console.error(error.message);
  process.exit(1);
});
