#!/usr/bin/env node
"use strict";
// The settings vault without a window:
//   node vault-cli.js status              compare this computer with the vault
//   node vault-cli.js save                upload new and changed settings files
//   node vault-cli.js load [--replace]    write the vault's files here
//   add --folder <customer-folder> (repeatable) to include customer folders;
//   load --customers-dir <dir> makes the vault's other customer folders there
const path = require("node:path");
const { createVault } = require("./lib/vault");

async function main(argv) {
  const [command, ...rest] = argv;
  const folders = rest.flatMap((value, index) => (rest[index - 1] === "--folder" ? [path.resolve(value)] : []));
  const customersDir = rest[rest.indexOf("--customers-dir") + 1] && rest.includes("--customers-dir") ? rest[rest.indexOf("--customers-dir") + 1] : "";
  const vault = createVault({ root: path.resolve(__dirname, ".."), folders });
  const actions = { status: () => vault.status(), save: () => vault.save(), load: () => vault.load({ replace: rest.includes("--replace"), customersDir: customersDir ? path.resolve(customersDir) : "" }) };
  if (!actions[command]) {
    console.log("Usage: node vault-cli.js status | save | load [--replace] [--customers-dir <dir>] [--folder <customer-folder>]");
    return command ? 1 : 0;
  }
  const result = await actions[command]();
  console.log(result.savedAt ? `Vault last saved ${result.savedAt.slice(0, 16).replace("T", " ")} UTC by ${result.savedBy}` : "Nothing in the vault yet.");
  for (const row of result.rows) {
    console.log(`  ${row.rel.padEnd(36)} ${row.state}`);
  }
  if (result.saved) {
    console.log(result.saved.length ? `Saved: ${result.saved.join(", ")}` : "Nothing new to save.");
  }
  if (result.written) {
    console.log(result.written.length ? `Loaded: ${result.written.join(", ")}` : "Nothing new to load.");
    if (result.kept.length) console.log(`Yours differ and were kept; the vault copy is next to them as .from-vault: ${result.kept.join(", ")}`);
    if (result.added.length) console.log(`Customer folders made: ${result.added.join(", ")}`);
    if (result.skipped.length) console.log(`Skipped, give --customers-dir to make them: ${result.skipped.join(", ")}`);
  }
  return 0;
}

main(process.argv.slice(2)).then(
  (code) => process.exit(code),
  (error) => {
    console.error(error.message || error);
    process.exit(1);
  }
);
