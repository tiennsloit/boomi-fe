// Runs before "npm run start" / "npm run build": installs the packages the
// first time (a fresh copy has no node_modules), so start works on its own on
// any computer, Windows included. Uses the npm that is running this script.
import { existsSync } from "node:fs";
import { spawnSync } from "node:child_process";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const dir = join(dirname(fileURLToPath(import.meta.url)), "..");

if (!existsSync(join(dir, "node_modules"))) {
  console.log("First start: installing packages (one time, a minute or two)...");
  const command = existsSync(join(dir, "package-lock.json")) ? "ci" : "install";
  const npmCli = process.env.npm_execpath;
  const args = [command, "--no-audit", "--no-fund"];
  const result = npmCli && npmCli.endsWith(".js")
    ? spawnSync(process.execPath, [npmCli, ...args], { cwd: dir, stdio: "inherit" })
    : spawnSync("npm", args, { cwd: dir, stdio: "inherit", shell: process.platform === "win32" });
  if (result.status !== 0) {
    console.error(`\nInstalling packages failed. Run "npm install" in ${dir} and try again.`);
    process.exit(result.status || 1);
  }
}
