// Dev launcher: starts the custom-messaging-api shim (MESSAGING_API_PORT)
// in ONE process, with clear errors and
// graceful shutdown — so `npm run dev` no longer relies on fragile `&` shell
// backgrounding that leaves orphan servers squatting the ports (EADDRINUSE).
import { spawn } from "node:child_process";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";
import { requireEnv } from "./constants.js";

const { MESSAGING_API_PORT } = requireEnv("MESSAGING_API_PORT");

const here = dirname(fileURLToPath(import.meta.url));

// Behind a TLS-inspecting corporate proxy, Boomi's certificate is re-signed by a
// corporate root CA that lives in the OS certificate store, not in Node's own
// bundle; without this every call to api.boomi.com fails with "fetch failed".
const nodeArgs = process.allowedNodeEnvironmentFlags.has("--use-system-ca") ? ["--use-system-ca"] : [];

const children = [];
let shuttingDown = false;

function start(name, script) {
  const child = spawn(process.execPath, [...nodeArgs, join(here, script)], {
    stdio: ["ignore", "pipe", "pipe"]
  });

  child.stdout.on("data", (chunk) => process.stdout.write(chunk));
  child.stderr.on("data", (chunk) => process.stderr.write(chunk));

  child.on("exit", (code, signal) => {
    if (shuttingDown) return;
    if (code !== 0) {
      console.error(
        `\n[dev] ${name} exited with code ${code}. ` +
          `If it says EADDRINUSE, another copy of the server is still running — ` +
          `kill it with: npx kill-port ${MESSAGING_API_PORT}\n`
      );
      shutdown(code ?? 1);
    }
  });

  children.push(child);
}

function shutdown(exitCode = 0) {
  if (shuttingDown) return;
  shuttingDown = true;
  for (const child of children) {
    if (!child.killed) child.kill("SIGINT");
  }
  setTimeout(() => process.exit(exitCode), 300).unref();
}

process.on("SIGINT", () => shutdown(0));
process.on("SIGTERM", () => shutdown(0));

// Boomi mock disabled: the frontend now calls the real api.boomi.com directly.
start("messaging-api", "server.js");

console.log(`[dev] starting server.js (${MESSAGING_API_PORT}) — Ctrl+C stops it`);
