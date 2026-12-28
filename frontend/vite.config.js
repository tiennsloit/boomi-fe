import { defineConfig, loadEnv } from "vite";
import { fileURLToPath } from "node:url";
import { dirname } from "node:path";
import { missingSecrets } from "./load-secrets.mjs";

// The single .env lives in the project root (shared with server/), not in
// frontend/, so point Vite at it — otherwise no VITE_* variable is loaded.
const ENV_DIR = "..";

export default defineConfig(({ command, mode }) => {
  // "" loads every variable, not only VITE_* ones; WEB_DEV_PORT stays out of
  // the bundle because it is never referenced from app code.
  const env = loadEnv(mode, ENV_DIR, "");

  // Master credentials the env file does not set come from .env.secrets, if
  // there is one (see load-secrets.mjs). Vite reads them from process.env.
  Object.assign(process.env, missingSecrets(dirname(fileURLToPath(import.meta.url)), env).values);

  // A production build ("vite build") has no dev server, so it needs no port.
  if (command !== "serve") {
    return { envDir: ENV_DIR };
  }

  const port = Number((env.WEB_DEV_PORT || "").trim());

  if (!port) {
    throw new Error("Missing WEB_DEV_PORT in .env (see .env.example), e.g. WEB_DEV_PORT=5180.");
  }

  return {
    envDir: ENV_DIR,
    server: {
      port,
      // Fail on a taken port instead of quietly moving to another one.
      strictPort: true
    }
  };
});
