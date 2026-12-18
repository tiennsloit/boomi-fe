import { defineConfig, loadEnv } from "vite";

// The single .env lives in the project root (shared with server/), not in
// frontend/, so point Vite at it — otherwise no VITE_* variable is loaded.
const ENV_DIR = "..";

export default defineConfig(({ command, mode }) => {
  // A production build ("vite build") has no dev server, so it needs no port.
  if (command !== "serve") {
    return { envDir: ENV_DIR };
  }

  // "" loads every variable, not only VITE_* ones; WEB_DEV_PORT stays out of
  // the bundle because it is never referenced from app code.
  const env = loadEnv(mode, ENV_DIR, "");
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
