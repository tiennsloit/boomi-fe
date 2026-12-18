// The deployable site (npm run build), laid out as this project always has:
//
//   dist/index.html              the page: index.jsx's markup with the links below
//   dist/css/<kit>.min.css       the device UI kit's stylesheet (from vendor/)
//   dist/css/index.css           this app's styles (styles.css + the chosen theme)
//   dist/js/<kit>.min.js         the device UI kit's script (from vendor/)
//   dist/js/index.js             index.ts and its imports, bundled
//
// In production the page talks to Boomi through the platform's messaging
// library (MESSAGING_LIB_URL in the env file), never the local server/.
// The UI kit files are the customer's: they live in the git-ignored vendor/
// folder (the launcher's settings vault brings them), never in the repository.

import fs from "node:fs";
import { join } from "node:path";
import { bundleUi, envFile, here, readEnv } from "./ui-bundle.mjs";

const outDir = join(here, "dist");
const vendorDir = join(here, "vendor");
const env = readEnv();

fs.rmSync(outDir, { recursive: true, force: true });
fs.mkdirSync(join(outDir, "css"), { recursive: true });
fs.mkdirSync(join(outDir, "js"), { recursive: true });

// UI kit: every .css goes to css/, every .js to js/.
let kit = [];
try {
  kit = fs.readdirSync(vendorDir).filter((name) => /^[A-Za-z0-9][A-Za-z0-9._-]*\.(css|js)$/.test(name)).sort();
} catch {
  // no vendor folder
}
const kitCss = kit.filter((name) => name.endsWith(".css"));
const kitJs = kit.filter((name) => name.endsWith(".js"));
for (const name of kitCss) fs.copyFileSync(join(vendorDir, name), join(outDir, "css", name));
for (const name of kitJs) fs.copyFileSync(join(vendorDir, name), join(outDir, "js", name));
if (!kitCss.length || !kitJs.length) {
  console.warn("Warning: no UI kit in frontend/vendor/ (its *.mdpi.min.css and *.sm.ui.min.js). Load it from the vault in the Boomi Launcher.");
}

// App styles, then the customer's theme on top.
const theme = String(env.VITE_UI_THEME || "generic").trim().toLowerCase();
let css = fs.readFileSync(join(here, "styles.css"), "utf8");
if (theme !== "generic") {
  const themeFile = join(here, "themes", `${theme}.css`);
  if (fs.existsSync(themeFile)) {
    css += `\n\n/* Theme: ${theme} */\n` + fs.readFileSync(themeFile, "utf8");
  } else {
    console.warn(`Warning: theme "${theme}" is not on this computer (frontend/themes/${theme}.css); using the generic look.`);
  }
}
fs.writeFileSync(join(outDir, "css", "index.css"), css);

const count = await bundleUi(join(outDir, "js", "index.js"));

const libUrl = String(env.MESSAGING_LIB_URL || "").trim();
if (!libUrl) {
  console.warn(`Warning: MESSAGING_LIB_URL is not set in ${envFile}; the page will expect the host to provide window.MessagingLib.`);
}
const attr = (value) => value.replace(/&/g, "&amp;").replace(/"/g, "&quot;");
const markup = fs.readFileSync(join(here, "index.jsx"), "utf8").trim();
const html = [
  "<!DOCTYPE html>",
  ...kitCss.map((name) => `<link rel="stylesheet" href="./css/${name}">`),
  `<link rel="stylesheet" href="./css/index.css">${markup}`,
  "",
  ...(libUrl ? [`<script src="${attr(libUrl)}"></script>`] : []),
  ...kitJs.map((name) => `<script src="./js/${name}"></script>`),
  `<script src="./js/index.js"></script>`,
  ""
].join("\n");
fs.writeFileSync(join(outDir, "index.html"), html);

console.log(`dist/ built from ${envFile}: index.html, css/ (${[...kitCss, "index.css"].join(", ")}), js/ (${[...kitJs, "index.js"].join(", ")}); ${count} VITE_* value(s); theme ${theme}`);
