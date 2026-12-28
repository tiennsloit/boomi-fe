// The deployable site (npm run build), laid out as this project always has:
//
//   dist/index.html              the page: index.jsx's markup with the links below
//   dist/css/<kit>.min.css       the device UI kit's stylesheet (from vendor/)
//   dist/css/index.css           a customer theme (frontend/themes/<id>.css) copied
//                                as it is, or styles.css for the generic look
//   dist/js/<kit>.min.js         the device UI kit's script (from vendor/)
//   dist/js/index.js             index.ts and its imports, bundled
//
// In production the page talks to Boomi through the platform's messaging
// library (MESSAGING_LIB_URL in the env file), never the local server/.
// The UI kit files are the customer's: they live in the git-ignored vendor/
// folder (the launcher's settings vault brings them), never in the repository.

import fs from "node:fs";
import { createHash } from "node:crypto";
import { join } from "node:path";
import { stop as stopEsbuild } from "esbuild";
import { bundleUi, envFile, here, readEnv } from "./ui-bundle.mjs";

// Everything is built in dist.new/ and only replaces dist/ once it is all
// there: a failed build (index.js not bundled) leaves the previous dist/ as it
// was, never a dist/ with the styles but no app.
const finalDir = join(here, "dist");
const outDir = join(here, "dist.new");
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

// index.css. A customer's theme is that customer's own index.css: copied exactly
// as it is (its WARNING header, tokens and image URLs), never mixed with
// styles.css, which only stands in for the device look when running locally.
// The generic look has no customer file, so it ships styles.css.
const theme = String(env.VITE_UI_THEME || "generic").trim().toLowerCase();
const themeFile = join(here, "themes", `${theme}.css`);
let cssFile = join(here, "styles.css");
if (theme !== "generic") {
  if (fs.existsSync(themeFile)) {
    cssFile = themeFile;
  } else {
    console.warn(`Warning: theme "${theme}" is not on this computer (frontend/themes/${theme}.css); using the generic look.`);
  }
}
const css = fs.readFileSync(cssFile);
fs.writeFileSync(join(outDir, "css", "index.css"), css);
// The CSS is served from a CDN: a new ?v= makes browsers fetch the changed file.
const cssVersion = createHash("sha256").update(css).digest("hex").slice(0, 8);

let count = 0;
try {
  count = await bundleUi(join(outDir, "js", "index.js"));
  if (!fs.existsSync(join(outDir, "js", "index.js"))) {
    throw new Error("the bundler finished but wrote no js/index.js");
  }
} catch (error) {
  fs.rmSync(outDir, { recursive: true, force: true });
  const message = String((error && error.message) || error).trim();
  // When esbuild itself could not run, its own error is printed above and
  // the message here only says its service stopped.
  const detail = /service (was stopped|is no longer running)/i.test(message)
    ? `esbuild stopped before it could bundle (${message}); its own error is printed above.`
    : message;
  console.error(
    [
      "",
      "BUILD FAILED: js/index.js (the app) could not be bundled, so dist/ was left as it was.",
      "",
      detail,
      "",
      "If this says esbuild could not start (EPERM, EACCES, ENOENT, \"blocked\"), security software",
      "may have stopped it: delete frontend/node_modules and run npm run build again.",
      ""
    ].join("\n")
  );
  // Stop the bundler's worker before leaving, or it fails noisily mid-write.
  await stopEsbuild();
  process.exit(1);
}

const libUrl = String(env.MESSAGING_LIB_URL || "").trim();
if (!libUrl) {
  console.warn(`Warning: MESSAGING_LIB_URL is not set in ${envFile}; the page will expect the host to provide window.MessagingLib.`);
}
const attr = (value) => value.replace(/&/g, "&amp;").replace(/"/g, "&quot;");
const markup = fs.readFileSync(join(here, "index.jsx"), "utf8").trim();
const html = [
  "<!DOCTYPE html>",
  ...kitCss.map((name) => `<link rel="stylesheet" href="./css/${name}">`),
  `<link rel="stylesheet" href="./css/index.css?v=${cssVersion}">${markup}`,
  "",
  ...(libUrl ? [`<script src="${attr(libUrl)}"></script>`] : []),
  ...kitJs.map((name) => `<script src="./js/${name}"></script>`),
  `<script src="./js/index.js"></script>`,
  ""
].join("\n");
fs.writeFileSync(join(outDir, "index.html"), html);

fs.rmSync(finalDir, { recursive: true, force: true });
try {
  fs.renameSync(outDir, finalDir);
} catch {
  // rename can fail on Windows from security software locking the new dir
  fs.cpSync(outDir, finalDir, { recursive: true });
  fs.rmSync(outDir, { recursive: true, force: true });
}

console.log(`dist/ built from ${envFile}: index.html, css/ (${[...kitCss, "index.css"].join(", ")}), js/ (${[...kitJs, "index.js"].join(", ")}); ${count} VITE_* value(s); theme ${cssFile === themeFile ? theme : "generic"}`);
