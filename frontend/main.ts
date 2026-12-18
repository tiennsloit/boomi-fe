// Dev entry point. The Boomi platform supplies the markup and the messaging
// library itself; locally we inject index.jsx and stub MessagingLibDev, then
// hand over to the real UI code in index.ts.

import "./styles.css";
import "./messaging-lib-dev.js";
import markup from "./index.jsx?raw";

// The look chosen for this customer in the Boomi Launcher (VITE_UI_THEME in its
// settings file). Unset or "generic" keeps styles.css alone. Themes are
// themes/<id>.css: git-ignored, brought by the launcher's settings vault, so
// there may be none. Added synchronously, before the markup, so there is no
// flash and index.ts (the next module script) never waits. Dev only: the Boomi
// platform loads neither file.
const themeFiles = import.meta.glob("./themes/*.css", { query: "?inline", import: "default", eager: true }) as Record<string, string>;
const THEMES: Record<string, string> = Object.fromEntries(
  Object.entries(themeFiles).map(([file, css]) => [file.replace(/^.*\//, "").replace(/\.css$/, ""), css])
);
const theme = String(import.meta.env.VITE_UI_THEME || "generic").trim().toLowerCase();
if (THEMES[theme]) {
  const style = document.createElement("style");
  style.dataset.theme = theme;
  // A theme is the customer's index.css, as it is. It sets margin: 0 for the
  // device's full-width screen; in a desktop browser keep the page centred.
  style.textContent = THEMES[theme] + "\n.r-view.custom-ui-background { margin: 0 auto; }\n";
  document.head.append(style);
}
if (theme !== "generic" && !THEMES[theme]) {
  console.warn(`Theme "${theme}" is not on this computer (frontend/themes/${theme}.css); using the generic look. Load it from the vault in the Boomi Launcher.`);
}
document.documentElement.dataset.theme = THEMES[theme] ? theme : "generic";

const mount = document.getElementById("app");
if (!mount) {
  throw new Error("#app container missing from index.html");
}

mount.innerHTML = markup;

// index.html loads index.ts as the next module script, so it evaluates against
// the markup injected above.
