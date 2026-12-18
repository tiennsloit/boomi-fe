"use strict";
// Looks for the generic UI. "generic" is styles.css alone and always exists.
// Others are frontend/themes/<id>.css: git-ignored, kept in the private settings
// vault (S3), so a customer's own look never goes to GitHub. A theme file names
// itself in a comment: /* Theme: Some name */.

const fs = require("node:fs");
const path = require("node:path");

const THEME_KEY = "VITE_UI_THEME";
const THEME_DIR = ["frontend", "themes"];
const THEME_FILE = /^[a-z0-9][a-z0-9-]*\.css$/;
const GENERIC = { id: "generic", label: "Generic (blue)" };

function listThemes(root) {
  const dir = path.join(root || "", ...THEME_DIR);
  let names = [];
  try {
    names = fs.readdirSync(dir).filter((name) => THEME_FILE.test(name) && name !== "generic.css");
  } catch {
    // no themes on this computer
  }
  const themes = names.sort().map((name) => {
    const id = name.slice(0, -4);
    let label = "";
    try {
      label = (/\/\*\s*Theme:\s*([^*\n]+?)\s*\*\//.exec(fs.readFileSync(path.join(dir, name), "utf8").slice(0, 2000)) || [])[1] || "";
    } catch {
      // unreadable: fall back to the id
    }
    return { id, label: label || id.charAt(0).toUpperCase() + id.slice(1) };
  });
  return [GENERIC, ...themes];
}

module.exports = { THEME_KEY, THEME_DIR, THEME_FILE, listThemes };
