"use strict";
// Renders build/icon.svg to build/icon.png (transparent corners) using Electron
// itself, then builds build/icon.icns on macOS. Run when the icon changes:
//   npx electron scripts/make-icon.js

const { app, BrowserWindow } = require("electron");
const { execFileSync } = require("node:child_process");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");

const buildDir = path.join(__dirname, "..", "build");

app.whenReady().then(async () => {
  const svg = fs.readFileSync(path.join(buildDir, "icon.svg"), "utf8");
  const html = `<html><body style="margin:0;background:transparent"><img src="data:image/svg+xml;base64,${Buffer.from(svg).toString("base64")}" width="1024" height="1024"></body></html>`;
  const win = new BrowserWindow({ show: false, transparent: true, frame: false, width: 1024, height: 1024, useContentSize: true, webPreferences: { offscreen: true } });
  await win.loadURL("data:text/html;base64," + Buffer.from(html).toString("base64"));
  await new Promise((resolve) => setTimeout(resolve, 600));
  const image = (await win.webContents.capturePage()).resize({ width: 1024, height: 1024 });
  fs.writeFileSync(path.join(buildDir, "icon.png"), image.toPNG());

  if (process.platform === "darwin") {
    const set = fs.mkdtempSync(path.join(os.tmpdir(), "icon-")) + "/icon.iconset";
    fs.mkdirSync(set);
    const sizes = [16, 32, 128, 256, 512];
    for (const size of sizes) {
      for (const scale of [1, 2]) {
        const px = size * scale;
        const name = scale === 1 ? `icon_${size}x${size}.png` : `icon_${size}x${size}@2x.png`;
        execFileSync("sips", ["-z", String(px), String(px), path.join(buildDir, "icon.png"), "--out", path.join(set, name)], { stdio: "ignore" });
      }
    }
    execFileSync("iconutil", ["-c", "icns", set, "-o", path.join(buildDir, "icon.icns")]);
  }
  app.quit();
});
