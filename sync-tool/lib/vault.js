"use strict";
// Settings vault: the git-ignored settings files (and generic-UI themes) of this project, kept encrypted
// in S3 so another computer (or another user) can load them. Same storage and
// sealing as the "env-vault" tool in our other projects, so one vault serves all:
//   bucket  env-vault-<AWS account id>, ap-southeast-1, private and versioned
//   key     SecureString /env-vault/key in Parameter Store (AES-256-GCM)
//   object  vault/boomi-settings.json (settings files), plus one sealed zip per
//           added customer folder: vault/boomi-settings/folders/<name>.sealed
//           (its code, without .env files, packages or build output), so
//           another computer gets every customer without adding them again.
// Needs the AWS CLI signed in (`aws configure`) to the account that holds the
// vault. File contents never leave this process unencrypted, and callers get
// names and states only, never values.

const { spawn } = require("node:child_process");
const crypto = require("node:crypto");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const { makeZip } = require("./zip");
const { readZip } = require("./unzip");

const REGION = "ap-southeast-1";
const BUCKET_PREFIX = "env-vault-";
const KEY_PARAM = "/env-vault/key";
const PROJECT = "boomi-settings";
const SEALED = "enc:v1:";
const MAX_FILE = 5 * 1024 * 1024;
const MAX_FOLDER = 100 * 1024 * 1024;
// Left out of a saved customer folder: settings (saved on their own), packages,
// build output, backups and editor/OS clutter.
const FOLDER_SKIP = /(^|\/)(\.env[^/]*|node_modules|\.git|\.sync-backup|dist|dist-ssr|\.preview-dist|\.vscode|\.idea|\.DS_Store|Thumbs\.db)(\/|$)|\.log$/i;
const TOOL_FILES = ["sync-tool/guard.local.json", "sync-tool/sync-map.json"];

const sha = (buffer) => crypto.createHash("sha256").update(buffer).digest("hex");
const who = () => `${os.userInfo().username}@${os.hostname().replace(/\.local$/, "")}`;

// A root settings file: .env or .env.<company>, but not the template, Vite's
// .env.local, or the copies a load leaves behind.
function isEnvName(name) {
  return /^\.env(\.[A-Za-z0-9_-]+)?$/.test(name) && !/^\.env\.(example|local|from-vault|bak-\d+)$/.test(name);
}

// What a name in the vault may be. Anything else is never written.
function customerOf(rel) {
  const match = /^customers\/([^/\\]+)\/\.env$/.exec(rel);
  return match && match[1] !== "." && match[1] !== ".." ? match[1] : null;
}

// A theme for the generic UI (git-ignored, see lib/themes.js).
const isThemeName = (rel) => /^frontend\/themes\/[a-z0-9][a-z0-9-]*\.css$/.test(rel);

// The device UI kit the production page loads (git-ignored, see frontend/build-dist.mjs).
const isVendorName = (rel) => /^frontend\/vendor\/[A-Za-z0-9][A-Za-z0-9._-]*\.(css|js)$/.test(rel);

const isVaultName = (rel) =>
  isEnvName(rel) || TOOL_FILES.includes(rel) || isThemeName(rel) || isVendorName(rel) || customerOf(rel) !== null;

// Where a vault file lives on this computer; null for a customer folder that has
// not been added here.
function localPath(rel, root, folders) {
  const customer = customerOf(rel);
  if (customer === null) {
    return path.join(root, rel);
  }
  const folder = folders.find((item) => path.basename(item) === customer);
  return folder ? path.join(folder, ".env") : null;
}

function localNames(root, folders) {
  let names = [];
  try {
    names = fs.readdirSync(root).filter(isEnvName);
  } catch {
    // no project folder
  }
  names.push(...TOOL_FILES);
  try {
    names.push(...fs.readdirSync(path.join(root, "frontend", "themes")).map((name) => `frontend/themes/${name}`).filter(isThemeName));
  } catch {
    // no themes here
  }
  try {
    names.push(...fs.readdirSync(path.join(root, "frontend", "vendor")).map((name) => `frontend/vendor/${name}`).filter(isVendorName));
  } catch {
    // no UI kit here
  }
  names.push(...folders.map((folder) => `customers/${path.basename(folder)}/.env`));
  return [...new Set(names)].filter((rel) => readFile(localPath(rel, root, folders)) !== null).sort();
}

const folderRel = (name) => `customers/${name}/`;
const isFolderName = (name) => /^[^/\\]+$/.test(name) && name !== "." && name !== "..";

// A customer folder's code: [{ name, data }] sorted, and a hash of names and contents.
function folderFiles(folder) {
  const files = [];
  const walk = (dir) => {
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      const full = path.join(dir, entry.name);
      const rel = path.relative(folder, full).split(path.sep).join("/");
      if (FOLDER_SKIP.test(rel)) {
        continue;
      }
      if (entry.isDirectory()) {
        walk(full);
      } else if (entry.isFile()) {
        files.push({ name: rel, data: fs.readFileSync(full) });
      }
    }
  };
  walk(folder);
  files.sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
  const hash = crypto.createHash("sha256");
  for (const file of files) {
    hash.update(`${file.name}\0${sha(file.data)}\n`);
  }
  return { files, sha256: hash.digest("hex"), size: files.reduce((sum, file) => sum + file.data.length, 0) };
}

function readFile(file) {
  try {
    return file && fs.statSync(file).isFile() ? fs.readFileSync(file) : null;
  } catch {
    return null;
  }
}

function seal(key, buffer) {
  const iv = crypto.randomBytes(12);
  const cipher = crypto.createCipheriv("aes-256-gcm", key, iv);
  const data = Buffer.concat([cipher.update(buffer), cipher.final()]);
  return SEALED + Buffer.concat([iv, cipher.getAuthTag(), data]).toString("base64");
}

function unseal(key, text) {
  if (!String(text).startsWith(SEALED)) {
    throw new Error("The vault copy is not in the expected format.");
  }
  const raw = Buffer.from(String(text).slice(SEALED.length), "base64");
  const decipher = crypto.createDecipheriv("aes-256-gcm", key, raw.subarray(0, 12));
  decipher.setAuthTag(raw.subarray(12, 28));
  return Buffer.concat([decipher.update(raw.subarray(28)), decipher.final()]);
}

// Runs the AWS CLI. -> { code, out, err }
function awsCli(args) {
  return new Promise((resolve) => {
    const extra = process.platform === "win32" ? [] : ["/opt/homebrew/bin", "/usr/local/bin", path.join(os.homedir(), ".local/bin")];
    const PATH = [process.env.PATH, ...extra].filter(Boolean).join(path.delimiter);
    let out = "";
    let err = "";
    const child = spawn("aws", [...args, "--region", REGION], { env: { ...process.env, PATH, AWS_PAGER: "" }, windowsHide: true });
    child.stdout.on("data", (chunk) => (out += chunk));
    child.stderr.on("data", (chunk) => (err += chunk));
    child.on("error", (error) => resolve({ code: -1, out, err: error.code === "ENOENT" ? "aws-cli-missing" : error.message }));
    child.on("close", (code) => resolve({ code, out, err }));
  });
}

function explain(raw, what) {
  const text = String(raw || "").trim();
  if (text === "aws-cli-missing") {
    return "The AWS CLI is not installed. Install it (Mac: brew install awscli; Windows: the AWS CLI installer), then run `aws configure`.";
  }
  if (/Unable to locate credentials|NoCredentialProviders/i.test(text)) {
    return "This computer is not signed in to AWS. Run `aws configure` with an access key of the AWS account that holds the vault.";
  }
  if (/InvalidAccessKeyId|InvalidClientTokenId|UnrecognizedClient|SignatureDoesNotMatch|InvalidSignature/.test(text)) {
    return "AWS rejected the access key on this computer. Run `aws configure` again with an active key.";
  }
  if (/ExpiredToken|sso.*expired/i.test(text)) {
    return "The AWS session has expired: sign in again.";
  }
  if (/AccessDenied|not authorized|Forbidden|403/i.test(text)) {
    return `This AWS user may not use the vault (needs s3 on ${BUCKET_PREFIX}* and ssm:GetParameter on ${KEY_PARAM}).`;
  }
  return `${what}: ${(text.split("\n").filter(Boolean).pop() || "aws failed").slice(0, 300)}`;
}

// project: the vault object's name; only a self-test uses another one.
function createVault({ root, folders: startFolders = [], aws = awsCli, project = PROJECT }) {
  let folders = [...startFolders];
  let bucketName = null;
  let dataKeyCache = null;

  async function withTemp(text, work) {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), "vault-"));
    const file = path.join(dir, "x.json");
    try {
      if (text !== null) {
        fs.writeFileSync(file, text, { mode: 0o600 });
      }
      return await work(file);
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  }

  async function bucket() {
    if (bucketName) {
      return bucketName;
    }
    const identity = await aws(["sts", "get-caller-identity", "--query", "Account", "--output", "text"]);
    if (identity.code !== 0) {
      throw new Error(explain(identity.err, "Could not read the AWS account"));
    }
    const name = BUCKET_PREFIX + identity.out.trim();
    const head = await aws(["s3api", "head-bucket", "--bucket", name]);
    if (head.code !== 0) {
      if (/404|Not Found|NoSuchBucket/.test(head.err)) {
        throw new Error(`There is no vault in this AWS account (bucket ${name}). Sign in to the account that holds it, or create it once with the env-vault tool.`);
      }
      throw new Error(explain(head.err, "Could not open the vault"));
    }
    bucketName = name;
    return name;
  }

  async function dataKey() {
    if (dataKeyCache) {
      return dataKeyCache;
    }
    const result = await aws(["ssm", "get-parameter", "--name", KEY_PARAM, "--with-decryption", "--query", "Parameter.Value", "--output", "text"]);
    if (result.code !== 0) {
      throw new Error(explain(result.err, "Could not read the vault key"));
    }
    const key = Buffer.from(result.out.trim(), "base64");
    if (key.length !== 32) {
      throw new Error(`${KEY_PARAM} is not a 32-byte key.`);
    }
    dataKeyCache = key;
    return key;
  }

  const objectKey = `vault/${project}.json`;

  async function getDoc() {
    const name = await bucket();
    return withTemp(null, async (file) => {
      const result = await aws(["s3api", "get-object", "--bucket", name, "--key", objectKey, file]);
      if (result.code !== 0) {
        if (/NoSuchKey|Not Found|404/.test(result.err)) {
          return null;
        }
        throw new Error(explain(result.err, "Could not read the vault"));
      }
      return JSON.parse(fs.readFileSync(file, "utf8"));
    });
  }

  async function putObject(key, text, contentType) {
    const name = await bucket();
    const result = await withTemp(text, (file) =>
      aws(["s3api", "put-object", "--bucket", name, "--key", key, "--body", file, "--content-type", contentType, "--server-side-encryption", "AES256"])
    );
    if (result.code !== 0) {
      throw new Error(explain(result.err, "Could not write the vault"));
    }
  }

  const putDoc = (doc) => putObject(objectKey, JSON.stringify(doc), "application/json");
  const folderKey = (name) => `vault/${project}/folders/${name}.sealed`;

  async function getFolder(name, entry, key) {
    const bucketNow = await bucket();
    return withTemp(null, async (file) => {
      const result = await aws(["s3api", "get-object", "--bucket", bucketNow, "--key", folderKey(name), file]);
      if (result.code !== 0) {
        throw new Error(explain(result.err, `Could not read customer folder ${name} from the vault`));
      }
      const files = readZip(unseal(key, fs.readFileSync(file, "utf8")));
      const hash = crypto.createHash("sha256");
      for (const item of files) {
        hash.update(`${item.name}\0${sha(item.data)}\n`);
      }
      if (hash.digest("hex") !== entry.sha256) {
        throw new Error(`Customer folder ${name}: the vault copy is damaged (checksum).`);
      }
      return files;
    });
  }

  function compare(doc) {
    const stored = Object.fromEntries(Object.entries((doc && doc.files) || {}).filter(([rel]) => isVaultName(rel)));
    const names = [...new Set([...localNames(root, folders), ...Object.keys(stored)])].sort();
    return names.map((rel) => {
      const file = localPath(rel, root, folders);
      const here = readFile(file);
      const there = stored[rel];
      let state;
      if (!there) {
        state = "only here";
      } else if (!file) {
        state = "folder not added";
      } else if (!here) {
        state = "only in vault";
      } else {
        state = sha(here) === there.sha256 ? "same" : "differs";
      }
      return { rel, state, savedAt: there ? there.at : "", savedBy: there ? there.by : "" };
    });
  }

  // One row per customer folder's code: here, in the vault, or both.
  function compareFolders(doc, list = folders) {
    const stored = (doc && doc.folders) || {};
    const local = new Map(list.map((folder) => [path.basename(folder), folder]));
    const names = [...new Set([...local.keys(), ...Object.keys(stored)])].filter(isFolderName).sort();
    return names.map((name) => {
      const there = stored[name];
      const folder = local.get(name);
      let state;
      if (!folder) {
        state = "only in vault";
      } else if (!fs.existsSync(folder)) {
        state = "folder missing here";
      } else if (!there) {
        state = "only here";
      } else {
        state = folderFiles(folder).sha256 === there.sha256 ? "same" : "differs";
      }
      return { rel: folderRel(name), state, savedAt: there ? there.at : "", savedBy: there ? there.by : "", folder: true };
    });
  }

  const allRows = (doc, list) => [...compare(doc), ...compareFolders(doc, list)];

  async function status() {
    const doc = await getDoc();
    return { savedAt: doc ? doc.updatedAt : "", savedBy: doc ? doc.by : "", rows: allRows(doc) };
  }

  // Uploads every local settings file that is new or different. What is only in
  // the vault stays there, and the bucket keeps older versions.
  async function save() {
    const key = await dataKey();
    const old = await getDoc();
    const doc = {
      name: project,
      updatedAt: new Date().toISOString(),
      by: who(),
      files: { ...((old && old.files) || {}) },
      folders: { ...((old && old.folders) || {}) },
      env: { ...((old && old.env) || {}) }
    };
    const saved = [];
    for (const rel of localNames(root, folders)) {
      const buffer = readFile(localPath(rel, root, folders));
      if (buffer.length > MAX_FILE) {
        throw new Error(`${rel} is ${buffer.length} bytes, too big for a settings file.`);
      }
      if (doc.files[rel] && doc.files[rel].sha256 === sha(buffer)) {
        continue;
      }
      doc.files[rel] = { sha256: sha(buffer), size: buffer.length, data: seal(key, buffer), at: doc.updatedAt, by: doc.by };
      saved.push(rel);
    }
    for (const folder of folders) {
      const name = path.basename(folder);
      if (!isFolderName(name) || !fs.existsSync(folder)) {
        continue;
      }
      const code = folderFiles(folder);
      if (doc.folders[name] && doc.folders[name].sha256 === code.sha256) {
        continue;
      }
      if (code.size > MAX_FOLDER) {
        throw new Error(`Customer folder ${name} is ${Math.round(code.size / 1048576)} MB without packages and build output, too big for the vault.`);
      }
      await putObject(folderKey(name), seal(key, makeZip(code.files)), "text/plain");
      doc.folders[name] = { sha256: code.sha256, size: code.size, count: code.files.length, at: doc.updatedAt, by: doc.by };
      saved.push(folderRel(name));
    }
    if (saved.length) {
      await putDoc(doc);
    }
    return { saved, rows: allRows(doc), savedAt: saved.length ? doc.updatedAt : (old && old.updatedAt) || "", savedBy: saved.length ? doc.by : (old && old.by) || "" };
  }

  // Writes the vault's files here. A different local file is never lost:
  // replace=false keeps it and puts the vault copy next to it (.from-vault),
  // replace=true takes the vault copy and keeps yours as .bak-<time>.
  // customersDir: where customer folders that are only in the vault are made.
  // Without it they are skipped. A folder that is already there is added, never
  // overwritten. Returns the added folders in `added`.
  async function load({ replace = false, customersDir = "" } = {}) {
    const doc = await getDoc();
    if (!doc) {
      throw new Error("The vault has nothing for this project yet. Save to vault on the computer that has the files.");
    }
    const key = await dataKey();
    const written = [];
    const kept = [];
    const skipped = [];
    const added = [];
    const here = new Set(folders.map((folder) => path.basename(folder)));
    for (const [name, entry] of Object.entries(doc.folders || {})) {
      if (!isFolderName(name) || here.has(name)) {
        continue;
      }
      if (!customersDir) {
        skipped.push(folderRel(name));
        continue;
      }
      const target = path.join(customersDir, name);
      const exists = fs.existsSync(target);
      if (exists && fs.readdirSync(target).length) {
        if (!fs.existsSync(path.join(target, "custom-ui-app", "package.json"))) {
          throw new Error(`${target} already exists and is not a customer folder; move it away, then load again.`);
        }
      } else {
        const files = await getFolder(name, entry, key);
        for (const item of files) {
          const out = path.resolve(target, item.name);
          if (!out.startsWith(path.resolve(target) + path.sep)) {
            throw new Error(`Customer folder ${name}: ${item.name} points outside the folder.`);
          }
          fs.mkdirSync(path.dirname(out), { recursive: true });
          fs.writeFileSync(out, item.data);
        }
        written.push(folderRel(name));
      }
      folders = [...folders, target];
      added.push(target);
    }
    for (const [rel, entry] of Object.entries(doc.files || {})) {
      if (!isVaultName(rel)) {
        continue;
      }
      const file = localPath(rel, root, folders);
      if (!file) {
        skipped.push(rel);
        continue;
      }
      const here = readFile(file);
      if (here && sha(here) === entry.sha256) {
        continue;
      }
      const buffer = unseal(key, entry.data);
      if (sha(buffer) !== entry.sha256) {
        throw new Error(`${rel}: the vault copy is damaged (checksum).`);
      }
      let target = file;
      if (here && !replace) {
        target = `${file}.from-vault`;
        kept.push(rel);
      } else {
        if (here) {
          const backup = `${file}.bak-${Date.now()}`;
          fs.writeFileSync(backup, here, { mode: 0o600 });
        }
        written.push(rel);
      }
      fs.mkdirSync(path.dirname(target), { recursive: true });
      fs.writeFileSync(target, buffer, { mode: 0o600 });
      fs.chmodSync(target, 0o600);
    }
    return { written, kept, skipped, added, rows: allRows(doc), savedAt: doc.updatedAt, savedBy: doc.by };
  }

  return { status, save, load };
}

module.exports = { createVault, isEnvName, isVaultName, localNames };
