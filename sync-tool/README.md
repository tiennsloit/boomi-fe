# Boomi Customer Sync

Keeps a customer's deployment folder on the latest shared code, without git and
without anyone merging by hand.

It answers three questions:

1. **Which files does this customer folder need?** Compared file by file, ignoring
   Windows/Unix line endings.
2. **Will it work there?** Checks the customer's `.env` and build allowlist. Only the
   *names* of settings are read; values are never read out, shown or bundled.
3. **How do I take it with me?** Makes a zip with a one-command Windows 11 applier.

## Run it (Windows 11, one command)

Needs [Node.js LTS](https://nodejs.org). In the project folder:

```
sync-tool\run-windows.cmd
```

The first run installs the tool (about a minute). It then opens the window.
Same thing by hand: `cd sync-tool` then `npm install` then `npm start`.

## Boomi Launcher: choose a customer and run it

```
npm run app          # in the project root (or: npm run launch, in sync-tool)
```

The window lists every `.env` / `.env.<company>` file in the project root, plus any
customer folders you add. **Start** runs that customer's UI and messaging API and
opens it; **Edit as text** opens its settings file in a text editor. A profile
only gets the settings in its own file. Its own ports are used when free,
otherwise the next free ones. Closing the launcher stops everything it started.
Needs `npm install` in `sync-tool` once.

**New Boomi account…** (or **Token & settings…** on any card) is a form with
every setting a customer needs: master account ID, user email, platform
API token, record encryption key (Generate), device login user, optional setup
users and proxy, and ports. **Check account** signs in to Boomi with what is
typed before anything is saved; **Save and start** writes `.env` (blank name) or
`.env.<name>`, keeping the old file as `<file>.bak-<time>`, then runs it. These
profiles run this project's own UI, i.e. the generic theme. Saved secrets are
never shown again; a secret box left blank keeps the saved value. In a customer
folder only the changed lines of its `.env` are rewritten, and the old file is kept
in the launcher's own data folder (`settings-backups`).

### Replacing a master API token

1. In Boomi, signed in as the master user: Settings → Account Information and
   Setup → Platform API Tokens → **Add Token**, and copy it. Keep the old one for now.
2. In the launcher: **Token & settings…** on the customer's card, paste it in
   **Platform API token**, **Check account**, then **Save**. Repeat for every card
   that used the old token.
3. **Save to vault**, then **Load from vault** on your other computers.
4. The token is built into the UI, so build and deliver again any UI that is
   already in use with the old token.
5. Revoke the old token in Boomi.

Leave the record encryption key alone: a new one makes the saved customer records
unreadable.

**Theme** on a project card picks the look of that customer's local UI:
*Generic (blue)*, or a theme file in `frontend/themes/<id>.css`. It is saved as
`VITE_UI_THEME` in that customer's settings file (generic = not set), and a
running customer restarts to show it. It only changes the local UI: the Boomi
build and customer folders keep their own look.

Theme files are a customer's own look, so they are **not in git**
(`frontend/themes/` is git-ignored). They travel in the settings vault: **Save to
vault** uploads them encrypted to S3, **Load from vault** brings them to another
computer. A theme names itself in its first comment, e.g. `/* Theme: Red */`.

**Show saved tokens** on a card reads that customer's saved setup records from
the master account (folder queries only, nothing is changed), decrypts them with
the file's `VITE_RECORD_ENCRYPTION_KEY` and shows the raw token with a Copy
button, marking the one the app signs in with. They are shown only until you
press Hide or close the launcher.

## Settings vault: the same settings on another computer

In the launcher, **Save to vault** uploads the git-ignored settings files
(`.env`, `.env.<company>`, `guard.local.json`, `sync-map.json`, the themes in
`frontend/themes/`, and the `.env` of added customer folders) and the code of every added customer folder (without
`.env*`, `node_modules`, build output or backups, one sealed zip each), **Compare**
shows what differs, and **Load from vault** writes them here. Customer folders
that are only in the vault are made under a folder you choose once (remembered)
and added to the list, so another computer gets every customer without adding
them again. An existing folder is never overwritten. A different local file is never lost: you choose to keep it
(the vault copy lands next to it as `.from-vault`) or replace it (yours is kept
as `.bak-<time>`).

Files are sealed with AES-256-GCM before upload, into the private, versioned S3
bucket `env-vault-<AWS account id>` (object `vault/boomi-settings.json`); the key
is the SecureString `/env-vault/key` in Parameter Store (`ap-southeast-1`).

### On a new computer

1. Install Git, Node.js LTS (22 or newer) and the AWS CLI.
2. `aws configure` with an access key of the AWS account that holds the vault.
3. Clone this repository, then `npm --prefix sync-tool install`.
4. `npm run app`, press **Load from vault**, then **Start** a customer.
   The first start installs that customer's packages.

   Customer folders: pick where they go when asked; they appear in the list.
Without a window: `npm run vault -- status`, `save [--folder <dir>]`,
`load [--replace] [--customers-dir <dir>]`.

## Use it

1. Choose the customer's folder (the one holding the UI app and the messaging API).
2. Read **Files**: *Different* or *Missing* are what must be brought.
3. Read **Will it work there?** Fix any problem it lists in the customer folder.
4. **Create bundle.** You get `customer-sync-<time>.zip` and a folder.

### At the customer (Windows 11, no Node needed)

Unzip the bundle, then:

```
apply.cmd "C:\path\to\customer-folder"
```

Add `/dry` after the path to only see what would change. It verifies the bundle's
SHA-256 hashes, backs up every file it replaces into `.sync-backup\<time>` inside
the customer folder, copies the files, then checks the customer's `.env` by name.

## Build the Mac app (Apple silicon)

Run these **in the `sync-tool` folder** (not the project root: that has no
`dist` script, and `npm version` there would bump the wrong package):

```
cd sync-tool          # from the project root, e.g. ~/Projects/boomi-settings
npm install           # first time only, or after package.json changes
npm test              # optional: all tests should pass
npm version patch     # 1.0.3 -> 1.0.4 in sync-tool/package.json and package-lock.json
npm run dist          # builds the DMG
```

- `npm version patch` only changes the version number: `.npmrc` here sets
  `git-tag-version=false`, so it makes no commit and no tag. Commit the two
  changed files yourself. Use `npm version minor` or `major` for bigger changes.
- `npm run dist` writes to **`sync-tool/dist/`**:
  - `Boomi Customer Sync-<version>-arm64.dmg`, the file to share or install
    (e.g. `dist/Boomi Customer Sync-1.0.4-arm64.dmg`)
  - `mac-arm64/Boomi Customer Sync.app`, the unpacked app, for a quick test
    (`open "dist/mac-arm64/Boomi Customer Sync.app"`)
  - `.blockmap` and `builder-*.yml` files, which can be ignored.
  `dist/` is git-ignored and older DMGs stay there until you delete them.
- Check it: `hdiutil verify "dist/Boomi Customer Sync-<version>-arm64.dmg"`
  should end with `VALID`.

The build is for Apple silicon Macs (arm64) only. The first `npm run dist`
downloads Electron and build tools, so it needs the internet and takes a few
minutes. The DMG is not code-signed, so the first time you open it on another
Mac, right-click the app and choose Open.

The packaged app opens the **Boomi Launcher** (customers, token and settings form,
settings vault); its **Customer Sync…** button opens the sync window (`--sync`).
In the launcher, choose **Project folder…** once (your clone of this repository).

The packaged app has no project folder next to it, so on first start choose the
**Source** folder (the project folder that holds `frontend` and `server`); it is
remembered. Its optional `sync-map.json` and `guard.local.json` go in the app's
data folder (`~/Library/Application Support/Boomi Customer Sync/`).

The icon is `build/icon.svg`. After editing it, run `npm run icon` to rebuild
`build/icon.png` and `build/icon.icns`.

## Command line (no window)

```
node cli.js list
node cli.js compare <customer-folder>
node cli.js check   <customer-folder>
node cli.js export  [<customer-folder>] [--out <dir>] [--all] [--frontend-only]
```

`check` exits with code 2 when there are problems. `--frontend-only` (also a
checkbox in the window) leaves out the messaging API files: see below.

## What is synced

The default map is the usual layout (a UI app and a messaging API); see
`lib/config.js`. Only shared code is listed. UI markup, styles, vendor files and
settings belong to the customer folder and are never touched.

| Files | Needed for |
|---|---|
| UI app: `index.ts` and the modules it imports (`account-setup.ts`, `boomi-api.ts`, `master-records.ts`, `state.ts` and the others: see `lib/config.js`), `constants.ts`, `record-crypto.ts`, `shared-web-server-users.ts` | production (`npm run build`) and dev |
| Messaging API: `server.js`, `constants.js`, `dev.js` (`devOnly`) | `npm run dev` only |

Production is the frontend alone: `npm run build` bundles `index.ts` and its imports
into `dist/js/index.js`, with only the `PRODUCTION_ENV_KEYS` values from `.env`, and
removes the dev messaging script from `index.html`. The deployed UI runs inside Boomi
and never calls the messaging API. So for a production-only customer, tick
**Frontend only** (or pass `--frontend-only`); syncing the server files as well does
no harm to the build.

For a customer with different folder names, copy `sync-map.example.json` to
`sync-map.json` (git-ignored) and edit it. The tool refuses any entry that points
at `.env*`, `node_modules`, `.git`, or outside the folder.

## New customer (template in S3)

Section 5 of the window makes a new customer folder from the template in the
private bucket `boomi-customer-template` (`ap-southeast-1`): it asks for the
customer's `.env` settings and colours, and copies the latest shared code. See
`COMPANIES.md` in the project root for the steps. It uses this machine's normal
AWS sign-in (`aws configure` or `aws sso login`); no AWS keys are stored by the tool.

```
node cli.js template info
node cli.js template publish <customer-folder>          # dry run: lists the files
node cli.js template publish <customer-folder> --yes    # uploads
```

## Guard words

Put words that must never reach a customer, such as another customer's name, in
`guard.local.json` (git-ignored): `["somename"]`. Creating a bundle is refused if
any of them appears in a file being bundled. Keeping the list local means the
words themselves are never committed.

## Tests

```
npm test
```
