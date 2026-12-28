# Boomi Settings

A custom UI for Boomi ("Scan to Boomi" / "Boomi Settings"):

| Folder | What it is |
|---|---|
| `frontend/` | The UI: `index.jsx` (markup), `index.ts` and its modules (`account-setup.ts`, `boomi-api.ts`, `master-records.ts`, `state.ts`, ...), with a Vite dev server |
| `server/` | The local messaging API used in development, plus a Boomi API mock |
| `sync-tool/` | Boomi Launcher and Customer Sync (Electron): run a company's settings, sync the shared code to customer folders |

Per-company settings live in git-ignored env files: see [COMPANIES.md](COMPANIES.md).

## What is where

`frontend/`, the UI:

| File | What it holds |
|---|---|
| `index.jsx` | The markup (tabs, panes, forms) |
| `index.ts` | Start-up and the screens: wires the markup to everything below |
| `state.ts` | What the screens share while the page is open (`state`, `els`) |
| `types.ts` | Shared TypeScript types |
| `constants.ts` | The `VITE_*` settings read from the env file |
| `boomi-api.ts` | Sends a request to Boomi through the messaging library and waits for the reply |
| `boomi-requests.ts` | Builds the Boomi Platform API requests (URLs, headers, auth) |
| `boomi-replies.ts` | Reads Boomi's replies and turns errors into messages |
| `boomi-xml.ts` | Reads and edits Boomi component XML |
| `account-setup.ts` | Environments, runtimes and the Shared Web Server of an account |
| `master-records.ts` | The master account's saved setups (`Customer Accounts/...`) |
| `record-crypto.ts` | Encrypts the saved API tokens |
| `shared-web-server-users.ts` | Adds users and tokens to a runtime's Shared Web Server |
| `api-gateway.ts` | The API gateway's routes and URLs |
| `components.ts`, `templates.ts`, `deployments.ts` | Components, provider templates and deployments |
| `oauth.ts`, `upload-results.ts` | Connection logins and test uploads |
| `custom-ui-styles.ts` | The app's own CSS |
| `util.ts` | Small helpers (logging, waiting, parsing) |
| `tests/` | All frontend tests |
| `main.ts`, `index.html`, `styles.css`, `messaging-lib-dev.js` | Development only: the page Vite serves and a stand-in for the platform's messaging library |
| `vite.config.js`, `load-secrets.mjs`, `env.d.ts`, `tsconfig.json` | Dev server, settings loading and TypeScript settings |
| `build-dist.mjs`, `build-boomi.mjs`, `ui-bundle.mjs` | `npm run build` (`dist/`) and `npm run build:boomi` (one file for the Boomi platform) |
| `scripts/ensure-packages.mjs` | Installs packages on the first start |

`server/`, development only (never deployed):

| File | What it holds |
|---|---|
| `server.js` | The local messaging API the UI talks to in development |
| `dev.js` | Starts it for `npm run dev` |
| `boomi-mock-server.js` | An offline stand-in for the Boomi Platform API (`npm run mock`) |
| `constants.js` | Values shared by the two servers |
| `scripts/bootstrap-api-service.mjs` | One-time setup of the first API Service in a brand-new account |

## Run it

```bash
npm run install:all   # first time
npm run dev           # messaging API and UI, with .env
npm run app           # or the Boomi Launcher: pick a company and press Start
```

## Tests

None of the tests call Boomi or need a network.

From the project root:

```bash
npm test              # all frontend tests
npm run typecheck     # type errors only
```

In `frontend/`:

| Command | What it runs |
|---|---|
| `npm test` | All frontend tests: everything in `tests/` (`node --test`) |
| `npm run check` | Typecheck, all tests, then the build; stops at the first failure. Run it before a commit |
| `npm run typecheck` | Type errors only |
| `node --test tests/oauth.test.mjs` | One test file |

The tests bundle the real modules and run them with made-up settings
(`tests/helpers.mjs`), so no `.env` is needed.

The sync tool and launcher have their own tests:

```bash
cd sync-tool
npm test
```

A run ends with a summary such as `ℹ pass 258` and `ℹ fail 0`; anything
failing is listed under `✖ failing tests`.
