# Running this project for another company

The code is company-neutral. Everything that differs per company lives in one
git-ignored env file at the project root.

1. Copy the template: `cp .env.example .env.<company>` (e.g. `.env.acme`) and fill it in
   (Boomi master account, API token, setup-user emails, record key, ports).
2. Run locally: `npm run app` opens a window where you pick the company and press
   Start. By hand: `ENV_FILE=.env.<company> npm run dev:env`
3. Build the deployable Boomi bundle: `ENV_FILE=.env.<company> npm run build:company`
   (`frontend/build/index.js`). It reads that file only, never `.env`.

Rules
- Fix bugs and add features in the code, never in an env file. A fix then applies to
  every company the next time they rebuild.
- Never put a company name, email, account id or URL in source; add a `VITE_*`
  variable in `frontend/constants.ts` and `.env.example` instead.
- `.env.*` files hold secrets and are git-ignored; only `.env.example` is committed.
- `VITE_*` values are bundled into client JS (see #13), so treat them as visible.
- Dev (`--mode`) still falls back to `.env` for keys missing from `.env.<company>`;
  the build does not. Keep company files complete.

## Adding a new customer folder

A customer folder holds the customer's own look and build, plus a copy of the
shared code from this project. New ones are made from the **customer template**,
which lives in a private S3 bucket (`boomi-customer-template`), never in git.

In Boomi Customer Sync (`cd sync-tool && npm start`), section 5:

1. **Create new customer…** downloads the template and opens a form.
2. Fill in the customer name, where to create the folder, and the settings. They
   go only into the new folder's `.env` (owner-only file); the form lists every
   variable the code reads, split into "built into the deployed UI" and "local
   development only". "Generate" makes a record encryption key.
3. Pick the customer's colours. They start from the template's own colours (not
   this project's generic theme) and set the `--brand-*` / `--page-bg-*` tokens
   in `index.css`; the `?v=` in `index.html` is bumped so browsers reload it.
4. **Create customer folder**. With "copy the latest shared code" ticked, the new
   folder is current straight away (Compare shows all files "Same").
5. Then `cd <folder>/custom-ui-app && npm install && npm run build` and deploy
   `dist/`. Production needs no server; `custom-messaging-api` is for `npm run dev`.

What differs between this project and a customer folder:

| | This project | Customer folder |
|---|---|---|
| Shared code (`index.ts` and its modules, `constants.ts`, `record-crypto.ts`, `shared-web-server-users.ts`, messaging API) | source of truth | copy, kept in step by the sync tool |
| Company values | `.env.<company>` | `.env` |
| Look | generic `styles.css` | own `index.html`, `index.css` (colour tokens), platform UI kit in `public/vendor/` |
| Build | `build-boomi.mjs` | `build-dist.mjs` (copies the UI kit) + `build-bundle.mjs` (`PRODUCTION_ENV_KEYS`) |
| Platform settings | none | `settings/*.json` |
| Layout | `frontend/`, `server/` | `custom-ui-app/`, `custom-messaging-api/` |

**Updating the template**: "Update template from a folder…" (or
`node cli.js template publish <folder> --yes`) zips a customer folder without
`.env*`, `node_modules`, build output, backups and the leftovers listed in
`templateExclude` (`sync-tool/lib/config.js`). It refuses if a value from that
folder's `.env`, or a token written into the code, is found in any file. The
bucket keeps old versions (10 most recent, 180 days).

Also add other customers' names to `sync-tool/guard.local.json` (git-ignored) so a
bundle that mentions them is refused. If a customer's folders are named
differently, add a `sync-tool/sync-map.json` (see `sync-tool/sync-map.example.json`).
