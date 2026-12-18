# Dynamics 365 + SharePoint: what was set up, and how

Record of the Dynamics 365 (Dataverse) / SharePoint document-location integration and the `d365-tool` used to test it.
No secrets or IDs are stored here. Real values live in the git-ignored `defaults.local.json`
(or `~/.d365-tool/defaults.json`) and in the Entra admin center. Tracking issue: #11.

## Architecture

- Dynamics 365 Sales is integrated with SharePoint (Document Management). Each record (account, opportunity, ...)
  has `sharepointdocumentlocation` rows that point at a SharePoint folder.
- Two APIs are involved and they need **two different tokens**:
  - **Dataverse** (`https://<org>.crm5.dynamics.com`): read document locations. Scope `<org>/.default` (app-only)
    or `<org>/user_impersonation` (delegated).
  - **Microsoft Graph** (`https://graph.microsoft.com`): upload to SharePoint. Scope `.default` with
    `Sites.ReadWrite.All` (app-only) or delegated `Sites.ReadWrite.All`.
  - A Graph token cannot call Dataverse (wrong audience); this was the cause of the original curl failure.
- Upload path: list locations (Dataverse) -> take `absoluteurl` -> resolve site + document library via Graph
  (the entity library is usually named after the table, e.g. `account`) -> PUT file (<= 4 MB) or resumable
  upload session (> 4 MB).

## Environment

| Item | Value |
|---|---|
| Dynamics org | `https://<org>.crm5.dynamics.com` (your environment's URL; see Power Platform admin center) |
| Entra tenant | your tenant (its GUID goes in `defaults.local.json`) |
| App registrations | an app-only app (client credentials; has Graph `Sites.ReadWrite.All` application role) and, optionally, a delegated app (`user_impersonation`) |
| Tool | `d365-tool/` (Electron + local Node server, port 3838) |

## Entra / Dynamics configuration

1. **App registration** (entra.microsoft.com): note Application (client) ID and Directory (tenant) ID; create a client
   secret and keep the **Value** (not the Secret ID) outside the repo.
2. **Graph / SharePoint, app-only:** API permissions -> Microsoft Graph -> Application -> `Sites.ReadWrite.All`
   (or `Sites.Selected`) -> grant admin consent.
3. **Dataverse, app-only:** Power Platform admin center -> Environments -> environment -> Settings -> Users +
   permissions -> **Application users** -> New app user -> pick the app, business unit, and a security role that can read
   Document Location and the target records. Without this, Dataverse returns 401.
4. **Delegated (device code / browser login):** API permissions -> Dynamics CRM `user_impersonation` and
   Microsoft Graph `Sites.ReadWrite.All` (delegated), grant consent. The signed-in user needs a Dynamics license and
   SharePoint access.
5. **Device code:** either set Authentication -> **Allow public client flows = Yes**, or (if the app is a confidential
   client) provide the client secret; the tool then sends it when redeeming the code.
6. **Browser login (auth code + PKCE):** add redirect URI `http://localhost:3838/callback`
   (Mobile and desktop platform, or Web if using a secret).
7. Password (ROPC) grant is not supported: it failed (MFA / Conditional Access) and should not be used.

## Findings from real-tenant attempts

- Password grant: did not work.
- Client credentials with Graph scope: works; token carries `Sites.ReadWrite.All`.
- Same Graph token against Dataverse: fails (audience). Needs a Dataverse-scoped token.
- Device code start with a delegated app: accepted by Entra.
- Device code redeem with a delegated app: `AADSTS7000218` (needs `client_secret`/`client_assertion`),
  meaning the app is not enabled as a public client. Fix: enable public client flows, or supply the secret
  (tool now sends it when provided; covered by tests).
- Device codes expire after about 15 minutes (`AADSTS70020`); sign in right after generating one.
- Sign-in as a different user than expected is possible (the page auto-selected another account): choose
  "Use another account" and pick the user that has Dynamics + SharePoint access.
- A default environment may have no Dynamics 365 Sales app, and SharePoint integration may never have been
  configured: SharePoint Sites and Document Locations are then both empty.
- Creating the SharePoint Site record (`https://<tenant>.sharepoint.com`) as a user without admin rights fails with Insufficient
  Permissions (`prvCreateSharePointSite`) when that user only has Environment Maker + Basic User. An admin must assign
  System Administrator (or a role with SharePoint Site create) before Document Management can be set up.

## Login / admin URLs

- Device code: https://login.microsoft.com/device
- Sign-in: https://login.microsoftonline.com
- Microsoft 365: https://www.office.com
- Entra admin center: https://entra.microsoft.com
- Power Platform admin center: https://admin.powerplatform.microsoft.com
- Dynamics org: https://<org>.crm5.dynamics.com
- SharePoint admin: https://<tenant>-admin.sharepoint.com

## Using the tool

    cd d365-tool
    npm start                      # Electron; or: node server.js -> http://127.0.0.1:3838
    npm test                       # tests against a mock Microsoft
    node demo/mock-microsoft.js    # simulated Microsoft (fake data) for demos, see demo/defaults.demo.json
    npm run dist                   # arm64 DMG

1. Pick a profile (prefilled), choose resource Dataverse, get a token (client credentials / device code / browser login).
2. **Who am I** to prove the token; **List document locations** (or run the raw query) for the record GUID.
3. Choose resource Graph, get a token (or **Use refresh token** after a user login), run a Graph query to inspect the
   site/drives, then upload to the folder URL.
4. Verify the file through the Graph query (folder children) or in SharePoint.

## Status

- [x] Tool built and tested against a mock (41 tests)
- [x] Simulated end-to-end demo recorded (`demo/*.mp4`, git-ignored, labeled SIMULATION)
- [x] Device code start works against the real tenant
- [ ] Device code redeem (needs public client flows enabled, or secret supplied)
- [ ] System Administrator role for the working user (blocked: needs an admin)
- [ ] SharePoint Site record + Document Management for Account
- [ ] Application User + role in the Dynamics environment (for app-only Dataverse access)
- [ ] End-to-end on a real Account: list locations, upload a small file, confirm in SharePoint
- [ ] Rotate client secrets and password that were pasted in chat
