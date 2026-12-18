# d365-tool

Local tool to get Microsoft Entra tokens (client credentials, device code, auth code + PKCE, refresh), read
Dynamics 365 SharePoint document locations (Dataverse), and upload files to SharePoint (Microsoft Graph).

    npm start        # Electron app
    node server.js   # or just the web UI at http://127.0.0.1:3838
    npm test         # automated tests against a mock Microsoft
    npm run dist     # arm64 DMG

Secrets are typed into the UI only; nothing is stored. See the in-app Setup guide for Entra / Dynamics configuration.
