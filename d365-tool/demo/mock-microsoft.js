// Stand-in for Entra + Dataverse + Microsoft Graph, with FAKE data, for demos and recordings. No real tenant is contacted.
// Run: node demo/mock-microsoft.js [port]   (default 3841)
const http = require("node:http");
const PORT = Number(process.argv[2] || 3841);
const ORIGIN = `http://127.0.0.1:${PORT}`;
const SECRET = "demo-secret";
const ACCOUNT_ID = "11111111-aaaa-bbbb-cccc-222222222222";
const FOLDER = "https://contoso.sharepoint.com/sites/Sales/account/Contoso_Ltd_A1B2C3";
const items = new Map(); // "drive/path" -> { name, size }

const read = (req) => new Promise((r) => { const c = []; req.on("data", (d) => c.push(d)); req.on("end", () => r(Buffer.concat(c))); });
const json = (res, status, o) => { res.writeHead(status, { "Content-Type": "application/json" }); res.end(JSON.stringify(o)); };

http.createServer(async (req, res) => {
  const url = new URL(req.url, ORIGIN);
  const p = decodeURIComponent(url.pathname);
  const auth = req.headers.authorization;
  console.log(req.method, p);

  if (/^\/[^/]+\/oauth2\/v2\.0\/token$/.test(p)) {
    const f = Object.fromEntries(new URLSearchParams((await read(req)).toString()));
    if (f.grant_type === "client_credentials") {
      if (f.client_secret !== SECRET) return json(res, 401, { error: "invalid_client", error_description: "AADSTS7000215: Invalid client secret provided." });
      const token = f.scope.includes("graph.microsoft.com") ? "sim-graph-token" : "sim-dataverse-token";
      return json(res, 200, { access_token: token, token_type: "Bearer", expires_in: 3599 });
    }
    return json(res, 400, { error: "unsupported_grant_type", error_description: "simulation supports client credentials only" });
  }

  if (p.startsWith("/api/data/v9.2/")) {
    if (auth !== "Bearer sim-dataverse-token") return json(res, 401, { error: { message: "Authorization has been denied for this request." } });
    if (p.endsWith("/WhoAmI")) return json(res, 200, { UserId: "aaaaaaaa-0000-0000-0000-000000000001", BusinessUnitId: "bbbbbbbb-0000-0000-0000-000000000002", OrganizationId: "cccccccc-0000-0000-0000-000000000003" });
    if (p.endsWith("/sharepointdocumentlocations")) {
      const filter = url.searchParams.get("$filter") || "";
      if (!filter.includes(ACCOUNT_ID)) return json(res, 200, { value: [] });
      return json(res, 200, { value: [
        { sharepointdocumentlocationid: "dddddddd-0000-0000-0000-000000000004", name: "Documents on Contoso Ltd", relativeurl: "account/Contoso_Ltd_A1B2C3", absoluteurl: FOLDER, _parentsiteorlocation_value: "eeeeeeee-0000-0000-0000-000000000005" },
      ] });
    }
  }

  if (p.startsWith("/v1.0/")) {
    if (auth !== "Bearer sim-graph-token") return json(res, 401, { error: { message: "Access token validation failure. Invalid audience." } });
    let m;
    if (p === "/v1.0/sites/contoso.sharepoint.com:/sites/Sales") return json(res, 200, { id: "site-sales", displayName: "Sales", webUrl: "https://contoso.sharepoint.com/sites/Sales" });
    if (p === "/v1.0/sites/site-sales/drives" || p === "/v1.0/sites/contoso.sharepoint.com:/sites/Sales:/drives")
      return json(res, 200, { value: [{ id: "drv-account", name: "account", webUrl: "https://contoso.sharepoint.com/sites/Sales/account" }] });
    if (req.method === "PUT" && (m = /^\/v1\.0\/drives\/([^/]+)\/root:\/(.+):\/content$/.exec(p))) {
      const raw = await read(req);
      const name = m[2].split("/").pop();
      items.set(`${m[1]}/${m[2]}`, { name, size: raw.length, webUrl: `https://contoso.sharepoint.com/sites/Sales/account/${m[2]}` });
      return json(res, 201, { id: "01SIMULATEDITEM", name, size: raw.length, webUrl: `https://contoso.sharepoint.com/sites/Sales/account/${m[2]}` });
    }
    if (req.method === "GET" && (m = /^\/v1\.0\/drives\/([^/]+)\/root:\/(.*):\/children$/.exec(p))) {
      const prefix = `${m[1]}/${m[2]}/`;
      const value = [...items].filter(([k]) => k.startsWith(prefix) && !k.slice(prefix.length).includes("/")).map(([, v]) => ({ name: v.name, size: v.size, webUrl: v.webUrl, file: {} }));
      return json(res, 200, { value });
    }
  }
  json(res, 404, { error: { message: "simulation: not found " + p } });
}).listen(PORT, "127.0.0.1", () => console.log(`SIMULATED Microsoft (fake data) on ${ORIGIN}`));
