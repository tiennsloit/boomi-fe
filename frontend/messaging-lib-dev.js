// Local stand-in for the Boomi platform's messaging library.
//
// index.ts looks for window.MessagingLibDev and calls init() -> a client with
// getLoggedinUser / executeFlow / getJobResult. Each of those is one POST to
// the dev messaging API (server/server.js), which unwraps to data.payload.

// From .env, no fallback: the UI's "Initialization failed" status names the
// variable when it is missing.
const MESSAGING_API_URL = (import.meta.env?.VITE_MESSAGING_API || "").trim();

let messageId = 0;

async function sendMessage(type, data) {
  if (!MESSAGING_API_URL) {
    throw new Error("Missing VITE_MESSAGING_API in .env (see .env.example), e.g. http://localhost:<MESSAGING_API_PORT>/message.");
  }

  let response;
  try {
    response = await fetch(MESSAGING_API_URL, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ id: (messageId += 1), type, data: data || {} })
    });
  } catch (error) {
    throw new Error(
      `Cannot reach the dev messaging API at ${MESSAGING_API_URL}. Start it with "npm run dev" in server/. (${error.message})`
    );
  }

  if (!response.ok) {
    throw new Error(`Messaging API responded ${response.status} for "${type}".`);
  }

  const envelope = await response.json();
  const result = envelope && envelope.data ? envelope.data : {};

  if (!result.ok) {
    const payload = result.payload || {};
    throw new Error(payload.message || `Messaging API rejected "${type}".`);
  }

  return result.payload;
}

const client = {
  getLoggedinUser: () => sendMessage("get-loggedin-user"),
  executeFlow: (request) => sendMessage("execute-flow", request),
  getJobResult: (request) => sendMessage("get-job-result", request)
};

window.MessagingLibDev = {
  init: (options) => sendMessage("init", options).then(() => client)
};
