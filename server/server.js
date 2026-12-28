import express from "express";
import cors from "cors";
import crypto from "node:crypto";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { writeFile, unlink } from "node:fs/promises";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { Agent, fetch as undiciFetch, ProxyAgent, setGlobalDispatcher } from "undici";
import { requireEnv } from "./constants.js";

// MESSAGING_API_PORT must match the port in VITE_MESSAGING_API. Dev only:
// BOOMI_VALIDATE_USER_ID is reported as the logged-in user (the device
// supplies the real one).
const { MESSAGING_API_PORT, BOOMI_VALIDATE_USER_ID } = requireEnv("MESSAGING_API_PORT", "BOOMI_VALIDATE_USER_ID");

const app = express();
const PORT = Number(MESSAGING_API_PORT);

app.use(cors());
app.use(express.json({ limit: "5mb" }));

const MessageTypes = {
  EXECUTE_FLOW: "execute-flow",
  EXECUTE_JOB_PRINTER: "execute-job-printer",
  EXECUTE_JOB_SCANNER: "execute-job-scanner",
  GET_APP_BASE: "get-app-base",
  GET_APP_SETTINGS: "get-app-settings",
  GET_JOB_RESULT: "get-job-result",
  GET_LAST_JOB: "get-last-job",
  SHOW_LAUNCHER: "show-launcher",
  SHOW_JOB_LOGS: "show-job-logs",
  INIT: "init",
  LOAD_ITEM: "load-item",
  LOGOUT_USER: "logout-user",
  SAVE_ITEM: "save-item",
  DEVICE_STATUS_UPDATED: "device-status-updated",
  RESET_AUTO_LOGOUT_TIMER: "reset-auto-logout-timer",
  GET_LOGGEDIN_USER: "get-loggedin-user",
  GET_STATUS: "get-status",
  GET_APP_INFO: "get-app-info"
};

const jobs = new Map();
let lastJobId = null;
const execFileAsync = promisify(execFile);

function nowIso() {
  return new Date().toISOString();
}

function logInfo(stage, details) {
  console.log("[custom-messaging-api]", JSON.stringify({
    time: nowIso(),
    stage,
    details: details || null
  }));
}

function logError(stage, details) {
  console.error("[custom-messaging-api]", JSON.stringify({
    time: nowIso(),
    stage,
    details: details || null
  }));
}

// undici gives up connecting after 10 s, which a slow or busy network to
// Boomi exceeds (seen: 11 s for the TLS handshake), and then reports only
// "fetch failed". Allow a minute to connect; a connection that never opened
// never sent the request, so it is also tried once more.
const CONNECT_TIMEOUT_MS = 60000;
const CONNECT_ATTEMPTS = 2;

function directAgent() {
  return new Agent({ connect: { timeout: CONNECT_TIMEOUT_MS } });
}

function proxyAgent(uri) {
  return new ProxyAgent({ uri, proxyTls: { timeout: CONNECT_TIMEOUT_MS }, requestTls: { timeout: CONNECT_TIMEOUT_MS } });
}

function isConnectTimeout(error) {
  const code = (error && error.cause && error.cause.code) || (error && error.code);
  return code === "UND_ERR_CONNECT_TIMEOUT";
}

function configureFetchProxyFromEnv() {
  const httpsProxy = process.env.HTTPS_PROXY || process.env.https_proxy;
  const httpProxy = process.env.HTTP_PROXY || process.env.http_proxy;
  const proxyUrl = httpsProxy || httpProxy;

  if (!proxyUrl) {
    setGlobalDispatcher(directAgent());
    logInfo("proxy.not_configured", { reason: "No HTTP(S)_PROXY env var set" });
    return;
  }

  try {
    setGlobalDispatcher(proxyAgent(proxyUrl));
    logInfo("proxy.configured", {
      proxyHost: new URL(proxyUrl).host,
      source: httpsProxy ? "HTTPS_PROXY" : "HTTP_PROXY"
    });
  } catch (error) {
    logError("proxy.configure_failed", {
      message: error && error.message ? error.message : String(error)
    });
  }
}

function redactHeaders(headers) {
  const source = headers || {};
  const redacted = {};

  Object.keys(source).forEach((key) => {
    if (key.toLowerCase() === "authorization") {
      redacted[key] = "<redacted>";
      return;
    }
    redacted[key] = source[key];
  });

  return redacted;
}

function extractFetchErrorDetails(error) {
  const cause = error && error.cause ? error.cause : null;
  return {
    name: error && error.name ? error.name : null,
    message: error && error.message ? error.message : String(error),
    code: (cause && cause.code) || (error && error.code) || null,
    errno: (cause && cause.errno) || (error && error.errno) || null,
    syscall: (cause && cause.syscall) || null,
    address: (cause && cause.address) || null,
    port: (cause && cause.port) || null,
    stack: error && error.stack ? error.stack : null
  };
}

function buildProxyUrl(proxyConfig) {
  if (!proxyConfig || typeof proxyConfig !== "object") {
    return null;
  }

  if (typeof proxyConfig.url === "string" && proxyConfig.url.trim()) {
    return proxyConfig.url.trim();
  }

  const host = typeof proxyConfig.host === "string" ? proxyConfig.host.trim() : "";
  if (!host) {
    return null;
  }

  const protocol =
    typeof proxyConfig.protocol === "string" && proxyConfig.protocol.trim()
      ? proxyConfig.protocol.trim().replace(/:$/, "")
      : "http";

  const port = proxyConfig.port != null ? String(proxyConfig.port).trim() : "";
  const username =
    typeof proxyConfig.username === "string" ? encodeURIComponent(proxyConfig.username) : "";
  const password =
    typeof proxyConfig.password === "string" ? encodeURIComponent(proxyConfig.password) : "";

  const auth = username ? `${username}${password ? `:${password}` : ""}@` : "";
  const hostAndPort = port ? `${host}:${port}` : host;
  return `${protocol}://${auth}${hostAndPort}`;
}

function redactProxyConfig(proxyConfig) {
  if (!proxyConfig || typeof proxyConfig !== "object") {
    return null;
  }

  return {
    protocol: proxyConfig.protocol || null,
    host: proxyConfig.host || null,
    port: proxyConfig.port || null,
    username: proxyConfig.username || null,
    password: proxyConfig.password ? "<redacted>" : null,
    hasUrl: !!(typeof proxyConfig.url === "string" && proxyConfig.url.trim())
  };
}

function logResponseBody(stage, details) {
  logInfo(stage, {
    jobId: details.jobId,
    request: {
      url: details.url,
      method: details.method
    },
    response: {
      status: details.status,
      contentType: details.contentType || null,
      body: details.body
    },
    transport: details.transport,
  });
}

function buildResponse(request, ok, payload) {
  return {
    id: typeof request.id === "number" ? request.id : -1,
    timestamp: new Date().toISOString(),
    data: {
      ok,
      payload
    }
  };
}

function shouldFallbackToCurl(error) {
  const code = (error && error.code) || (error && error.cause && error.cause.code) || "";
  const message = error && error.message ? error.message : String(error || "");
  return (
    code === "UNABLE_TO_VERIFY_LEAF_SIGNATURE" ||
    code === "SELF_SIGNED_CERT_IN_CHAIN" ||
    code === "CERT_HAS_EXPIRED" ||
    message.includes("UNABLE_TO_VERIFY_LEAF_SIGNATURE")
  );
}

async function executeWithCurl(url, method, headers, body, proxyConfig, enableProxy) {
  const bodyFilePath = join(tmpdir(), `custom-messaging-api-${crypto.randomUUID()}.xml`);

  const args = [
    "-sS",
    "--connect-timeout",
    "15",
    "--max-time",
    "45",
    "-X",
    method,
    url,
    "-o",
    "-",
    "-w",
    "\\n__CURL_STATUS__:%{http_code}"
  ];

  Object.keys(headers || {}).forEach((key) => {
    args.push("-H", `${key}: ${headers[key]}`);
  });

  if (body != null) {
    if (Buffer.isBuffer(body)) {
      await writeFile(bodyFilePath, body);
    } else {
      await writeFile(bodyFilePath, String(body), "utf8");
    }
    args.push("--data-binary", `@${bodyFilePath}`);
  }

  if (body != null) {
    args.push("--header", "Expect:");
  }

  const proxyUrl = enableProxy === false ? null : buildProxyUrl(proxyConfig);
  if (proxyUrl) {
    try {
      const parsedProxy = new URL(proxyUrl);
      const proxyHost = `${parsedProxy.hostname}${parsedProxy.port ? `:${parsedProxy.port}` : ""}`;
      args.push("--proxy", `${parsedProxy.protocol}//${proxyHost}`);

      if (parsedProxy.username) {
        const proxyUser = decodeURIComponent(parsedProxy.username);
        const proxyPass = decodeURIComponent(parsedProxy.password || "");
        args.push("--proxy-user", `${proxyUser}:${proxyPass}`);
      }
    } catch (_err) {
      // Fall back to raw proxy value if URL parsing fails.
      args.push("--proxy", proxyUrl);
    }
  }

  let result;
  try {
    result = await execFileAsync("curl.exe", args, {
      maxBuffer: 10 * 1024 * 1024,
      timeout: 50000,
      windowsHide: true
    });
  } catch (error) {
    const stderr = error && error.stderr ? String(error.stderr).trim() : "";
    const curlCode = error && typeof error.code !== "undefined" ? String(error.code) : "unknown";
    const signal = error && error.signal ? String(error.signal) : "";
    const timedOut = error && error.killed ? " timed_out=true" : "";
    throw new Error(
      `curl transport failed (code=${curlCode}${signal ? ` signal=${signal}` : ""}${timedOut})${stderr ? `: ${stderr}` : ""}`
    );
  } finally {
    if (body != null) {
      try {
        await unlink(bodyFilePath);
      } catch (_err) {
        // Best-effort cleanup for temp request body file.
      }
    }
  }

  const stdout = result && result.stdout ? result.stdout : "";
  const marker = "\n__CURL_STATUS__:";
  const markerIdx = stdout.lastIndexOf(marker);

  if (markerIdx < 0) {
    throw new Error("curl output missing status marker");
  }

  const bodyText = stdout.slice(0, markerIdx);
  const statusText = stdout.slice(markerIdx + marker.length).trim();
  const status = Number.parseInt(statusText, 10);

  if (!Number.isFinite(status)) {
    throw new Error(`curl returned invalid HTTP status: ${statusText}`);
  }

  return {
    status,
    statusText: "",
    ok: status >= 200 && status < 300,
    bodyText,
    headersObj: {},
    transport: "curl"
  };
}

async function runExternalRequestJob(jobId, requestConfig) {
  const job = jobs.get(jobId);
  if (!job) {
    logError("job.start.missing", { jobId });
    return;
  }

  job.state = "running";
  jobs.set(jobId, job);

  const startedAtMs = Date.now();
  const method = requestConfig.method || "POST";
  const requestHeaders = requestConfig.headers || {};
  // "base64" body only survives the JSON messaging hop as text; decode it
  // back to raw bytes here so binary uploads (e.g. Test Upload File) reach
  // the target as an actual file instead of base64 text.
  const requestBody =
    requestConfig.bodyEncoding === "base64" && typeof requestConfig.body === "string"
      ? Buffer.from(requestConfig.body, "base64")
      : requestConfig.body;
  const proxyConfig = requestConfig.proxy || null;
  const enableProxy = requestConfig.enableProxy !== false;
  let requestDispatcher = null;

  const requestBodyLength = Buffer.isBuffer(requestBody)
    ? requestBody.length
    : requestBody
      ? String(requestBody).length
      : 0;

  logInfo("job.fetch.request", {
    jobId,
    url: requestConfig.url,
    method,
    headers: requestHeaders,
    body: Buffer.isBuffer(requestBody) ? `<binary ${requestBodyLength} bytes>` : requestBody,
    bodyLength: requestBodyLength,
    bodyEncoding: requestConfig.bodyEncoding || null,
    enableProxy,
    proxy: redactProxyConfig(proxyConfig)
  });

  logInfo("job.start", {
    jobId,
    url: requestConfig.url,
    method,
    headers: redactHeaders(requestConfig.headers),
    bodyLength: requestBodyLength
  });

  try {
    const fetchOptions = {
      method,
      headers: requestHeaders,
      body: requestBody
    };

    const requestProxyUrl = enableProxy ? buildProxyUrl(proxyConfig) : null;
    if (requestProxyUrl) {
      requestDispatcher = proxyAgent(requestProxyUrl);
      fetchOptions.dispatcher = requestDispatcher;
      logInfo("job.fetch.proxy_applied", {
        jobId,
        proxyHost: new URL(requestProxyUrl).host,
        source: "request.proxy"
      });
    } else if (!enableProxy) {
      requestDispatcher = directAgent();
      fetchOptions.dispatcher = requestDispatcher;
      logInfo("job.fetch.proxy_disabled", {
        jobId,
        source: "request.enableProxy=false"
      });
    }

    let response;
    for (let attempt = 1; ; attempt += 1) {
      try {
        response = await undiciFetch(requestConfig.url, fetchOptions);
        break;
      } catch (error) {
        if (attempt >= CONNECT_ATTEMPTS || !isConnectTimeout(error)) {
          throw error;
        }
        logInfo("job.fetch.connect_retry", { jobId, url: requestConfig.url, attempt, connectTimeoutMs: CONNECT_TIMEOUT_MS });
      }
    }
    let bodyText = await response.text();
    let contentType = (response.headers.get("content-type") || "").toLowerCase();
    let headersObj = {};
    response.headers.forEach((value, key) => {
      headersObj[key] = value;
    });
    let usedTransport = "undici";

    var parsedBody = bodyText;
    if (contentType.includes("application/json")) {
      try {
        parsedBody = JSON.parse(bodyText);
      } catch (_err) {
        parsedBody = bodyText;
      }
    }

    const durationMs = Date.now() - startedAtMs;
    logInfo("job.fetch.response", {
      jobId,
      url: requestConfig.url,
      method,
      durationMs,
      transport: usedTransport,
      status: response.status,
      statusText: response.statusText,
      ok: response.ok,
      headers: headersObj,
      body: bodyText,
      parsedBody
    });
    logResponseBody("job.fetch.response_body", {
      jobId,
      url: requestConfig.url,
      method,
      transport: usedTransport,
      status: response.status,
      contentType,
      body: bodyText
    });

    // Match the real getJobResult payload style provided by the user.
    // Top-level always reports transport success for job retrieval, while
    // downstream HTTP status can be carried in body.statusCode when relevant.
    var normalizedBody = {
      statusCode: response.status,
      body: JSON.stringify(parsedBody !== null && parsedBody !== undefined ? parsedBody : bodyText)
    };

    job.state = response.ok ? "completed" : "failed";
    job.result = {
      body: JSON.stringify(normalizedBody),
      ok: response.ok,
      status: response.status,
      type: "text"
    };
    job.raw = {
      statusCode: response.status,
      statusText: response.statusText,
      headers: headersObj,
      body: bodyText
    };
    job.error = null;

    if (response.ok) {
      logInfo("job.completed.success", {
        jobId,
        durationMs,
        downstreamStatus: response.status,
        downstreamStatusText: response.statusText
      });
    } else {
      logError("job.completed.downstream_failure", {
        jobId,
        durationMs,
        downstreamStatus: response.status,
        downstreamStatusText: response.statusText,
        responseBody: bodyText
      });
    }
  } catch (error) {
    if (shouldFallbackToCurl(error)) {
      try {
        logInfo("job.fetch.fallback_curl_start", {
          jobId,
          reason: (error && error.cause && error.cause.code) || error.code || error.message || "tls-failure"
        });

        const curlResult = await executeWithCurl(
          requestConfig.url,
          method,
          requestHeaders,
          requestBody,
          proxyConfig,
          enableProxy
        );

        let parsedBody = curlResult.bodyText;
        try {
          parsedBody = JSON.parse(curlResult.bodyText);
        } catch (_err) {
          parsedBody = curlResult.bodyText;
        }

        const durationMs = Date.now() - startedAtMs;
        logInfo("job.fetch.response", {
          jobId,
          url: requestConfig.url,
          method,
          durationMs,
          transport: "curl",
          status: curlResult.status,
          statusText: curlResult.statusText,
          ok: curlResult.ok,
          headers: curlResult.headersObj,
          body: curlResult.bodyText,
          parsedBody
        });
        logResponseBody("job.fetch.response_body", {
          jobId,
          url: requestConfig.url,
          method,
          transport: "curl",
          status: curlResult.status,
          contentType: curlResult.headersObj["content-type"] || null,
          body: curlResult.bodyText
        });

        var normalizedBody = {
          statusCode: curlResult.status,
          body: JSON.stringify(parsedBody !== null && parsedBody !== undefined ? parsedBody : curlResult.bodyText)
        };

        job.state = curlResult.ok ? "completed" : "failed";
        job.result = {
          body: JSON.stringify(normalizedBody),
          ok: curlResult.ok,
          status: curlResult.status,
          type: "text"
        };
        job.raw = {
          statusCode: curlResult.status,
          statusText: curlResult.statusText,
          headers: curlResult.headersObj,
          body: curlResult.bodyText,
          transport: "curl"
        };
        job.error = null;

        if (curlResult.ok) {
          logInfo("job.completed.success", {
            jobId,
            durationMs,
            transport: "curl",
            downstreamStatus: curlResult.status,
            downstreamStatusText: curlResult.statusText
          });
        } else {
          logError("job.completed.downstream_failure", {
            jobId,
            durationMs,
            transport: "curl",
            downstreamStatus: curlResult.status,
            downstreamStatusText: curlResult.statusText,
            responseBody: curlResult.bodyText
          });
        }

        jobs.set(jobId, job);
        return;
      } catch (curlError) {
        logError("job.fetch.fallback_curl_failed", {
          jobId,
          message: curlError && curlError.message ? curlError.message : String(curlError)
        });
      }
    }

    const errorMessage = error && error.message ? error.message : String(error);
    const details = extractFetchErrorDetails(error);
    const durationMs = Date.now() - startedAtMs;

    job.state = "failed";
    job.result = {
      body: JSON.stringify({
        statusCode: 500,
        body: errorMessage
      }),
      ok: false,
      status: 500,
      type: "text"
    };
    job.raw = null;
    job.error = errorMessage;

    logError("job.completed.exception", {
      jobId,
      url: requestConfig.url,
      method,
      requestHeaders,
      requestBody: Buffer.isBuffer(requestBody) ? `<binary ${requestBodyLength} bytes>` : requestBody,
      enableProxy,
      proxy: redactProxyConfig(proxyConfig),
      durationMs,
      ...details
    });
  } finally {
    if (requestDispatcher && typeof requestDispatcher.close === "function") {
      try {
        await requestDispatcher.close();
      } catch (_err) {
        // Ignore close errors for short-lived per-request dispatchers.
      }
    }
  }

  jobs.set(jobId, job);
}

app.get("/health", (_req, res) => {
  res.json({ ok: true, service: "custom-messaging-api", port: PORT });
});

app.post("/message", async (req, res) => {
  const message = req.body || {};
  const type = message.type;
  const data = message.data;

  logInfo("message.received", {
    type,
    messageId: typeof message.id === "number" ? message.id : null
  });

  try {
    switch (type) {
      case MessageTypes.INIT:
        res.json(
          buildResponse(message, true, {
            lastJob: lastJobId,
            observable: null,
            isLogoutable: true,
            service: data && data.service ? data.service : "printer"
          })
        );
        return;

      case MessageTypes.GET_APP_SETTINGS:
        res.json(
          buildResponse(message, true, {
            provider: "Salesforce",
            environment: "dev",
            apiBase: `http://localhost:${PORT}`
          })
        );
        return;

      case MessageTypes.GET_LOGGEDIN_USER:
        res.json(
          buildResponse(message, true, {
            // All from BOOMI_VALIDATE_USER_ID; the account id is derived from
            // it, never a hardcoded string here.
            id: BOOMI_VALIDATE_USER_ID,
            firstName: BOOMI_VALIDATE_USER_ID,
            mail: BOOMI_VALIDATE_USER_ID
          })
        );
        return;

      case MessageTypes.GET_LAST_JOB:
        res.json(buildResponse(message, true, { jobId: lastJobId }));
        return;

      case MessageTypes.GET_JOB_RESULT: {
        const jobId = data && data.jobId;
        const job = jobId ? jobs.get(jobId) : null;

        if (!job) {
          res.json(buildResponse(message, false, { message: "job-not-found", jobId }));
          return;
        }

        if (job.state === "scheduled" || job.state === "running") {
          logInfo("job.result.pending", { jobId, state: job.state });
          res.json(
            buildResponse(message, true, {
              body: {
                jobId,
                state: job.state
              },
              ok: true,
              status: 102,
              type: "text"
            })
          );
          return;
        }

        logInfo("job.result.final", {
          jobId,
          state: job.state,
          hasError: !!job.error
        });
        res.json(buildResponse(message, true, job.result));
        return;
      }

      case MessageTypes.EXECUTE_FLOW: {
        const directRequestConfig =
          data && data.body && data.body.request
            ? data.body.request
            : null;

        const flowSendConfig =
          data &&
          data.name === "exec_flow" &&
          data.body &&
          data.body.parameters &&
          data.body.parameters.send
            ? data.body.parameters.send
            : null;

        const requestConfig = flowSendConfig
          ? {
              url: flowSendConfig.url,
              method: flowSendConfig.method || "POST",
              headers: {
                ...(flowSendConfig.headers || {}),
                ...(flowSendConfig.contentType
                  ? { "content-type": flowSendConfig.contentType }
                  : {})
              },
              body: flowSendConfig.body,
              bodyEncoding: flowSendConfig.bodyEncoding || null,
              enableProxy: flowSendConfig.enableProxy,
              proxy: flowSendConfig.proxy || null
            }
          : directRequestConfig;

        if (!requestConfig || !requestConfig.url) {
          res.json(
            buildResponse(message, false, {
              message: "invalid-request",
              details:
                "execute-flow requires body.request.url or exec_flow body.parameters.send.url"
            })
          );
          return;
        }

        const jobId = crypto.randomUUID();
        lastJobId = jobId;
        jobs.set(jobId, {
          state: "scheduled",
          request: requestConfig,
          result: null,
          raw: null,
          error: null,
          createdAt: new Date().toISOString()
        });

        logInfo("job.scheduled", {
          jobId,
          flowName: data && data.name ? data.name : null,
          url: requestConfig.url,
          method: requestConfig.method || "POST",
          headers: redactHeaders(requestConfig.headers),
          bodyLength: requestConfig.body ? String(requestConfig.body).length : 0
        });

        setTimeout(() => {
          runExternalRequestJob(jobId, requestConfig);
        }, 100);

        res.json(
          buildResponse(message, true, {
            jobId,
            status: "scheduled",
            flowName: data && data.name ? data.name : null
          })
        );
        return;
      }

      default:
        res.json(
          buildResponse(message, false, {
            message: "unsupported-message-type",
            type
          })
        );
    }
  } catch (error) {
    res.json(
      buildResponse(message, false, {
        message: "internal-error",
        error: error && error.message ? error.message : String(error)
      })
    );
  }
});

app.listen(PORT, () => {
  configureFetchProxyFromEnv();

  logInfo("server.started", { url: `http://localhost:${PORT}` });
});
