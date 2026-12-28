// Sending a request to Boomi through the device's messaging library,
// waiting for the job, and turning a failed reply into an error.
// The messaging client and the status reporter are set once by index.ts.

import { logError, logInfo, wait } from "./util";
import { CORPORATE_PROXY_URL } from "./constants";
import type { BoomiSendRequest, MessagingClient } from "./types";
import { extractJobBody, getDownstreamFailure, getPayloadRequestSection } from "./boomi-replies";

// The device's messaging client. index.ts sets it once the library has
// started; until then every request fails with a clear message.
let client: MessagingClient | null = null;

export function setMessagingClient(value: MessagingClient): void {
  client = value;
}

export function hasMessagingClient(): boolean {
  return !!client;
}

// How this module shows progress on the page. index.ts passes its setStatus,
// so nothing here touches the screen directly.
let setStatus: (value: unknown) => void = () => {};

export function setStatusReporter(reporter: (value: unknown) => void): void {
  setStatus = reporter;
}

export function getRuntimeHost(): string {
  const host = window.location && window.location.hostname ? window.location.hostname : "";
  if (host) {
    return host;
  }

  try {
    if (window.parent && window.parent !== window && window.parent.location) {
      return window.parent.location.hostname || "";
    }
  } catch (_err) {
    return "";
  }

  return "";
}

export const runtimeHost = getRuntimeHost();

export const isLocalDevHost = runtimeHost === "localhost" || runtimeHost === "127.0.0.1";

// api.boomi.com is reachable directly on some networks, but not on a
// corporate network that resets direct HTTPS. There, set
// VITE_CORPORATE_PROXY_URL in .env; unset means no proxy. Local dev only.
export function parseProxyUrl(value: string): {
  protocol: string;
  host: string;
  port: number;
  username: string;
  password: string;
} | null {
  if (!value) {
    return null;
  }
  try {
    const url = new URL(value);
    return {
      protocol: url.protocol.replace(/:$/, ""),
      host: url.hostname,
      port: Number(url.port) || (url.protocol === "https:" ? 443 : 80),
      username: decodeURIComponent(url.username),
      password: decodeURIComponent(url.password)
    };
  } catch (_error) {
    logError("proxy.invalid_url", { variable: "VITE_CORPORATE_PROXY_URL" });
    return null;
  }
}

export const proxyConfig = parseProxyUrl(CORPORATE_PROXY_URL);

export const enableProxy = isLocalDevHost && !!proxyConfig;

export function buildRequestProxy(
  config: typeof proxyConfig,
  proxyEnabled: boolean
): typeof proxyConfig {
  if (!config || !config.host) {
    return null;
  }

  if (proxyEnabled === false) {
    return null;
  }

  return {
    protocol: config.protocol,
    host: config.host,
    port: config.port,
    username: config.username,
    password: config.password
  };
}

export function buildBoomiFlowPayload(send: BoomiSendRequest): { name: string; body: Record<string, unknown> } {
  // Every request funnels through here, so applying the corporate proxy
  // once here (rather than per build*Request function) is what makes
  // useCorporateProxy actually affect all requests, not just the few that
  // happened to set enableProxy themselves.
  const requestEnableProxy = send.enableProxy !== undefined ? send.enableProxy : enableProxy;
  return {
    name: "exec_flow",
    body: {
      parameters: {
        send: {
          url: send.url,
          method: send.method,
          contentType: send.contentType,
          headers: send.headers,
          body: send.body,
          bodyEncoding: send.bodyEncoding || null,
          skipHttpError: send.skipHttpError !== false,
          outputBody: send.outputBody !== false,
          enableProxy: requestEnableProxy,
          proxy: send.proxy || buildRequestProxy(proxyConfig, requestEnableProxy)
        }
      },
      sync: true,
      validityPeriodSeconds: 3600,
      secret: null
    }
  };
}

export async function executeBoomiRequest(send: BoomiSendRequest, pendingMessage: string): Promise<unknown> {
  if (!client) {
    const message = isLocalDevHost
      ? "Messaging library is not initialized. Start custom-messaging-api, then reload."
      : "Messaging library is not initialized.";
    setStatus(message);
    logError("job.create.blocked", {
      reason: "client_not_initialized",
      mode: isLocalDevHost ? "local-dev" : "runtime"
    });
    throw new Error(message);
  }

  const payload = buildBoomiFlowPayload(send);
  const requestSection = getPayloadRequestSection(payload);

  logInfo("job.schedule.request", {
    flowName: payload.name,
    url: requestSection ? requestSection.url : null,
    method: requestSection ? requestSection.method : null,
    mode: "exec-flow-unified",
    enableProxy,
    runtimeHost
  });

  const scheduleRes: unknown = await client.executeFlow({ name: payload.name, body: payload.body });
  logInfo("job.schedule.response", scheduleRes);
  console.log("[custom-ui-dev] executeFlow response", scheduleRes);

  let jobResult: unknown;
  if (
    scheduleRes &&
    typeof scheduleRes === "object" &&
    typeof (scheduleRes as { jobId?: unknown }).jobId === "string"
  ) {
    // Empty pendingMessage means "don't touch the status bar" (used by
    // background loads like providers/environment) — setting it would
    // blank out "Ready." and leave the status pill empty.
    if (pendingMessage) {
      setStatus(pendingMessage);
    }
    jobResult = await pollJob((scheduleRes as { jobId: string }).jobId, send.waitSeconds || 30);
  } else {
    jobResult = scheduleRes;
  }

  console.log("[custom-ui-dev] job result response", jobResult);

  if (!jobResult || typeof jobResult !== "object" || typeof (jobResult as { status?: unknown }).status !== "number") {
    return jobResult;
  }

  const failure = getDownstreamFailure(jobResult);
  if (failure) {
    throw Object.assign(new Error(failure.message), {
      downstreamFailure: failure,
      jobResult
    });
  }

  return extractJobBody(jobResult);
}

// Same as executeBoomiRequest, but logs the exact url/method/body being
// sent, and re-logs them (tagged with stepLabel) if that specific request
// fails — for a multi-request chain, the generic final error alone doesn't
// say which step or payload caused it.
export async function executeBoomiRequestLogged(
  stepLabel: string,
  send: BoomiSendRequest,
  pendingMessage: string
): Promise<unknown> {
  logInfo(`request.${stepLabel}`, {
    url: send.url,
    method: send.method,
    contentType: send.contentType,
    body: send.body
  });

  try {
    return await executeBoomiRequest(send, pendingMessage);
  } catch (error: unknown) {
    logError(`request_failed.${stepLabel}`, {
      url: send.url,
      method: send.method,
      contentType: send.contentType,
      body: send.body,
      message: error instanceof Error ? error.message : String(error),
      downstreamFailure: (error as { downstreamFailure?: unknown } | null)?.downstreamFailure ?? null
    });
    throw error;
  }
}

export function pollJob(jobId: string, maxAttempts: number): Promise<unknown> {
  let attempts = 0;

  async function tick(): Promise<unknown> {
    attempts += 1;
    logInfo("job.poll", { jobId, attempt: attempts, maxAttempts });

    const job: unknown = await (client as MessagingClient).getJobResult({ jobId });
    const typedJob = job as { status?: number } | null;

    if (!typedJob || typeof typedJob.status !== "number") {
      throw new Error("Unexpected getJobResult response shape.");
    }

    // 102 means the job is still running — any other numeric status (200, 207 Multi-Status from bulk endpoints, 4xx/5xx,
    // ...) means the job finished. Whether that's a success or failure is
    // for getDownstreamFailure to decide from the embedded body, not this
    // poll loop — it should only ever reject on "never finished".
    if (typedJob.status === 102) {
      if (attempts >= maxAttempts) {
        throw new Error("Timed out waiting for scheduled job completion.");
      }

      logInfo("job.poll.pending", { jobId, attempt: attempts, status: typedJob.status });
      await wait(1000);
      return tick();
    }

    logInfo("job.poll.completed", { jobId, attempt: attempts, status: typedJob.status });
    return job;
  }

  return tick();
}
