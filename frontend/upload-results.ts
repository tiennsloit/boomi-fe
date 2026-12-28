// Test upload: reading the result and describing it for the user.
// No screen code and no shared state. Moved out of index.ts unchanged.

// "Test Upload File" posts the picked file straight at an API URL. Which
// X-WSS-* headers it needs (fileName, id, or anything else) is discovered
// per-connection from the process's own Groovy script — see
// extractDynamicHeaderNames — so nothing is hardcoded here.
export const TEST_UPLOAD_CONTENT_TYPE = "application/pdf";

// Salesforce's ContentVersion insert returns {id, success, errors} on
// success, or an error array/object on failure — read the response instead
// of dumping raw JSON at the user.
export function describeUploadResult(result: unknown): { ok: boolean; message: string; id?: string } {
  // The messaging library wraps every reply as {ok, status, body}, and the
  // body can itself be a JSON string holding {statusCode, body}. Peel the
  // layers off to reach Salesforce's (or the gateway's) own reply.
  let value: unknown = result;
  let status: number | null = null;
  let wireOk: boolean | null = null;
  for (let depth = 0; depth < 6; depth += 1) {
    if (typeof value === "string") {
      try {
        value = JSON.parse(value);
        continue;
      } catch {
        break;
      }
    }
    if (Array.isArray(value)) {
      value = value[0];
      continue;
    }
    if (value && typeof value === "object" && "body" in (value as object)) {
      const layer = value as { ok?: unknown; status?: unknown; statusCode?: unknown; body?: unknown };
      if (typeof layer.ok === "boolean" && wireOk === null) {
        wireOk = layer.ok;
      }
      const code = typeof layer.status === "number" ? layer.status : typeof layer.statusCode === "number" ? layer.statusCode : null;
      if (code !== null && status === null) {
        status = code;
      }
      value = layer.body;
      continue;
    }
    break;
  }

  const snippet = (() => {
    const text = typeof value === "string" ? value : JSON.stringify(value ?? "");
    const title = /<title>([^<]*)<\/title>/i.exec(text);
    return (title ? title[1] : text.replace(/<[^>]*>/g, " ")).replace(/\s+/g, " ").trim().slice(0, 300);
  })();
  const statusText = status !== null ? ` (HTTP ${status})` : "";

  // The gateway's answer for a route whose process is not deployed (or an
  // API Service not redeployed since the route was added): the endpoint is
  // listed, but nothing runs behind it.
  if (/Unknown operation for the given URL path/i.test(snippet)) {
    return {
      ok: false,
      message:
        "Upload failed: this endpoint is not live (gateway 404, unknown operation). Its process is not deployed. " +
        "Deploy it in Boomi (it needs a free Standard connector license), or redeploy the API Service if the route is new, then try again."
    };
  }

  // The gateway's own error page (e.g. "502 Bad Gateway"): it stopped
  // waiting for the process, or the process failed without an answer. The
  // process may still have finished, so check before uploading again.
  const gatewayCode = /^(502|503|504)\b/.exec(snippet)?.[1] || (status !== null && [502, 503, 504].includes(status) ? String(status) : "");
  if (gatewayCode) {
    return {
      ok: false,
      message:
        `No answer from the Boomi process (gateway ${gatewayCode}): it ran past the gateway's time limit or failed. ` +
        "The file may still have arrived: check the record (Dynamics: its Timeline; Salesforce: Files) before uploading again. " +
        "Boomi → Manage → Process Reporting shows this run and its error."
    };
  }

  // Microsoft Graph JSON batch (Dynamics 365 Graph template): the outer
  // reply is 200 even when the upload inside it failed, so its own status
  // is what counts.
  const batch = value && typeof value === "object" ? (value as { responses?: unknown }).responses : null;
  if (Array.isArray(batch) && batch.length) {
    const inner = (batch[0] || {}) as { status?: unknown; body?: unknown };
    const innerStatus = typeof inner.status === "number" ? inner.status : 0;
    // Graph returns the inner body base64-encoded when the request it
    // answers had a base64 body (the upload does), so decode it first.
    let rawBody: unknown = inner.body;
    if (typeof rawBody === "string") {
      try {
        rawBody = JSON.parse(new TextDecoder().decode(Uint8Array.from(atob(rawBody), (c) => c.charCodeAt(0))));
      } catch {
        // not base64 JSON; keep the text
      }
    }
    const innerBody = (rawBody && typeof rawBody === "object" ? rawBody : {}) as {
      id?: unknown;
      name?: unknown;
      webUrl?: unknown;
      error?: { code?: unknown; message?: unknown };
    };
    if (innerStatus >= 200 && innerStatus < 300 && typeof innerBody.id === "string") {
      const where = typeof innerBody.webUrl === "string" ? innerBody.webUrl : typeof innerBody.name === "string" ? innerBody.name : innerBody.id;
      return { ok: true, message: `Upload succeeded: ${where}`, id: innerBody.id };
    }
    const graphError = innerBody.error && typeof innerBody.error.message === "string" ? innerBody.error.message : JSON.stringify(rawBody ?? "").slice(0, 300);
    return { ok: false, message: `Upload failed (Graph HTTP ${innerStatus || "?"}): ${graphError}` };
  }

  // Microsoft error body (Graph or Dataverse): {"error":{"code","message"}}.
  const msError = value && typeof value === "object" ? (value as { error?: unknown }).error : null;
  if (msError && typeof msError === "object" && typeof (msError as { message?: unknown }).message === "string") {
    const code = (msError as { code?: unknown }).code;
    return {
      ok: false,
      message: `Upload failed${statusText}: ${(msError as { message: string }).message}${typeof code === "string" && code ? ` (${code})` : ""}`
    };
  }

  // Dataverse Note created (Dynamics 365 Dataverse template).
  const annotationId = value && typeof value === "object" ? (value as { annotationid?: unknown }).annotationid : null;
  if (typeof annotationId === "string" && annotationId) {
    const fileName = (value as { filename?: unknown }).filename;
    return {
      ok: true,
      message: `Upload succeeded: Note ${annotationId}${typeof fileName === "string" ? ` (${fileName})` : ""}`,
      id: annotationId
    };
  }

  const typed = (value && typeof value === "object" ? value : {}) as {
    success?: unknown;
    id?: unknown;
    message?: unknown;
    errorCode?: unknown;
    errors?: unknown;
  };

  if (wireOk === false || (status !== null && status >= 400) || typed.success === false || (typeof typed.message === "string" && typeof typed.errorCode === "string")) {
    const errors = Array.isArray(typed.errors) ? typed.errors : [];
    const firstErrorMessage = errors
      .map((entry) => (entry && typeof entry === "object" ? (entry as { message?: unknown }).message : entry))
      .find((entry): entry is string => typeof entry === "string");
    const message = firstErrorMessage || (typeof typed.message === "string" ? typed.message : null) || snippet;
    if (/session expired or invalid/i.test(message) || typed.errorCode === "INVALID_SESSION_ID") {
      return {
        ok: false,
        message: "Token rejected (expired or invalid): Salesforce refused the access token. See the token status above for where to regenerate it."
      };
    }
    return { ok: false, message: `Upload failed${statusText}${message ? `: ${message}` : "."}` };
  }

  if (typed.success === true) {
    return {
      ok: true,
      message: typeof typed.id === "string" ? `Upload succeeded (Id: ${typed.id})` : "Upload succeeded.",
      id: typeof typed.id === "string" ? typed.id : undefined
    };
  }

  // No error and no Salesforce success record: only a 2xx status counts as
  // success, and the reply is shown so it can be checked.
  if (status !== null && status >= 200 && status < 300) {
    return { ok: true, message: `Upload accepted${statusText}${snippet ? `: ${snippet}` : "."}` };
  }
  return { ok: false, message: `Unrecognised reply${statusText}${snippet ? `: ${snippet}` : "."}` };
}

// What Verify asks Salesforce for, by the kind of record the upload made:
// ContentVersion ids start 068 (Files), Attachment ids 00P (Notes &
// Attachments).
export const UPLOAD_VERIFY_QUERIES: Array<{ prefix: string; soql: (id: string) => string }> = [
  {
    prefix: "068",
    soql: (id) =>
      "SELECT Title, FileExtension, ContentSize, FirstPublishLocation.Name, CreatedBy.Name, CreatedDate " +
      `FROM ContentVersion WHERE Id = '${id}'`
  },
  {
    prefix: "00P",
    soql: (id) => `SELECT Name, BodyLength, Parent.Name, CreatedBy.Name, CreatedDate FROM Attachment WHERE Id = '${id}'`
  }
];

// Finds the first "records" array in a reply, under however many
// {body}/JSON-string layers the messaging library wrapped it in.
export function findQueryRecords(value: unknown, depth = 0): Array<Record<string, unknown>> | null {
  if (depth > 6 || value === null || value === undefined) {
    return null;
  }
  if (typeof value === "string") {
    try {
      return findQueryRecords(JSON.parse(value), depth + 1);
    } catch {
      return null;
    }
  }
  if (typeof value !== "object") {
    return null;
  }
  const record = value as { records?: unknown; body?: unknown };
  if (Array.isArray(record.records)) {
    return record.records as Array<Record<string, unknown>>;
  }
  return "body" in record ? findQueryRecords(record.body, depth + 1) : null;
}

export function describeVerifiedUpload(row: Record<string, unknown>): string {
  const text = (value: unknown): string => (typeof value === "string" || typeof value === "number" ? String(value) : "");
  const nameOf = (value: unknown): string =>
    value && typeof value === "object" ? text((value as { Name?: unknown }).Name) : "";
  const title = text(row.Title) ? `${text(row.Title)}${text(row.FileExtension) ? `.${text(row.FileExtension)}` : ""}` : text(row.Name);
  const size = text(row.ContentSize) || text(row.BodyLength);
  const parent = nameOf(row.FirstPublishLocation) || nameOf(row.Parent);
  const createdBy = nameOf(row.CreatedBy);
  const createdDate = text(row.CreatedDate);
  return [
    `Found in Salesforce: ${title || "(untitled)"}`,
    size ? `${size} bytes` : "",
    parent ? `on ${parent}` : "",
    createdBy ? `uploaded by ${createdBy}` : "",
    createdDate ? new Date(createdDate).toLocaleString() : ""
  ]
    .filter(Boolean)
    .join(", ") + ".";
}

// The gateway takes the file as the raw request body. base64 is only how the
// bytes survive the JSON messaging hop; the runtime decodes before sending.
export function readFileAsBase64(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();

    reader.onload = () => {
      const result = typeof reader.result === "string" ? reader.result : "";
      const commaIdx = result.indexOf(",");
      resolve(commaIdx >= 0 ? result.slice(commaIdx + 1) : result);
    };
    reader.onerror = () => {
      reject(reader.error || new Error(`Could not read ${file.name}.`));
    };

    reader.readAsDataURL(file);
  });
}

// The gateway answers 502 after about 30 s, and a process that starts cold can
// need longer than that. The process still runs to the end, so a gateway
// timeout is not proof the upload failed.
export function describeGatewayUploadError(error: unknown): string {
  const typed = error as { message?: string; downstreamFailure?: { statusCode?: number } } | null;
  const status = typed && typed.downstreamFailure ? typed.downstreamFailure.statusCode : undefined;
  const text = typed && typed.message ? typed.message : String(error);

  if (status === 502 || status === 503 || status === 504 || /\b50[234]\b|bad gateway|time-?d? ?out/i.test(text)) {
    return "The gateway gave up waiting before the Boomi process answered. The process may still have finished: check the file in the provider (for Salesforce, Files on the record) before uploading again.";
  }

  return "Upload failed. Check browser console for details.";
}
