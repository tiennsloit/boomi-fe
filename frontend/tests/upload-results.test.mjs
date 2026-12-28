// upload-results.ts: turning the reply to a test upload into one line for the user.
// The reply arrives wrapped in several layers and differs per provider, so
// each shape the code knows is pinned here.

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadApp } from "./helpers.mjs";

const { uploadResults } = loadApp();
const { describeUploadResult } = uploadResults;

// The messaging library's wrapper around a provider's reply.
const wire = (status, body) => ({ ok: status < 400, status, body: typeof body === "string" ? body : JSON.stringify(body) });

test("Salesforce success: the new record id is reported", () => {
  assert.deepEqual(describeUploadResult(wire(201, { id: "068xx0000001", success: true, errors: [] })), {
    ok: true,
    message: "Upload succeeded (Id: 068xx0000001)",
    id: "068xx0000001"
  });
  assert.deepEqual(describeUploadResult({ success: true }), { ok: true, message: "Upload succeeded.", id: undefined });
});

test("the reply is read through every wrapping layer", () => {
  const nested = { ok: true, status: 200, body: JSON.stringify({ statusCode: 201, body: JSON.stringify([{ id: "068A", success: true }]) }) };
  assert.equal(describeUploadResult(nested).id, "068A");
  assert.equal(describeUploadResult(JSON.stringify(nested)).id, "068A");
});

test("Salesforce error list: the first message is shown, with the HTTP status", () => {
  const result = describeUploadResult(wire(400, [{ message: "Required fields are missing: [ParentId]", errorCode: "REQUIRED_FIELD_MISSING" }]));
  assert.deepEqual(result, { ok: false, message: "Upload failed (HTTP 400): Required fields are missing: [ParentId]" });
});

test("Salesforce success:false uses the first entry of errors", () => {
  const result = describeUploadResult(wire(200, { success: false, errors: [{ message: "File too large" }, { message: "second" }] }));
  assert.equal(result.ok, false);
  assert.equal(result.message, "Upload failed (HTTP 200): File too large");
});

test("an expired Salesforce token gets its own message", () => {
  for (const body of [
    [{ message: "Session expired or invalid", errorCode: "INVALID_SESSION_ID" }],
    { message: "anything", errorCode: "INVALID_SESSION_ID" }
  ]) {
    const result = describeUploadResult(wire(401, body));
    assert.equal(result.ok, false);
    assert.match(result.message, /^Token rejected \(expired or invalid\)/);
  }
});

test("an endpoint whose process is not deployed is explained", () => {
  const result = describeUploadResult(wire(404, "Unknown operation for the given URL path"));
  assert.equal(result.ok, false);
  assert.match(result.message, /this endpoint is not live .* Its process is not deployed/);
});

test("a gateway timeout says the file may still have arrived", () => {
  for (const reply of [wire(502, "<html><title>502 Bad Gateway</title></html>"), wire(504, ""), wire(200, "503 Service Unavailable")]) {
    const result = describeUploadResult(reply);
    assert.equal(result.ok, false);
    assert.match(result.message, /^No answer from the Boomi process \(gateway 50[234]\)/);
    assert.match(result.message, /The file may still have arrived/);
  }
});

test("Microsoft Graph batch: the inner status decides, not the outer 200", () => {
  const encode = (value) => Buffer.from(JSON.stringify(value)).toString("base64");
  const good = wire(200, { responses: [{ status: 201, body: encode({ id: "item-1", webUrl: "https://contoso.sharepoint.com/file.pdf" }) }] });
  assert.deepEqual(describeUploadResult(good), { ok: true, message: "Upload succeeded: https://contoso.sharepoint.com/file.pdf", id: "item-1" });

  const named = wire(200, { responses: [{ status: 200, body: { id: "item-2", name: "file.pdf" } }] });
  assert.equal(describeUploadResult(named).message, "Upload succeeded: file.pdf");

  const bad = wire(200, { responses: [{ status: 403, body: encode({ error: { code: "accessDenied", message: "Access denied" } }) }] });
  assert.deepEqual(describeUploadResult(bad), { ok: false, message: "Upload failed (Graph HTTP 403): Access denied" });
});

test("Microsoft Graph batch: a failed inner request is a failure even when its body has an id", () => {
  const result = describeUploadResult(wire(200, { responses: [{ status: 500, body: { id: "item-1", name: "file.pdf" } }] }));
  assert.equal(result.ok, false);
  assert.match(result.message, /^Upload failed \(Graph HTTP 500\)/);
});

test("Microsoft error body: message and code are shown", () => {
  const result = describeUploadResult(wire(400, { error: { code: "0x80040217", message: "Entity does not exist" } }));
  assert.deepEqual(result, { ok: false, message: "Upload failed (HTTP 400): Entity does not exist (0x80040217)" });
});

test("Dataverse note created: the note id and file name are reported", () => {
  const result = describeUploadResult(wire(201, { annotationid: "note-1", filename: "scan.pdf" }));
  assert.deepEqual(result, { ok: true, message: "Upload succeeded: Note note-1 (scan.pdf)", id: "note-1" });
});

test("an unknown 2xx reply counts as accepted and is shown", () => {
  assert.deepEqual(describeUploadResult(wire(200, { anything: 1 })), { ok: true, message: 'Upload accepted (HTTP 200): {"anything":1}' });
});

test("an unknown reply with no status is not treated as success", () => {
  const result = describeUploadResult({ anything: 1 });
  assert.equal(result.ok, false);
  assert.match(result.message, /^Unrecognised reply/);
});

test("an HTML error page is reduced to its title", () => {
  const result = describeUploadResult(wire(500, "<html><head><title>Internal   Error</title></head><body><h1>long page</h1></body></html>"));
  assert.equal(result.message, "Upload failed (HTTP 500): Internal Error");
});

test("findQueryRecords digs the records out of a wrapped reply", () => {
  const records = [{ Title: "scan" }];
  assert.deepEqual(uploadResults.findQueryRecords({ records }), records);
  assert.deepEqual(uploadResults.findQueryRecords({ status: 200, body: JSON.stringify({ body: JSON.stringify({ records }) }) }), records);
  assert.deepEqual(uploadResults.findQueryRecords({ records: [] }), [], "found, but empty");
  assert.equal(uploadResults.findQueryRecords({ body: "not json" }), null);
  assert.equal(uploadResults.findQueryRecords({ error: "x" }), null);
  assert.equal(uploadResults.findQueryRecords(null), null);
});

test("the verify query depends on the kind of record", () => {
  const [files, attachments] = uploadResults.UPLOAD_VERIFY_QUERIES;
  assert.equal(files.prefix, "068");
  assert.match(files.soql("068A"), /FROM ContentVersion WHERE Id = '068A'$/);
  assert.equal(attachments.prefix, "00P");
  assert.match(attachments.soql("00PA"), /FROM Attachment WHERE Id = '00PA'$/);
});

test("describeVerifiedUpload describes a File", () => {
  const text = uploadResults.describeVerifiedUpload({
    Title: "scan",
    FileExtension: "pdf",
    ContentSize: 1234,
    FirstPublishLocation: { Name: "Acme Ltd" },
    CreatedBy: { Name: "Alice" }
  });
  assert.equal(text, "Found in Salesforce: scan.pdf, 1234 bytes, on Acme Ltd, uploaded by Alice.");
});

test("describeVerifiedUpload describes an Attachment, and copes with an empty row", () => {
  assert.equal(
    uploadResults.describeVerifiedUpload({ Name: "scan.pdf", BodyLength: 99, Parent: { Name: "Case 1" } }),
    "Found in Salesforce: scan.pdf, 99 bytes, on Case 1."
  );
  assert.equal(uploadResults.describeVerifiedUpload({}), "Found in Salesforce: (untitled).");
});

test("describeGatewayUploadError recognises a gateway timeout by status or by text", () => {
  const timeout = /^The gateway gave up waiting/;
  assert.match(uploadResults.describeGatewayUploadError({ message: "x", downstreamFailure: { statusCode: 502 } }), timeout);
  assert.match(uploadResults.describeGatewayUploadError(new Error("502 Bad Gateway")), timeout);
  assert.match(uploadResults.describeGatewayUploadError(new Error("Timed out waiting for scheduled job completion.")), timeout);
  assert.equal(uploadResults.describeGatewayUploadError(new Error("Forbidden")), "Upload failed. Check browser console for details.");
});

test("readFileAsBase64 returns the file's bytes without the data: prefix", async () => {
  const original = globalThis.FileReader;
  globalThis.FileReader = class {
    readAsDataURL(file) {
      this.result = file.fail ? null : "data:application/pdf;base64,QUJD";
      this.error = file.fail ? new Error("disk error") : null;
      setImmediate(() => (file.fail ? this.onerror() : this.onload()));
    }
  };
  try {
    assert.equal(await uploadResults.readFileAsBase64({ name: "scan.pdf" }), "QUJD");
    await assert.rejects(uploadResults.readFileAsBase64({ name: "scan.pdf", fail: true }), /disk error/);
  } finally {
    globalThis.FileReader = original;
  }
});
