"use strict";
// Upload and download the customer template in the private S3 bucket.
// Credentials come from the usual AWS places (environment, ~/.aws profile,
// SSO); this tool never stores or asks for AWS keys.

const { DEFAULT_TEMPLATE_STORE } = require("./config");

function client(store) {
  const { S3Client } = require("@aws-sdk/client-s3");
  const { fromNodeProviderChain } = require("@aws-sdk/credential-providers");
  return new S3Client({
    region: store.region || DEFAULT_TEMPLATE_STORE.region,
    credentials: fromNodeProviderChain(store.profile ? { profile: store.profile } : {})
  });
}

const resolveStore = (store = {}) => ({
  bucket: store.bucket || DEFAULT_TEMPLATE_STORE.bucket,
  region: store.region || DEFAULT_TEMPLATE_STORE.region,
  key: store.key || DEFAULT_TEMPLATE_STORE.key,
  profile: store.profile || ""
});

// Turns SDK errors into something a person can act on.
function explain(error, store) {
  const name = error && (error.name || error.Code);
  if (name === "CredentialsProviderError" || /Could not load credentials/i.test(error.message || "")) {
    return new Error(`No AWS sign-in found${store.profile ? ` for profile "${store.profile}"` : ""}. Run "aws configure" (or "aws sso login") on this machine, then try again.`);
  }
  if (name === "AccessDenied" || name === "Forbidden" || (error.$metadata && error.$metadata.httpStatusCode === 403)) {
    return new Error(`AWS refused access to s3://${store.bucket}. Check that your AWS user may read and write that bucket.`);
  }
  if (name === "NoSuchBucket") {
    return new Error(`The bucket ${store.bucket} does not exist in ${store.region}.`);
  }
  return new Error(`S3: ${error.message || name}`);
}

async function templateInfo(storeInput) {
  const store = resolveStore(storeInput);
  const { HeadObjectCommand } = require("@aws-sdk/client-s3");
  try {
    const head = await client(store).send(new HeadObjectCommand({ Bucket: store.bucket, Key: store.key }));
    return {
      exists: true,
      lastModified: head.LastModified ? head.LastModified.toISOString() : null,
      bytes: head.ContentLength || 0,
      versionId: head.VersionId || null,
      files: Number((head.Metadata || {}).files) || null,
      sourceCommit: (head.Metadata || {})["source-commit"] || null,
      location: `s3://${store.bucket}/${store.key}`
    };
  } catch (error) {
    if (error.name === "NotFound" || (error.$metadata && error.$metadata.httpStatusCode === 404 && error.name !== "NoSuchBucket")) {
      return { exists: false, location: `s3://${store.bucket}/${store.key}` };
    }
    throw explain(error, store);
  }
}

async function uploadTemplate(storeInput, zip, info) {
  const store = resolveStore(storeInput);
  const { PutObjectCommand } = require("@aws-sdk/client-s3");
  try {
    const result = await client(store).send(
      new PutObjectCommand({
        Bucket: store.bucket,
        Key: store.key,
        Body: zip,
        ContentType: "application/zip",
        ServerSideEncryption: "AES256",
        Metadata: { files: String(info.files), "source-commit": String(info.sourceCommit || "unknown"), "created-at": info.createdAt }
      })
    );
    return { location: `s3://${store.bucket}/${store.key}`, versionId: result.VersionId || null };
  } catch (error) {
    throw explain(error, store);
  }
}

async function downloadTemplate(storeInput) {
  const store = resolveStore(storeInput);
  const { GetObjectCommand } = require("@aws-sdk/client-s3");
  try {
    const result = await client(store).send(new GetObjectCommand({ Bucket: store.bucket, Key: store.key }));
    const bytes = await result.Body.transformToByteArray();
    return { zip: Buffer.from(bytes), versionId: result.VersionId || null, lastModified: result.LastModified ? result.LastModified.toISOString() : null };
  } catch (error) {
    if (error.name === "NoSuchKey") {
      throw new Error(`There is no template in s3://${store.bucket} yet. Upload one first ("Update template from a folder").`);
    }
    throw explain(error, store);
  }
}

module.exports = { resolveStore, templateInfo, uploadTemplate, downloadTemplate };
