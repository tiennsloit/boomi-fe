// The master Boomi account: where each customer account's record is kept
// (folders named <env>-<accountId>-enc.<encrypted token>, see record-crypto.ts).
// No screen code. Moved out of index.ts unchanged.

import {
  BOOMI_MASTER_ACCOUNT_ID,
  BOOMI_MASTER_API_TOKEN,
  BOOMI_MASTER_USER_EMAIL,
  RECORD_ENCRYPTION_KEY
} from "./constants";
import { BOOMI_LIVE_API_ROOT, getBoomiAccountId } from "./boomi-requests";
import type { BoomiSendRequest, MasterAccountRecord } from "./types";
import { executeBoomiRequestLogged } from "./boomi-api";
import {
  collectLiveFolders,
  describeBoomiError,
  extractFolderId,
  requireQueryResult
} from "./boomi-replies";
import { deepParse, logError, logInfo } from "./util";
import { decryptToken, encryptToken, isEncryptedToken } from "./record-crypto";

// Master account records: "Customer Accounts/<accountId>/<accountId>-<apiToken>"
// holds one child folder named after the admin email, since the platform API
// needs both the email and the token to authenticate.
export const BOOMI_MASTER_LIVE_AUTH_HEADER = `Basic ${btoa(`${BOOMI_MASTER_USER_EMAIL}:${BOOMI_MASTER_API_TOKEN}`)}`;

export const ENVIRONMENT_TYPES: Array<{ classification: string; label: string }> = [
  { classification: "TEST", label: "Test" },
  { classification: "PROD", label: "Production" }
];

// Record folders are named "<classification>-<accountId>-<apiToken>", e.g.
// "TEST-acme-ABC123-<token>", so each environment keeps its own token.
// Without a classification this is the legacy "<accountId>-" prefix that
// records saved before the environment was added still carry.
export function getMasterFolderPrefix(classification?: string, accountId: string = getBoomiAccountId()): string {
  return classification ? `${classification}-${accountId}-` : `${accountId}-`;
}

export function buildMasterFolderRequest(path: "query" | "create", body: unknown): BoomiSendRequest {
  return {
    url: `${BOOMI_LIVE_API_ROOT}/${BOOMI_MASTER_ACCOUNT_ID}/Folder${path === "query" ? "/query" : ""}`,
    method: "POST",
    contentType: "application/json",
    headers: { Authorization: BOOMI_MASTER_LIVE_AUTH_HEADER, Accept: "application/json" },
    body: JSON.stringify(body),
    skipHttpError: true,
    outputBody: true
  };
}

// Folder update (POST Folder/<id>, the same form as the other updates here)
// renames in place: the record keeps its id and its admin email folder.
export function buildMasterFolderUpdateRequest(folderId: string, body: Record<string, unknown>): BoomiSendRequest {
  return {
    url: `${BOOMI_LIVE_API_ROOT}/${BOOMI_MASTER_ACCOUNT_ID}/Folder/${encodeURIComponent(folderId)}`,
    method: "POST",
    contentType: "application/json",
    headers: { Authorization: BOOMI_MASTER_LIVE_AUTH_HEADER, Accept: "application/json" },
    body: JSON.stringify({ id: folderId, ...body }),
    skipHttpError: true,
    outputBody: true
  };
}

export async function renameMasterFolder(folderId: string, name: string, parentId: string, stepLabel: string): Promise<void> {
  const result: unknown = await executeBoomiRequestLogged(
    `account-setup.${stepLabel}-rename`,
    buildMasterFolderUpdateRequest(folderId, { name, parentId }),
    ""
  );
  const parsed = deepParse(result) as Record<string, unknown> | null;
  if (!parsed || typeof parsed !== "object" || parsed.name !== name) {
    const text = typeof result === "string" ? result : JSON.stringify(result);
    throw new Error(`Boomi did not rename the master account folder: ${String(text).slice(0, 200)}`);
  }
}

// Master account records live under "Customer Accounts/<accountId>/": the
// folder "<classification>-<accountId>-<apiToken>" there holds the admin
// email folder.
export const MASTER_CUSTOMER_ACCOUNTS_FOLDER = "Customer Accounts";

export async function queryMasterFolders(stepLabel: string, expression: unknown): Promise<Array<{ id: string; name: string }>> {
  const queryResult = await executeBoomiRequestLogged(
    `account-setup.${stepLabel}-query`,
    buildMasterFolderRequest("query", { QueryFilter: { expression } }),
    ""
  );
  return collectLiveFolders(requireQueryResult(queryResult, "the setup records in the master account"));
}

export async function queryMasterChildFolder(name: string, parentId: string, stepLabel: string): Promise<string | null> {
  const folders = await queryMasterFolders(stepLabel, {
    operator: "and",
    nestedExpression: [
      { operator: "EQUALS", property: "name", argument: [name] },
      { operator: "EQUALS", property: "parentId", argument: [parentId] }
    ]
  });
  return folders[0] ? folders[0].id : null;
}

// For the Manage Accounts view: the account folders under "Customer
// Accounts", and the environments saved in one of them. Only the
// environment type (the folder-name prefix) and the admin email folder are
// read; the API token in the folder name is never parsed or shown.
export async function listMasterAccounts(): Promise<Array<{ id: string; name: string }>> {
  const roots = await queryMasterFolders("master-root", {
    operator: "EQUALS",
    property: "name",
    argument: [MASTER_CUSTOMER_ACCOUNTS_FOLDER]
  });
  if (!roots[0]) {
    return [];
  }
  const accounts = await queryMasterFolders("master-accounts", {
    operator: "EQUALS",
    property: "parentId",
    argument: [roots[0].id]
  });
  return accounts.sort((a, b) => a.name.localeCompare(b.name));
}

export async function listMasterAccountEnvironments(account: {
  id: string;
  name: string;
}): Promise<Array<{ label: string; adminEmail: string }>> {
  const children = await queryMasterFolders("master-folder", {
    operator: "EQUALS",
    property: "parentId",
    argument: [account.id]
  });
  const environments: Array<{ label: string; adminEmail: string }> = [];
  for (const child of children) {
    const type = ENVIRONMENT_TYPES.find((entry) => child.name.startsWith(`${entry.classification}-${account.name}-`));
    if (!type && !child.name.startsWith(`${account.name}-`)) {
      continue;
    }
    const emailFolders = await queryMasterFolders("master-email", {
      operator: "EQUALS",
      property: "parentId",
      argument: [child.id]
    });
    environments.push({ label: type ? type.label : "Environment", adminEmail: emailFolders[0]?.name || "" });
  }
  return environments;
}

// The token is everything after the "<classification>-<accountId>-" prefix,
// encrypted ("enc.…") for records saved with a key; older records hold it in
// the clear. Both the account id and the token contain dashes, so the name is
// never split on "-".
//
// With a classification, only that environment's record matches. Without
// one (login, before any environment is known) the first record found is
// used — Test, then Production, then a legacy "<accountId>-<apiToken>" one.
// accountId: another account than the current one, for the setup user's
// form to look a typed Account Id up before it is searched.
export async function findMasterAccountRecord(
  classification?: string,
  accountId: string = getBoomiAccountId()
): Promise<MasterAccountRecord | null> {
  const prefixes = classification
    ? [getMasterFolderPrefix(classification, accountId)]
    : [
        ...ENVIRONMENT_TYPES.map((type) => getMasterFolderPrefix(type.classification, accountId)),
        getMasterFolderPrefix(undefined, accountId)
      ];
  const roots = await queryMasterFolders("master-root", {
    operator: "EQUALS",
    property: "name",
    argument: [MASTER_CUSTOMER_ACCOUNTS_FOLDER]
  });
  const accountFolderId = roots[0] ? await queryMasterChildFolder(accountId, roots[0].id, "master-account") : null;
  if (!accountFolderId) {
    return null;
  }
  const children = await queryMasterFolders("master-folder", {
    operator: "EQUALS",
    property: "parentId",
    argument: [accountFolderId]
  });
  let prefix = "";
  let folder: { id: string; name: string } | undefined;
  for (const candidate of prefixes) {
    folder = children.find((entry) => entry.name.startsWith(candidate) && entry.name.length > candidate.length);
    if (folder) {
      prefix = candidate;
      break;
    }
  }
  if (!folder) {
    return null;
  }
  const emailFolders = await queryMasterFolders("master-email", {
    operator: "EQUALS",
    property: "parentId",
    argument: [folder.id]
  });
  const emailFolder = emailFolders[0];
  if (!emailFolder) {
    logError("account-setup.master_record_incomplete", { folderId: folder.id, reason: "no admin email folder" });
    return null;
  }
  const storedToken = folder.name.slice(prefix.length);
  let apiToken = storedToken;
  if (isEncryptedToken(storedToken)) {
    try {
      apiToken = await decryptToken(storedToken, RECORD_ENCRYPTION_KEY);
    } catch (_error) {
      // Saved with a different key: treat it as no record, so the setup form
      // asks for the token again instead of authenticating with ciphertext.
      logError("account-setup.master_record_undecryptable", { folderId: folder.id });
      return null;
    }
  }
  return {
    folderId: folder.id,
    apiToken,
    adminEmail: emailFolder.name
  };
}

export async function ensureMasterFolder(name: string, parentId: string, stepLabel: string): Promise<string> {
  const nameFilter = { operator: "EQUALS", property: "name", argument: [name] };
  const filter = parentId
    ? {
        operator: "and",
        nestedExpression: [nameFilter, { operator: "EQUALS", property: "parentId", argument: [parentId] }]
      }
    : nameFilter;

  const queryResult: unknown = await executeBoomiRequestLogged(
    `account-setup.${stepLabel}-query`,
    buildMasterFolderRequest("query", { QueryFilter: { expression: filter } }),
    ""
  );
  const existing = collectLiveFolders(queryResult)[0];
  if (existing) {
    return existing.id;
  }
  const created: unknown = await executeBoomiRequestLogged(
    `account-setup.${stepLabel}-create`,
    buildMasterFolderRequest("create", { name, parentId }),
    ""
  );
  const folderId = extractFolderId(created);
  if (!folderId) {
    throw new Error(`Master account folder "${name}" was created but returned no id.`);
  }
  return folderId;
}

export async function saveMasterAccountRecord(apiToken: string, adminEmail: string, classification: string): Promise<void> {
  const rootId = await ensureMasterFolder(MASTER_CUSTOMER_ACCOUNTS_FOLDER, "", "master-root");
  const accountFolderId = await ensureMasterFolder(getBoomiAccountId(), rootId, "master-account");
  const storedToken = await encryptToken(apiToken, RECORD_ENCRYPTION_KEY);
  const folderId = await ensureMasterFolder(`${getMasterFolderPrefix(classification)}${storedToken}`, accountFolderId, "master-folder");
  await ensureMasterFolder(adminEmail.replace(/^BOOMI_TOKEN\./, ""), folderId, "master-email-folder");
  logInfo("account-setup.master_record_saved", { masterAccountId: BOOMI_MASTER_ACCOUNT_ID, folderId });
}

// A new API token for an account whose old one was revoked: every saved
// record of the account (Test, Production, legacy) is renamed to the new
// token, and its admin email folder to the given email, so the login, a
// reload and Switch user all use it. An environment in classifications
// with no record yet gets one. Returns how many records were written.
export async function updateMasterAccountToken(apiToken: string, adminEmail: string, classifications: string[]): Promise<number> {
  const accountId = getBoomiAccountId();
  const email = adminEmail.replace(/^BOOMI_TOKEN\./, "").trim();
  const storedToken = await encryptToken(apiToken, RECORD_ENCRYPTION_KEY);
  const rootId = await ensureMasterFolder(MASTER_CUSTOMER_ACCOUNTS_FOLDER, "", "master-root");
  const accountFolderId = await ensureMasterFolder(accountId, rootId, "master-account");
  const children = await queryMasterFolders("master-folder", {
    operator: "EQUALS",
    property: "parentId",
    argument: [accountFolderId]
  });
  const recordTypes: Array<{ classification?: string; prefix: string }> = [
    ...ENVIRONMENT_TYPES.map((type) => ({ classification: type.classification, prefix: getMasterFolderPrefix(type.classification, accountId) })),
    { prefix: getMasterFolderPrefix(undefined, accountId) }
  ];
  // Longest prefix first: the legacy "<accountId>-" also starts the others.
  const sortedTypes = recordTypes.slice().sort((a, b) => b.prefix.length - a.prefix.length);
  const covered = new Set<string>();
  let written = 0;
  for (const folder of children) {
    const type = sortedTypes.find((entry) => folder.name.startsWith(entry.prefix) && folder.name.length > entry.prefix.length);
    if (!type) {
      continue; // the Users folder, or another account's
    }
    if (type.classification) {
      covered.add(type.classification);
    }
    const newName = `${type.prefix}${storedToken}`;
    if (folder.name !== newName) {
      await renameMasterFolder(folder.id, newName, accountFolderId, "master-folder");
    }
    const emailFolders = await queryMasterFolders("master-email", { operator: "EQUALS", property: "parentId", argument: [folder.id] });
    if (!emailFolders[0]) {
      await ensureMasterFolder(email, folder.id, "master-email-folder");
    } else if (emailFolders[0].name.toLowerCase() !== email.toLowerCase()) {
      await renameMasterFolder(emailFolders[0].id, email, folder.id, "master-email-folder");
    }
    written += 1;
  }
  for (const classification of classifications) {
    if (!covered.has(classification)) {
      await saveMasterAccountRecord(apiToken, email, classification);
      written += 1;
    }
  }
  logInfo("account-setup.master_token_updated", { accountId, adminEmail: email, records: written });
  return written;
}

export const MASTER_USERS_FOLDER = "Users";

export async function saveMasterAccountUsers(users: string[]): Promise<void> {
  const ids = users.map((user) => user.trim()).filter((user, index, all) => !!user && all.indexOf(user) === index);
  if (!ids.length) {
    return;
  }
  try {
    const rootId = await ensureMasterFolder(MASTER_CUSTOMER_ACCOUNTS_FOLDER, "", "master-root");
    const accountFolderId = await ensureMasterFolder(getBoomiAccountId(), rootId, "master-account");
    const usersFolderId = await ensureMasterFolder(MASTER_USERS_FOLDER, accountFolderId, "master-users");
    for (const id of ids) {
      await ensureMasterFolder(id, usersFolderId, "master-user");
    }
    logInfo("account-setup.master_users_saved", { accountId: getBoomiAccountId(), users: ids });
  } catch (error: unknown) {
    // The account itself is set up; only the user list for Switch user is
    // missing, and the runtime's own users are still offered there.
    logError("account-setup.master_users_failed", { message: describeBoomiError(error) });
  }
}

// accountFolderId: the account's folder under "Customer Accounts", when the
// caller has it already (Manage Accounts lists them).
export async function listMasterAccountUsers(accountId: string, accountFolderId?: string): Promise<string[]> {
  let folderId = accountFolderId || null;
  if (!folderId) {
    const roots = await queryMasterFolders("master-root", {
      operator: "EQUALS",
      property: "name",
      argument: [MASTER_CUSTOMER_ACCOUNTS_FOLDER]
    });
    folderId = roots[0] ? await queryMasterChildFolder(accountId, roots[0].id, "master-account") : null;
  }
  const usersFolderId = folderId ? await queryMasterChildFolder(MASTER_USERS_FOLDER, folderId, "master-users") : null;
  if (!usersFolderId) {
    return [];
  }
  const users = await queryMasterFolders("master-user", { operator: "EQUALS", property: "parentId", argument: [usersFolderId] });
  return users.map((user) => user.name).sort((a, b) => a.localeCompare(b));
}

// The create-credentials form can run against an account that already has a
// saved record for another environment (it just adds a missing one). Only
// persist a record when this environment has none, so it is never duplicated.
export async function saveMasterAccountRecordIfMissing(apiToken: string, adminEmail: string, classification: string): Promise<void> {
  try {
    const record = await findMasterAccountRecord(classification);
    if (record) {
      return;
    }
    return await saveMasterAccountRecord(apiToken, adminEmail, classification);
  } catch (error: unknown) {
    logError("account-setup.master_record_failed", { message: describeBoomiError(error) });
  }
}

// Why findMasterAccountRecord found nothing, by folder names only (the
// record folder names hold the token, so only their prefixes are reported).
export async function describeMasterRecordState(): Promise<string> {
  const roots = await queryMasterFolders("self-test.master-root", { operator: "EQUALS", property: "name", argument: [MASTER_CUSTOMER_ACCOUNTS_FOLDER] });
  if (!roots[0]) {
    return `the master account has no "${MASTER_CUSTOMER_ACCOUNTS_FOLDER}" folder. Finish the account setup form in the UI once.`;
  }
  const accountFolderId = await queryMasterChildFolder(getBoomiAccountId(), roots[0].id, "self-test.master-account");
  if (!accountFolderId) {
    return `no "${getBoomiAccountId()}" folder under "${MASTER_CUSTOMER_ACCOUNTS_FOLDER}". Finish the account setup form in the UI once.`;
  }
  const children = await queryMasterFolders("self-test.master-folder", { operator: "EQUALS", property: "parentId", argument: [accountFolderId] });
  const kinds = children.map((child) => {
    const type = ENVIRONMENT_TYPES.find((entry) => child.name.startsWith(getMasterFolderPrefix(entry.classification)));
    return type ? type.classification : child.name.startsWith(getMasterFolderPrefix()) ? "legacy" : "other";
  });
  if (!kinds.some((kind) => kind !== "other")) {
    return `the account folder has no environment record (${children.length} other folder(s)). Finish the account setup form in the UI once.`;
  }
  const encrypted = children.filter((child) => /-enc\./.test(child.name)).length;
  return (
    `records found (${kinds.filter((kind) => kind !== "other").join(", ")}; ${encrypted} encrypted), but none could be used. ` +
    "Most likely VITE_RECORD_ENCRYPTION_KEY differs from the key they were saved with, or a record has no admin email folder."
  );
}
