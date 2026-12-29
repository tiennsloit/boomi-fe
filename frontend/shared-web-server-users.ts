// The users of a runtime's Shared Web Server, as they appear in its settings
// XML (GET/POST SharedWebServer/<atomId>):
//
//   <bns:SharedWebServerUserManagement ...>
//     <bns:users username="..." token="..." externalUsername="" .../>
//   </bns:SharedWebServerUserManagement>
//
// Pure document edits, no requests: the caller reads the settings fresh,
// changes them here and writes them back whole.

import { getSharedWebServerUserElements } from "./boomi-xml";

// The one finder of user elements lives in boomi-xml.ts; re-exported here so
// callers of this module keep one import.
export { getSharedWebServerUserElements };

// Letters, digits, ".", "-" and "_": the part typed before the suffix.
export const SHARED_WEB_SERVER_USER_NAME = /^[A-Za-z0-9._-]+$/;

export function listSharedWebServerUsers(doc: Document): string[] {
  return getSharedWebServerUserElements(doc).map((el) => el.getAttribute("username") || "");
}

export function findSharedWebServerUser(doc: Document, username: string): Element | null {
  const wanted = username.toLowerCase();
  return getSharedWebServerUserElements(doc).find((el) => (el.getAttribute("username") || "").toLowerCase() === wanted) || null;
}

// A device user is "<name>@<accountId>.<SIXCHR>"; the runtime's own user,
// made with it, is the bare "<accountId>.<SIXCHR>". So "user1" on a runtime
// whose user is "acme-AB12CD.XY34ZW" becomes "user1@acme-AB12CD.XY34ZW".
// "" when no user shows the suffix.
export function sharedWebServerUserSuffix(users: string[]): string {
  const bare = users.find((user) => !user.includes("@") && user.includes("."));
  if (bare) {
    return bare;
  }
  const withAt = users.find((user) => user.lastIndexOf("@") > 0);
  return withAt ? withAt.slice(withAt.lastIndexOf("@") + 1) : "";
}

// Users saved in the master account that this runtime does not have: they
// belonged to an environment or runtime that was deleted (a free trial that
// ended, say) and can no longer log in. Compared without letter case.
export function usersNotOnRuntime(saved: string[], runtimeUsers: string[]): string[] {
  const live = new Set(runtimeUsers.map((user) => user.toLowerCase()));
  return saved.filter((user, index, all) => !!user && !live.has(user.toLowerCase()) && all.indexOf(user) === index);
}

export function sharedWebServerUserName(name: string, users: string[]): string {
  const suffix = sharedWebServerUserSuffix(users);
  return suffix ? `${name}@${suffix}` : name;
}

// Adds the user with no token yet. A copy of an existing user keeps the
// runtime's settings for users (cache timeout and any filters); a runtime with
// none gets Boomi's defaults. Throws when the user exists already.
export function addSharedWebServerUserToDoc(doc: Document, username: string): Element {
  if (findSharedWebServerUser(doc, username)) {
    throw new Error(`User "${username}" already exists on this runtime.`);
  }
  const existing = getSharedWebServerUserElements(doc);
  let userEl: Element;
  if (existing.length) {
    const last = existing[existing.length - 1];
    userEl = last.cloneNode(true) as Element;
    last.parentNode?.insertBefore(userEl, last.nextSibling);
  } else {
    const all = doc.getElementsByTagName("*");
    let management: Element | null = null;
    for (let i = 0; i < all.length && !management; i++) {
      if ((all[i].localName || "").toLowerCase() === "sharedwebserverusermanagement") {
        management = all[i];
      }
    }
    if (!management) {
      throw new Error("The Shared Web Server settings have no user management section.");
    }
    userEl = doc.createElementNS(management.namespaceURI, management.prefix ? `${management.prefix}:users` : "users");
    userEl.setAttribute("cacheAuthenticationTimeout", "300000");
    userEl.setAttribute("ipAddresses", "");
    userEl.setAttribute("roleAssociations", "");
    management.appendChild(userEl);
  }
  userEl.setAttribute("username", username);
  userEl.setAttribute("token", "");
  userEl.setAttribute("externalUsername", "");
  return userEl;
}

export function sharedWebServerUserHasToken(doc: Document, username: string): boolean {
  const userEl = findSharedWebServerUser(doc, username);
  return !!userEl && !!(userEl.getAttribute("token") || "").trim();
}

// Throws when the user is not in the settings.
export function setSharedWebServerUserToken(doc: Document, username: string, token: string): void {
  const userEl = findSharedWebServerUser(doc, username);
  if (!userEl) {
    throw new Error(`User "${username}" is not on this runtime any more.`);
  }
  userEl.setAttribute("token", token);
}
