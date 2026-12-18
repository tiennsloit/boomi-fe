interface Element {
  getAttribute(name: string): string | null;
}

interface Document {
  getElementsByTagName(name: string): Element[];
}

interface LoggedInUser {
  id?: string;
  mail?: string;
}

function getSharedWebServerUserElements(doc: Document): Element[] {
  const result: Element[] = [];
  const all = doc.getElementsByTagName("*");
  for (let i = 0; i < all.length; i++) {
    if (all[i].getAttribute("username")) {
      result.push(all[i]);
    }
  }
  return result;
}

function findBoomiUsernameForCurrentUser(doc: Document, user: LoggedInUser | null): string | null {
  const userEls = getSharedWebServerUserElements(doc);
  if (userEls.length === 0) return null;
  if (user) {
    const userId = (user.id || "").toLowerCase();
    const userName = (user.mail || "").toLowerCase();
    for (const el of userEls) {
      const username = el.getAttribute("username") || "";
      if ((userId && username.toLowerCase() === userId) || (userName && username.toLowerCase() === userName)) {
        return username;
      }
    }
    for (const el of userEls) {
      const username = el.getAttribute("username") || "";
      if (userId && username.toLowerCase().endsWith("." + userId)) return username;
      if (userName && username.toLowerCase().endsWith("." + userName)) return username;
    }
  }
  return null;
}

function assert(condition: boolean, message: string) {
  if (!condition) throw new Error("FAILED: " + message);
  console.log("PASSED: " + message);
}

const mockElements = [
  { getAttribute: (n: string) => n === 'username' ? 'admin' : null },
  { getAttribute: (n: string) => n === 'username' ? 'user123' : null },
  { getAttribute: (n: string) => n === 'username' ? 'john.doe@example.com' : null },
  { getAttribute: (n: string) => n === 'username' ? 'service.user123' : null },
  { getAttribute: (n: string) => n === 'username' ? 'test.fake@gmail.com' : null }
];
const mockDoc = { getElementsByTagName: () => mockElements as any };

try {
  assert(findBoomiUsernameForCurrentUser(mockDoc, { id: 'user123' }) === 'user123', "Exact ID match");
  assert(findBoomiUsernameForCurrentUser(mockDoc, { mail: 'john.doe@example.com' }) === 'john.doe@example.com', "Exact Email match");
  assert(findBoomiUsernameForCurrentUser(mockDoc, { id: 'user123' }) === 'user123', "Prioritize exact over suffix");
  assert(findBoomiUsernameForCurrentUser(mockDoc, { mail: 'fake@gmail.com' }) === 'test.fake@gmail.com', "Suffix match email");
  assert(findBoomiUsernameForCurrentUser(mockDoc, { mail: 'nonexistent@gmail.com' }) === null, "Return NULL for no match (Fix Verification)");
  assert(findBoomiUsernameForCurrentUser({ getElementsByTagName: () => [] } as Document, { id: 'admin' }) === null, "Empty list returns NULL");
  assert(findBoomiUsernameForCurrentUser(mockDoc, null) === null, "Null user returns NULL");
  console.log("\nAll tests passed successfully!");
} catch (e: any) {
  console.error(e.message);
  process.exit(1);
}
