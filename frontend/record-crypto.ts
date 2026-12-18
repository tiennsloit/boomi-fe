// Encrypts the customer API token that is stored in a master record folder
// name ("<env>-<accountId>-<token>"), so people browsing those folders in
// Boomi do not see it in the clear.
//
// AES-256-GCM, keyed from VITE_RECORD_ENCRYPTION_KEY. The IV is derived from
// the token itself (HMAC-SHA256, first 12 bytes) rather than random, so the
// same token always yields the same folder name — ensureMasterFolder() finds
// an existing folder by name, and a random IV would create a duplicate every
// time Continue is pressed again after a partial failure.
//
// The key ships inside the UI bundle like every other VITE_* value, so this
// hides tokens from casual browsing, not from someone who has the bundle.

export const ENCRYPTED_TOKEN_PREFIX = "enc.";

const IV_BYTES = 12;
const encoder = new TextEncoder();

function toBase64Url(bytes: Uint8Array): string {
  let binary = "";
  bytes.forEach((byte) => {
    binary += String.fromCharCode(byte);
  });
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

function fromBase64Url(value: string): Uint8Array {
  const padded = value.replace(/-/g, "+").replace(/_/g, "/").padEnd(Math.ceil(value.length / 4) * 4, "=");
  const binary = atob(padded);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) {
    bytes[index] = binary.charCodeAt(index);
  }
  return bytes;
}

async function sha256(text: string): Promise<ArrayBuffer> {
  return crypto.subtle.digest("SHA-256", encoder.encode(text));
}

// Separate keys for encryption and for the IV, both derived from the secret.
async function deriveKeys(secret: string): Promise<{ aesKey: CryptoKey; macKey: CryptoKey }> {
  if (!secret) {
    throw new Error("VITE_RECORD_ENCRYPTION_KEY is not set.");
  }
  const aesKey = await crypto.subtle.importKey("raw", await sha256(`enc:${secret}`), "AES-GCM", false, [
    "encrypt",
    "decrypt"
  ]);
  const macKey = await crypto.subtle.importKey(
    "raw",
    await sha256(`iv:${secret}`),
    { name: "HMAC", hash: "SHA-256" },
    false,
    ["sign"]
  );
  return { aesKey, macKey };
}

export function isEncryptedToken(value: string): boolean {
  return value.startsWith(ENCRYPTED_TOKEN_PREFIX);
}

// "enc.<base64url(iv + ciphertext + tag)>"
export async function encryptToken(token: string, secret: string): Promise<string> {
  const { aesKey, macKey } = await deriveKeys(secret);
  const iv = new Uint8Array(await crypto.subtle.sign("HMAC", macKey, encoder.encode(token))).slice(0, IV_BYTES);
  const cipher = new Uint8Array(await crypto.subtle.encrypt({ name: "AES-GCM", iv }, aesKey, encoder.encode(token)));
  const packed = new Uint8Array(iv.length + cipher.length);
  packed.set(iv, 0);
  packed.set(cipher, iv.length);
  return `${ENCRYPTED_TOKEN_PREFIX}${toBase64Url(packed)}`;
}

// Throws when the value was not produced with this secret (GCM checks it).
export async function decryptToken(value: string, secret: string): Promise<string> {
  const { aesKey } = await deriveKeys(secret);
  const packed = fromBase64Url(value.slice(ENCRYPTED_TOKEN_PREFIX.length));
  const plain = await crypto.subtle.decrypt(
    { name: "AES-GCM", iv: packed.slice(0, IV_BYTES) },
    aesKey,
    packed.slice(IV_BYTES)
  );
  return new TextDecoder().decode(plain);
}
