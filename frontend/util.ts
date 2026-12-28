// Small general helpers: logging, timing, lists, dates.
// Moved out of index.ts unchanged.

export function nowIso(): string {
  return new Date().toISOString();
}

export function logInfo(stage: string, details: unknown): void {
  console.log("[custom-ui-dev]", {
    time: nowIso(),
    stage,
    details: details || null
  });
}

export function logError(stage: string, details: unknown): void {
  console.error("[custom-ui-dev]", {
    time: nowIso(),
    stage,
    details: details || null
  });
}

export function chunkArray<T>(items: T[], size: number): T[][] {
  const chunks: T[][] = [];
  for (let index = 0; index < items.length; index += size) {
    chunks.push(items.slice(index, index + size));
  }
  return chunks;
}

// Unwinds the delete chain when the outcome has already been shown — the
// stale-route prompt is the result, not a failure to report a second time.
export class SilentAbort extends Error {
  constructor() {
    super("Delete paused for confirmation.");
    this.name = "SilentAbort";
  }
}

// Runs one request per item, in order — deletes are sequential so a failure
// stops the rest instead of firing a burst of half-applied changes.
export async function runSequentially<T>(items: T[], run: (item: T, index: number) => Promise<void>): Promise<void> {
  for (let index = 0; index < items.length; index += 1) {
    await run(items[index], index);
  }
}

export function formatAgo(iso: string): string {
  const ms = Date.now() - new Date(iso).getTime();
  if (!Number.isFinite(ms) || ms < 0) {
    return "";
  }
  const minutes = Math.round(ms / 60000);
  if (minutes < 1) {
    return "just now";
  }
  if (minutes < 60) {
    return `${minutes} min ago`;
  }
  const hours = Math.round(minutes / 60);
  return hours < 48 ? `${hours} h ago` : formatSavedAt(iso);
}

export function formatSavedAt(savedAt: string): string {
  const date = savedAt ? new Date(savedAt) : null;
  return date && !Number.isNaN(date.getTime())
    ? date.toLocaleString(undefined, { day: "numeric", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit" })
    : "";
}

export function wait(ms: number): Promise<void> {
  return new Promise((resolve) => {
    setTimeout(resolve, ms);
  });
}

export function parseBoomiTime(value: string): number {
  const time = value ? new Date(value).getTime() : NaN;
  return Number.isNaN(time) ? 0 : time;
}

export function generateUuid(): string {
  if (typeof crypto !== "undefined" && typeof (crypto as Crypto & { randomUUID?: () => string }).randomUUID === "function") {
    return (crypto as Crypto & { randomUUID: () => string }).randomUUID();
  }
  return "xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx".replace(/[xy]/g, (c) => {
    const r = (Math.random() * 16) | 0;
    const v = c === "x" ? r : (r & 0x3) | 0x8;
    return v.toString(16);
  });
}

export function deepParse(value: any): any {
  if (typeof value === 'string') {
    try {
      return deepParse(JSON.parse(value))
    } catch {
      return value // plain string, not JSON — keep it as is
    }
  }
  if (Array.isArray(value)) return value.map(deepParse)
  if (value && typeof value === 'object') {
    return Object.fromEntries(
      Object.entries(value).map(([k, v]) => [k, deepParse(v)]),
    )
  }
  return value
}
