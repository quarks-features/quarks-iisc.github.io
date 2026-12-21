// Logic of the push-send function, kept free of Supabase/Deno specifics so it
// can be tested on its own. index.ts wires it to the real services.

export interface Message {
  title: string;
  body: string;
  url: string;
  tag: string;
  ttl: number;
}

export interface Row {
  id: number;
  endpoint: string;
  p256dh: string;
  auth: string;
}

export type SendResult = { ok: true } | { ok: false; gone: boolean; status?: number };

export interface Deps {
  /** Rows with id greater than `afterId`, in id order, at most `limit`. */
  listPage(afterId: number, limit: number): Promise<Row[]>;
  send(row: Row, payload: string, ttl: number): Promise<SendResult>;
  removeMany(endpoints: string[]): Promise<void>;
}

export interface Report {
  total: number;
  sent: number;
  removed: number;
  failed: number;
}

const PAGE = 500;
const AT_ONCE = 20;
const DEFAULT_TTL = 3600; // seconds a push service keeps a message for an offline phone
const MAX_TTL = 86400;

/** Constant-time check of the shared password (hashes first so lengths match). */
export async function secretMatches(given: string, expected: string): Promise<boolean> {
  const hash = async (text: string) =>
    new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(text)));
  const [a, b] = await Promise.all([hash(given), hash(expected)]);
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a[i] ^ b[i];
  return diff === 0;
}

/** Pulls the password out of "Authorization: Bearer <password>". */
export function bearer(header: string | null): string {
  const match = /^Bearer\s+(.+)$/i.exec(header ?? "");
  return match ? match[1].trim() : "";
}

const text = (value: unknown, max: number): string | null =>
  typeof value === "string" && value.trim().length > 0 ? value.trim().slice(0, max) : null;

/** Checks what the caller (the Apps Script) asked us to send. */
export function readMessage(input: unknown): { ok: true; message: Message; dryRun: boolean } | { ok: false; error: string } {
  const body = (typeof input === "object" && input !== null ? input : {}) as Record<string, unknown>;
  const title = text(body.title, 100);
  if (!title) return { ok: false, error: "title is required" };
  // The text is shown on a lock screen; keep it short. A missing body is fine.
  const message = text(body.body, 300) ?? "";
  // Only a path inside the hub, or an https address; the app's service worker
  // also refuses anything outside the hub when the notification is tapped.
  let url = text(body.url, 500) ?? "";
  if (url && !url.startsWith("/") && !/^https:\/\//i.test(url)) return { ok: false, error: "url must be a path or https address" };
  const tag = text(body.tag, 64) ?? "";
  let ttl = Number(body.ttl);
  if (!Number.isFinite(ttl) || ttl <= 0) ttl = DEFAULT_TTL;
  ttl = Math.min(Math.max(Math.round(ttl), 60), MAX_TTL);
  return { ok: true, message: { title, body: message, url, tag, ttl }, dryRun: body.dryRun === true };
}

/** The JSON the app's service worker reads (see student-hub/sw.js readMessage). */
export function buildPayload(message: Message): string {
  const payload: Record<string, string> = { title: message.title, body: message.body };
  if (message.url) payload.url = message.url;
  if (message.tag) payload.tag = message.tag;
  return JSON.stringify(payload);
}

export async function sendToAll(message: Message, deps: Deps, dryRun = false): Promise<Report> {
  const report: Report = { total: 0, sent: 0, removed: 0, failed: 0 };
  const payload = buildPayload(message);
  let afterId = 0;

  for (;;) {
    const rows = await deps.listPage(afterId, PAGE);
    if (rows.length === 0) break;
    afterId = rows[rows.length - 1].id;
    report.total += rows.length;
    if (dryRun) continue;

    const gone: string[] = [];
    for (let i = 0; i < rows.length; i += AT_ONCE) {
      const results = await Promise.all(
        rows.slice(i, i + AT_ONCE).map(async (row) => {
          try {
            return await deps.send(row, payload, message.ttl);
          } catch {
            return { ok: false, gone: false } as SendResult;
          }
        }),
      );
      results.forEach((result, n) => {
        if (result.ok) report.sent++;
        else if (result.gone) gone.push(rows[i + n].endpoint);
        else report.failed++;
      });
    }
    // 404 / 410 mean the phone's address no longer exists (app removed): forget it.
    if (gone.length) {
      try {
        await deps.removeMany(gone);
        report.removed += gone.length;
      } catch {
        report.failed += gone.length;
      }
    }
  }
  return report;
}
