// Logic of the push-subscribe function, kept free of Supabase/Deno specifics so
// it can be tested on its own. index.ts wires it to the real services.

export interface SubscriptionRow {
  endpoint: string;
  p256dh: string;
  auth: string;
}

export interface Store {
  save(row: SubscriptionRow): Promise<void>;
  remove(endpoint: string): Promise<void>;
}

export type TokenCheck = { ok: true } | { ok: false; retryable?: boolean };

export interface Deps {
  verify(token: string): Promise<TokenCheck>;
  store: Store;
}

export interface Reply {
  status: number;
  body: Record<string, unknown>;
}

// A student could otherwise save any web address and make our sender call it.
// Only the push services of the big browsers are accepted.
const EXACT_HOSTS = ["fcm.googleapis.com", "android.googleapis.com", "push.apple.com"];
const HOST_SUFFIXES = [".push.services.mozilla.com", ".push.apple.com", ".notify.windows.com"];

export function endpointAllowed(endpoint: string): boolean {
  let url: URL;
  try {
    url = new URL(endpoint);
  } catch {
    return false;
  }
  if (url.protocol !== "https:" || url.port !== "" || url.username || url.password) return false;
  const host = url.hostname.toLowerCase();
  return EXACT_HOSTS.includes(host) || HOST_SUFFIXES.some((suffix) => host.endsWith(suffix));
}

const BASE64URL = (min: number, max: number) => new RegExp(`^[A-Za-z0-9_-]{${min},${max}}$`);
const P256DH = BASE64URL(80, 100); // 65-byte public key -> 87 characters
const AUTH = BASE64URL(20, 30); // 16-byte secret -> 22 characters

function checkEndpoint(value: unknown): string | null {
  if (typeof value !== "string" || value.length > 2048 || !endpointAllowed(value)) return null;
  return value;
}

/** Reads what the browser's PushSubscription.toJSON() gives: {endpoint, keys:{p256dh, auth}}. */
export function readSubscription(value: unknown): SubscriptionRow | null {
  if (typeof value !== "object" || value === null) return null;
  const sub = value as { endpoint?: unknown; keys?: { p256dh?: unknown; auth?: unknown } };
  const endpoint = checkEndpoint(sub.endpoint);
  const p256dh = sub.keys?.p256dh;
  const auth = sub.keys?.auth;
  if (!endpoint) return null;
  if (typeof p256dh !== "string" || !P256DH.test(p256dh)) return null;
  if (typeof auth !== "string" || !AUTH.test(auth)) return null;
  return { endpoint, p256dh, auth };
}

export async function handleRequest(body: unknown, deps: Deps): Promise<Reply> {
  const input = (typeof body === "object" && body !== null ? body : {}) as Record<string, unknown>;
  const token = input.token;
  const action = input.action;

  if (typeof token !== "string" || token.length === 0) {
    return { status: 400, body: { ok: false, error: "missing token" } };
  }
  if (action !== "subscribe" && action !== "unsubscribe") {
    return { status: 400, body: { ok: false, error: "unknown action" } };
  }

  // Check the request before spending a Microsoft lookup on it.
  let row: SubscriptionRow | null = null;
  let endpoint: string | null = null;
  if (action === "subscribe") {
    row = readSubscription(input.subscription);
    if (!row) return { status: 400, body: { ok: false, error: "invalid subscription" } };
  } else {
    endpoint = checkEndpoint(input.endpoint);
    if (!endpoint) return { status: 400, body: { ok: false, error: "invalid endpoint" } };
  }

  // Only signed-in IISc students may add or remove phones.
  const check = await deps.verify(token);
  if (!check.ok) {
    if (check.retryable) return { status: 503, body: { ok: false, error: "try again later" } };
    return { status: 401, body: { ok: false, error: "not signed in" } };
  }

  try {
    if (row) await deps.store.save(row);
    else await deps.store.remove(endpoint as string);
  } catch (err) {
    console.error("push-subscribe store failed:", err instanceof Error ? err.message : err);
    return { status: 500, body: { ok: false, error: "could not save" } };
  }
  return { status: 200, body: { ok: true } };
}
