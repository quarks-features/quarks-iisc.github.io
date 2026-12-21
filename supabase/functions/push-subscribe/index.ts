// Supabase Edge Function: push-subscribe
//
// Called by the installed Student Hub app (assets/js/student-hub-notify.js) when
// a student turns the notifications bell On or Off:
//   POST { "token": "<Microsoft ID token>", "action": "subscribe",
//          "subscription": { "endpoint": "...", "keys": { "p256dh": "...", "auth": "..." } } }
//   POST { "token": "<Microsoft ID token>", "action": "unsubscribe", "endpoint": "..." }
// Replies 200 { ok: true }, or 400 / 401 / 500 / 503 with { ok: false, error }.
//
// It stores one row per phone in the push_subscriptions table (no names or
// emails). Only signed-in IISc accounts may add or remove rows: the Microsoft
// token is checked exactly like verify-session does.
//
// Deploy with --no-verify-jwt (the page sends a Microsoft token, not a Supabase
// one). Needs no secrets of its own; it shares MS_CLIENT_ID, ALLOWED_EMAIL_DOMAINS
// and ALLOWED_TENANT_IDS with verify-session.

import { verifyMicrosoftIdToken } from "../verify-session/verify.ts";
import { allowedOrigins, corsHeaders, json, list, restHeaders, setting, tableUrl } from "../_shared/http.ts";
import { handleRequest, type Store } from "./core.ts";

const OPTIONS = {
  // Keep these in step with verify-session/index.ts.
  clientId: setting("MS_CLIENT_ID", "2b7a3439-67d5-4cb0-b8d1-a244078196e3"),
  allowedDomains: list(setting("ALLOWED_EMAIL_DOMAINS", "iisc.ac.in")),
  allowedTenantIds: list(setting("ALLOWED_TENANT_IDS", "")),
};

const store: Store = {
  async save(row) {
    // Same phone twice -> the row is replaced, not duplicated (endpoint is unique).
    const res = await fetch(tableUrl("?on_conflict=endpoint"), {
      method: "POST",
      headers: restHeaders({ Prefer: "resolution=merge-duplicates,return=minimal" }),
      body: JSON.stringify(row),
    });
    if (!res.ok) throw new Error(`save failed: HTTP ${res.status} ${await res.text()}`);
  },
  async remove(endpoint) {
    const res = await fetch(tableUrl(`?endpoint=eq.${encodeURIComponent(endpoint)}`), {
      method: "DELETE",
      headers: restHeaders({ Prefer: "return=minimal" }),
    });
    if (!res.ok) throw new Error(`remove failed: HTTP ${res.status} ${await res.text()}`);
  },
};

Deno.serve(async (req) => {
  const cors = corsHeaders(req, allowedOrigins());
  if (req.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });
  if (req.method !== "POST") return json({ ok: false, error: "method not allowed" }, 405, cors);

  let body: unknown;
  try {
    body = await req.json();
  } catch {
    return json({ ok: false, error: "bad request" }, 400, cors);
  }

  const reply = await handleRequest(body, {
    verify: async (token) => {
      const result = await verifyMicrosoftIdToken(token, OPTIONS);
      return result.ok ? { ok: true } : { ok: false, retryable: result.retryable };
    },
    store,
  });
  return json(reply.body, reply.status, cors);
});
