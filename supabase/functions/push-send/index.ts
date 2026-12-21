// Supabase Edge Function: push-send
//
// Sends one notification to every phone in the push_subscriptions table.
// Called by the Apps Script (scripts/form_response_to_announcement.gs):
//   POST  Authorization: Bearer <NOTIFY_SECRET>
//   { "title": "...", "body": "...", "url": "/student-hub/", "tag": "...", "ttl": 3600 }
//     title   required, up to 100 characters
//     body    optional, up to 300 characters
//     url     optional, a path ("/student-hub/") or https address; tapping the
//             notification opens it (the app only follows links inside the hub)
//     tag     optional; a new notification with the same tag replaces the old one
//     ttl     optional seconds a phone that is offline keeps the message (60..86400, default 3600)
//     dryRun  optional true: only count the phones, send nothing
// Replies 200 { total, sent, removed, failed }, or 400 / 401 / 405 / 500 / 503.
//
// Deploy with --no-verify-jwt (the caller proves itself with NOTIFY_SECRET).
//
// Secrets (supabase secrets set NAME=value):
//   NOTIFY_SECRET        a long random password, also saved in the Apps Script (min 16 characters)
//   VAPID_PUBLIC_KEY     public half of the push key pair (same value as student_hub.push_public_key)
//   VAPID_PRIVATE_KEY    private half. NEVER put it in the repo.
//   VAPID_SUBJECT        a contact address, e.g. mailto:quarks@example.org

import webpush from "npm:web-push@3.6.7";
import { json, restHeaders, setting, tableUrl } from "../_shared/http.ts";
import { bearer, readMessage, secretMatches, sendToAll, type Deps } from "./core.ts";

const NO_CORS = {}; // called by a script on a server, never from a web page

const deps: Deps = {
  async listPage(afterId, limit) {
    const query = `?select=id,endpoint,p256dh,auth&id=gt.${afterId}&order=id.asc&limit=${limit}`;
    const res = await fetch(tableUrl(query), { headers: restHeaders() });
    if (!res.ok) throw new Error(`list failed: HTTP ${res.status} ${await res.text()}`);
    return await res.json();
  },
  async send(row, payload, ttl) {
    try {
      await webpush.sendNotification(
        { endpoint: row.endpoint, keys: { p256dh: row.p256dh, auth: row.auth } },
        payload,
        { TTL: ttl, urgency: "normal" },
      );
      return { ok: true };
    } catch (err) {
      const status = (err as { statusCode?: number }).statusCode;
      return { ok: false, gone: status === 404 || status === 410, status };
    }
  },
  async removeMany(endpoints) {
    const list = endpoints.map((e) => `"${e.replace(/"/g, '\\"')}"`).join(",");
    const res = await fetch(tableUrl(`?endpoint=in.(${encodeURIComponent(list)})`), {
      method: "DELETE",
      headers: restHeaders({ Prefer: "return=minimal" }),
    });
    if (!res.ok) throw new Error(`remove failed: HTTP ${res.status} ${await res.text()}`);
  },
};

Deno.serve(async (req) => {
  if (req.method !== "POST") return json({ error: "method not allowed" }, 405, NO_CORS);

  const secret = setting("NOTIFY_SECRET", "");
  const publicKey = setting("VAPID_PUBLIC_KEY", "");
  const privateKey = setting("VAPID_PRIVATE_KEY", "");
  const subject = setting("VAPID_SUBJECT", "");
  if (secret.length < 16 || !publicKey || !privateKey || !subject) {
    console.error("push-send is not configured: set NOTIFY_SECRET, VAPID_PUBLIC_KEY, VAPID_PRIVATE_KEY, VAPID_SUBJECT");
    return json({ error: "not configured" }, 503, NO_CORS);
  }
  if (!(await secretMatches(bearer(req.headers.get("Authorization")), secret))) {
    return json({ error: "unauthorized" }, 401, NO_CORS);
  }

  let input: unknown;
  try {
    input = await req.json();
  } catch {
    return json({ error: "bad request" }, 400, NO_CORS);
  }
  const parsed = readMessage(input);
  if (!parsed.ok) return json({ error: parsed.error }, 400, NO_CORS);

  try {
    webpush.setVapidDetails(subject, publicKey, privateKey);
    const report = await sendToAll(parsed.message, deps, parsed.dryRun);
    console.log("push-send", JSON.stringify(report));
    return json(report, 200, NO_CORS);
  } catch (err) {
    console.error("push-send failed:", err instanceof Error ? err.message : err);
    return json({ error: "send failed" }, 500, NO_CORS);
  }
});
