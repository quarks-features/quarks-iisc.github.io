// Small helpers shared by the push-subscribe and push-send Edge Functions.
// (verify-session keeps its own copies; it is already deployed and unchanged.)

export const setting = (name: string, fallback: string): string =>
  Deno.env.get(name)?.trim() || fallback;

export const list = (value: string): string[] =>
  value.split(",").map((s) => s.trim()).filter(Boolean);

/** Sites allowed to call the functions from a browser. Same default as verify-session. */
export const allowedOrigins = (): string[] =>
  list(setting("ALLOWED_ORIGINS", "https://quarks.ug.iisc.ac.in,http://localhost:4000,http://127.0.0.1:4000"));

export function corsHeaders(req: Request, origins: string[]): Record<string, string> {
  const origin = req.headers.get("Origin");
  const headers: Record<string, string> = { Vary: "Origin" };
  if (origin && origins.includes(origin)) {
    headers["Access-Control-Allow-Origin"] = origin;
    headers["Access-Control-Allow-Methods"] = "POST, OPTIONS";
    headers["Access-Control-Allow-Headers"] = "content-type, authorization, apikey, x-client-info";
    headers["Access-Control-Max-Age"] = "86400";
  }
  return headers;
}

export function json(body: unknown, status: number, headers: Record<string, string>): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { ...headers, "Content-Type": "application/json" },
  });
}

/**
 * The table lives behind row level security with no policies, so only the
 * project's service role can touch it. SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY
 * are provided to every Edge Function by Supabase itself (no setup needed).
 */
export function restHeaders(extra: Record<string, string> = {}): Record<string, string> {
  const key = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY") ?? "";
  return { apikey: key, Authorization: `Bearer ${key}`, "Content-Type": "application/json", ...extra };
}

export const tableUrl = (query = ""): string =>
  `${Deno.env.get("SUPABASE_URL")}/rest/v1/push_subscriptions${query}`;
