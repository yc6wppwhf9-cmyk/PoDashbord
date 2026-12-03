// Supabase (PostgREST) access with the service-role key. Server-side only.
const URL_ = () => (process.env.SUPABASE_URL || "").replace(/\/$/, "");
const KEY = () => process.env.SUPABASE_SERVICE_ROLE_KEY || "";

export async function rest(path, { method = "GET", body, headers = {} } = {}) {
  if (!URL_() || !KEY()) throw new Error("SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY must be set in Vercel.");
  const res = await fetch(`${URL_()}/rest/v1/${path}`, {
    method,
    headers: { apikey: KEY(), Authorization: `Bearer ${KEY()}`, "Content-Type": "application/json", ...headers },
    body: body === undefined ? undefined : JSON.stringify(body),
  });
  const text = await res.text();
  if (!res.ok) throw new Error(`Database: ${text || res.status}`);
  return text ? JSON.parse(text) : null;
}
export const rpc = (fn, args) => rest(`rpc/${fn}`, { method: "POST", body: args });

// Read rows in pages of 1000 (the API's per-request cap).
export async function selectAll(table, query = "select=*", { order = "id", from = 0, max = Infinity } = {}) {
  const out = [];
  for (let off = from; out.length < max; off += 1000) {
    const page = await rest(`${table}?${query}&order=${order}&offset=${off}&limit=${Math.min(1000, max - out.length)}`);
    out.push(...page);
    if (page.length < 1000) break;
  }
  return out;
}

export async function rpcChunked(fn, rows, extra = {}, size = 2500) {
  const results = [];
  for (let i = 0; i < rows.length; i += size) results.push(await rpc(fn, { p_rows: rows.slice(i, i + size), ...extra }));
  return results;
}

export function checkPortalKey(req) {
  const keys = [process.env.PORTAL_KEY, process.env.INBOUND_KEY].filter(Boolean);
  if (!keys.length) return true; // nothing configured: open (set PORTAL_KEY in Vercel to lock it)
  return keys.includes(req.headers["x-portal-key"]);
}
