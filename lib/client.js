// Shared Microsoft Graph client for the Teams plugin.
//
// Auth model: client credentials grant (also called "app-only" auth).
// The customer registers an Azure AD app, gives it Graph application
// permissions, generates a client secret, and pastes the tenantId +
// clientId + clientSecret into a Daisy generic config. We exchange
// those for an access token at login.microsoftonline.com, cache the
// token in-process for ~50 minutes, and use it as a Bearer credential
// on every Graph API call.
//
// Why client credentials and not OAuth-user-consent?
//   For SaaS automation, app-only auth is the right shape: no user
//   sign-in, no refresh token storage, no callback URL gymnastics.
//   Trade-off: some Graph endpoints (notably message sending) require
//   extra setup — see the plugin README for the permissions list.

const TOKEN_URL_BASE = "https://login.microsoftonline.com";
const GRAPH_API      = "https://graph.microsoft.com/v1.0";
const SCOPE          = "https://graph.microsoft.com/.default";

// In-memory token cache. Keyed by tenantId+clientId so two configs in
// the same workspace pointing at different tenants don't share state.
// Graph access tokens last 3600s; we expire 600s early.
const tokenCache = new Map();   // "tenantId|clientId" → { token, expiresAt }
const TOKEN_TTL_MS = 50 * 60 * 1000;

export function loadTeamsAuth(ctx, configName = "microsoft-teams") {
  const cfg = ctx?.config?.[configName];
  if (!cfg) {
    throw new Error(
      `Microsoft Teams config "${configName}" not found in workspace. ` +
      `Create a generic config with tenantId, clientId, clientSecret.`,
    );
  }
  const tenantId     = String(cfg.tenantId     || "").trim();
  const clientId     = String(cfg.clientId     || "").trim();
  const clientSecret = String(cfg.clientSecret || "");
  if (!tenantId)     throw new Error(`Microsoft Teams config "${configName}" missing tenantId.`);
  if (!clientId)     throw new Error(`Microsoft Teams config "${configName}" missing clientId.`);
  if (!clientSecret) throw new Error(`Microsoft Teams config "${configName}" missing clientSecret.`);
  return { tenantId, clientId, clientSecret };
}

async function fetchAccessToken(auth, timeoutMs, signal) {
  const ac = new AbortController();
  const t = setTimeout(
    () => ac.abort(new Error(`Microsoft token request timed out after ${timeoutMs}ms`)),
    timeoutMs,
  );
  const onUpstream = () => ac.abort(signal?.reason);
  if (signal) {
    if (signal.aborted) ac.abort(signal.reason);
    else signal.addEventListener("abort", onUpstream, { once: true });
  }
  try {
    const body = new URLSearchParams({
      grant_type:    "client_credentials",
      client_id:     auth.clientId,
      client_secret: auth.clientSecret,
      scope:         SCOPE,
    });
    const url = `${TOKEN_URL_BASE}/${encodeURIComponent(auth.tenantId)}/oauth2/v2.0/token`;
    const res = await fetch(url, {
      method:  "POST",
      headers: { "content-type": "application/x-www-form-urlencoded" },
      body:    body.toString(),
      signal:  ac.signal,
    });
    const text = await res.text();
    let payload; try { payload = text ? JSON.parse(text) : {}; } catch { payload = text; }
    if (!res.ok) {
      const msg = payload?.error_description || payload?.error || `HTTP ${res.status}`;
      throw new Error(`Microsoft OAuth token exchange failed: ${msg}`);
    }
    if (!payload?.access_token) throw new Error("Microsoft OAuth returned no access_token");
    return payload.access_token;
  } finally {
    clearTimeout(t);
    if (signal) signal.removeEventListener?.("abort", onUpstream);
  }
}

async function getAccessToken(auth, timeoutMs, signal) {
  const key    = `${auth.tenantId}|${auth.clientId}`;
  const cached = tokenCache.get(key);
  if (cached && cached.expiresAt > Date.now()) return cached.token;
  const token = await fetchAccessToken(auth, timeoutMs, signal);
  tokenCache.set(key, { token, expiresAt: Date.now() + TOKEN_TTL_MS });
  return token;
}

// Graph fetch wrapper. Honours both a per-call timeout and the engine's
// abort signal so cancellation propagates cleanly.
export async function graphFetch(auth, path, init = {}, timeoutMs = 20000, signal) {
  const token = await getAccessToken(auth, timeoutMs, signal);

  const ac = new AbortController();
  const t  = setTimeout(
    () => ac.abort(new Error(`Microsoft Graph request timed out after ${timeoutMs}ms`)),
    timeoutMs,
  );
  const onUpstream = () => ac.abort(signal?.reason);
  if (signal) {
    if (signal.aborted) ac.abort(signal.reason);
    else signal.addEventListener("abort", onUpstream, { once: true });
  }

  try {
    const url = path.startsWith("http") ? path : `${GRAPH_API}${path}`;
    const res = await fetch(url, {
      ...init,
      headers: {
        "Authorization": `Bearer ${token}`,
        "Accept":        "application/json",
        "Content-Type":  "application/json",
        ...(init.headers || {}),
      },
      signal: ac.signal,
    });
    // 204 No Content is common on deletes — handle gracefully.
    const text = res.status === 204 ? "" : await res.text();
    let body; try { body = text ? JSON.parse(text) : null; } catch { body = text; }
    if (!res.ok) {
      const msg = body?.error?.message || body?.message || `HTTP ${res.status}`;
      // Invalidate token on 401 so a rotated secret recovers transparently.
      if (res.status === 401) tokenCache.delete(`${auth.tenantId}|${auth.clientId}`);
      const err = new Error(`Microsoft Graph ${init.method || "GET"} ${path} failed: ${msg}`);
      err.status = res.status;
      err.body   = body;
      throw err;
    }
    return { status: res.status, body };
  } finally {
    clearTimeout(t);
    if (signal) signal.removeEventListener?.("abort", onUpstream);
  }
}

// Build the messageBody payload Graph expects, with safe defaults.
export function buildMessageBody({ message, contentType = "text", subject, importance }) {
  if (message == null || message === "") {
    throw new Error("message is required");
  }
  const payload = {
    body: {
      contentType: contentType === "html" ? "html" : "text",
      content:     String(message),
    },
  };
  if (subject)    payload.subject    = String(subject);
  if (importance && ["normal", "high", "urgent"].includes(importance)) {
    payload.importance = importance;
  }
  return payload;
}

// Helper for $top + $filter query strings.
export function buildListQuery({ top, filter }) {
  const qs = new URLSearchParams();
  if (top != null)             qs.set("$top",    String(Math.max(1, Math.min(50, Number(top) || 20))));
  if (filter && filter.trim()) qs.set("$filter", String(filter).trim());
  const s = qs.toString();
  return s ? `?${s}` : "";
}
