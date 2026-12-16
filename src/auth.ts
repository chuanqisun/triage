const CLIENT_ID = "321d01ed-8253-4ba6-bb94-4e9902b4b698";
const OAUTH_BASE = "https://login.microsoftonline.com/consumers/oauth2/v2.0";
const REDIRECT_URI = `${window.location.origin}${import.meta.env.BASE_URL}`;
const SCOPES = "Tasks.ReadWrite offline_access User.Read";
const TOKEN_KEY = "ms_graph_oauth_tokens";
const PKCE_KEY = "ms_graph_oauth_pkce";

export interface StoredTokens {
  accessToken: string;
  refreshToken: string | null;
  expiresAt: number;
  scope?: string;
}

interface TokenResp {
  access_token: string;
  refresh_token?: string;
  expires_in?: number;
  scope?: string;
}

export async function apiFetch(url: string, init?: RequestInit): Promise<Response> {
  const res = await fetch(url, init);
  if (res.ok) return res;
  let msg = `HTTP ${res.status}`;
  try {
    const data = (await res.json()) as Record<string, unknown>;
    const err = data.error as { code?: string; message?: string } | string | undefined;
    msg =
      (typeof err === "object"
        ? [err.code, err.message].filter(Boolean).join(": ")
        : (data.error_description as string) || err) || msg;
  } catch {
    // Non-JSON error body
  }
  throw Object.assign(new Error(msg), { status: res.status });
}

export async function jsonFetch<T>(url: string, init?: RequestInit): Promise<T> {
  return (await (await apiFetch(url, init)).json()) as T;
}

const b64url = (b: Uint8Array) =>
  btoa(String.fromCharCode(...b)).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");

const saveTokens = (d: TokenResp, prev?: StoredTokens): StoredTokens => {
  const tokens: StoredTokens = {
    accessToken: d.access_token,
    refreshToken: d.refresh_token ?? prev?.refreshToken ?? null,
    expiresAt: Date.now() + (d.expires_in ?? 3600) * 1000,
    scope: d.scope ?? prev?.scope,
  };
  localStorage.setItem(TOKEN_KEY, JSON.stringify(tokens));
  return tokens;
};

const postToken = (params: Record<string, string>) =>
  jsonFetch<TokenResp>(`${OAUTH_BASE}/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ client_id: CLIENT_ID, scope: SCOPES, ...params }).toString(),
  });

export function getStoredTokens(): StoredTokens | null {
  try {
    const raw = localStorage.getItem(TOKEN_KEY);
    return raw ? (JSON.parse(raw) as StoredTokens) : null;
  } catch {
    return null;
  }
}

export function clearTokens() {
  localStorage.removeItem(TOKEN_KEY);
  sessionStorage.removeItem(PKCE_KEY);
}

export async function startSignIn() {
  const verifier = b64url(crypto.getRandomValues(new Uint8Array(64)));
  const state = b64url(crypto.getRandomValues(new Uint8Array(16)));
  const challenge = b64url(
    new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier)))
  );
  sessionStorage.setItem(PKCE_KEY, JSON.stringify({ verifier, state }));
  const params = new URLSearchParams({
    client_id: CLIENT_ID,
    response_type: "code",
    redirect_uri: REDIRECT_URI,
    response_mode: "query",
    scope: SCOPES,
    prompt: "consent",
    state,
    code_challenge: challenge,
    code_challenge_method: "S256",
  });
  window.location.href = `${OAUTH_BASE}/authorize?${params}`;
}

export async function handleOAuthCallback(): Promise<StoredTokens | null> {
  const params = new URLSearchParams(window.location.search);
  const [error, code] = [params.get("error"), params.get("code")];
  if (!error && !code) return null;

  window.history.replaceState({}, document.title, window.location.pathname);
  if (error) throw new Error(params.get("error_description") || error);

  const saved = sessionStorage.getItem(PKCE_KEY);
  sessionStorage.removeItem(PKCE_KEY);
  if (!saved) throw new Error("Missing PKCE session state. Try signing in again.");

  const { verifier, state } = JSON.parse(saved) as { verifier: string; state: string };
  if (params.get("state") !== state) throw new Error("OAuth state mismatch. Try signing in again.");

  return saveTokens(
    await postToken({
      grant_type: "authorization_code",
      code: code!,
      redirect_uri: REDIRECT_URI,
      code_verifier: verifier,
    })
  );
}

export async function getAccessToken(forceRefresh = false): Promise<string> {
  const tokens = getStoredTokens();
  if (!tokens?.accessToken) throw new Error("Not signed in.");
  if (!forceRefresh && Date.now() < tokens.expiresAt - 60_000) return tokens.accessToken;
  if (!tokens.refreshToken) throw new Error("Session expired. Please sign in again.");
  return saveTokens(
    await postToken({ grant_type: "refresh_token", refresh_token: tokens.refreshToken }),
    tokens
  ).accessToken;
}
