// app/src/authMode.js
// Central auth-mode flag and helpers shared across the frontend.
// VITE_AUTH_MODE = "local" → email/password login against /api/auth/login
// VITE_AUTH_MODE = "azure" → full MSAL / Azure AD SSO

export const AUTH_MODE = (import.meta.env.VITE_AUTH_MODE || "azure").toLowerCase();
export const isLocalAuth = AUTH_MODE === "local";

// ── Token storage (local mode only) ──────────────────────────────────────────
const TOKEN_KEY = "pe_local_token";

export function getLocalToken() {
  return sessionStorage.getItem(TOKEN_KEY) || "";
}

export function setLocalToken(token) {
  sessionStorage.setItem(TOKEN_KEY, token);
}

export function clearLocalToken() {
  sessionStorage.removeItem(TOKEN_KEY);
}

// ── Fetch wrapper: attaches Bearer token for local auth ──────────────────────
// In Azure mode the MSAL interceptor handles tokens, so this is a passthrough.
export async function apiFetch(url, options = {}) {
  const headers = { ...options.headers };
  if (isLocalAuth) {
    const t = getLocalToken();
    if (t) headers["Authorization"] = `Bearer ${t}`;
  }
  return fetch(url, { ...options, headers });
}
