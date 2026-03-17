// frontend/src/msalConfig.js
// Single MSAL instance shared across the app.
// Environment variables (VITE_MSAL_*) are injected at Vite build time and
// are safe to expose in the browser — they identify the app, not a secret.

import { PublicClientApplication } from "@azure/msal-browser";

const clientId = import.meta.env.VITE_MSAL_CLIENT_ID  || "";
const tenantId = import.meta.env.VITE_MSAL_TENANT_ID  || "";
const authority =
  import.meta.env.VITE_MSAL_AUTHORITY ||
  `https://login.microsoftonline.com/${tenantId}`;

// Guard: warn early if MSAL env vars are missing / placeholder
export const msalConfigValid =
  clientId && tenantId &&
  !clientId.startsWith("00000000") &&
  !tenantId.startsWith("00000000");

const msalConfig = {
  auth: {
    clientId,
    authority,
    redirectUri:               window.location.origin,
    postLogoutRedirectUri:     window.location.origin,
    navigateToLoginRequestUrl: true,
  },
  cache: {
    cacheLocation:          "sessionStorage",
    storeAuthStateInCookie: false,
  },
};

// Scopes required by the React app:
//   openid / profile / email — identity
//   api://{clientId}/Estimation.ReadWrite — calls to Azure Functions
export const apiScopes = {
  scopes: [
    "openid",
    "profile",
    "email",
    `api://${clientId}/Estimation.ReadWrite`,
  ],
};

export const loginRequest = { scopes: ["openid", "profile", "email"] };

// Singleton — created once, imported everywhere
export const msalInstance = new PublicClientApplication(msalConfig);

// Handle redirect callback and pre-set active account if already signed in
export async function initMsal() {
  await msalInstance.initialize();
  await msalInstance.handleRedirectPromise().catch(console.error);
  const accounts = msalInstance.getAllAccounts();
  if (accounts.length > 0) msalInstance.setActiveAccount(accounts[0]);
}
