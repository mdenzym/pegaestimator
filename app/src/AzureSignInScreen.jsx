// frontend/src/AzureSignInScreen.jsx
// Shown while the user is unauthenticated or while the session is being resolved.
// Triggers MSAL loginRedirect (Cognizant SSO) and fetches the user's app role
// from GET /api/users/me once the token is available.
// Calls onUserResolved(user) to hand off to the main App.

import { useState, useEffect } from "react";
import { useMsal } from "@azure/msal-react";
import { loginRequest, apiScopes } from "./msalConfig";

const BRAND_BLUE = "#0033A0";
const BRAND_NAV  = "#001F5B";
const BRAND_ORA  = "#FF6600";

async function fetchMyRole(token) {
  try {
    const res = await fetch("/api/users/me", {
      headers: { Authorization: `Bearer ${token}` },
    });
    if (!res.ok) return "User";
    const data = await res.json();
    return data.role || "User";
  } catch { return "User"; }
}

export default function AzureSignInScreen({ onUserResolved }) {
  const { instance, accounts, inProgress } = useMsal();
  const [status,  setStatus]  = useState("idle"); // idle | resolving | error
  const [errMsg,  setErrMsg]  = useState("");

  // If an account already exists in the session (e.g. redirect returned),
  // acquire a token silently and resolve the user without showing any UI.
  useEffect(() => {
    if (!accounts.length || status !== "idle") return;
    setStatus("resolving");
    (async () => {
      try {
        const { accessToken } = await instance.acquireTokenSilent({
          ...apiScopes,
          account: accounts[0],
        });
        const acc   = accounts[0];
        const email = acc.username || acc.idTokenClaims?.email || "";
        const name  = acc.name     || acc.idTokenClaims?.name  || email;
        const role  = await fetchMyRole(accessToken);
        onUserResolved({
          id:          acc.homeAccountId,
          email,
          username:    name,
          displayName: name,
          role,
          initials: name.split(" ").map(w => w[0]).join("").slice(0, 2).toUpperCase(),
        });
      } catch (e) {
        // Silent failed (consent needed?) — fall back to showing the sign-in button
        setStatus("idle");
        setErrMsg(e.message?.includes("interaction") ? "" : e.message);
      }
    })();
  }, [accounts]);

  const handleSignIn = () => {
    setErrMsg("");
    instance.loginRedirect(loginRequest).catch(e => {
      setErrMsg(e.message);
      setStatus("idle");
    });
  };

  const busy = status === "resolving" || inProgress !== "none";

  const s = {
    page: {
      minHeight: "100vh", display: "flex", alignItems: "center",
      justifyContent: "center", background: "#f4f6fb",
      fontFamily: "'Inter','Segoe UI',sans-serif",
    },
    card: {
      background: "#fff", borderRadius: 16, padding: "44px 48px",
      maxWidth: 420, width: "100%", textAlign: "center",
      boxShadow: "0 8px 40px rgba(0,51,160,0.12), 0 0 0 1px #d1dae8",
    },
    logoWrap: {
      width: 56, height: 56, borderRadius: "50%", margin: "0 auto 18px",
      background: `linear-gradient(135deg,${BRAND_BLUE},#0066CC)`,
      display: "flex", alignItems: "center", justifyContent: "center",
      position: "relative",
    },
    dot: {
      position: "absolute", bottom: 1, right: 1, width: 15, height: 15,
      borderRadius: "50%", background: BRAND_ORA, border: "2px solid #fff",
    },
    label: {
      color: BRAND_BLUE, fontWeight: 800, fontSize: 10,
      letterSpacing: "0.12em", textTransform: "uppercase", marginBottom: 6,
    },
    title:    { color: "#0d1429", fontWeight: 800, fontSize: 22, marginBottom: 8 },
    sub:      { color: "#7a8db0", fontSize: 13, lineHeight: 1.6, marginBottom: 28 },
    btn: {
      width: "100%", padding: "13px 0", fontSize: 14, fontWeight: 700,
      background: `linear-gradient(135deg,${BRAND_BLUE},#0055cc)`,
      border: "none", borderRadius: 9, color: "#fff", cursor: "pointer",
      boxShadow: `0 4px 14px rgba(0,51,160,0.35)`,
      opacity: busy ? 0.65 : 1,
    },
    err: {
      background: "#fef2f2", border: "1px solid #fca5a5", color: "#b91c1c",
      borderRadius: 7, padding: "9px 12px", fontSize: 12,
      marginBottom: 16, textAlign: "left",
    },
    spinner: {
      display: "inline-block", width: 30, height: 30,
      border: "3px solid #dbe4f0", borderTopColor: BRAND_BLUE,
      borderRadius: "50%", animation: "pe-spin 0.8s linear infinite",
      margin: "0 auto 14px",
    },
    foot: { color: "#b0bec8", fontSize: 10, marginTop: 18 },
  };

  if (busy) {
    return (
      <div style={s.page}>
        <div style={s.card}>
          <style>{"@keyframes pe-spin{to{transform:rotate(360deg)}}"}</style>
          <div style={s.spinner} />
          <div style={{ color: "#7a8db0", fontSize: 13 }}>
            {status === "resolving" ? "Loading your profile…" : "Redirecting to sign-in…"}
          </div>
        </div>
      </div>
    );
  }

  return (
    <div style={s.page}>
      <style>{"@keyframes pe-spin{to{transform:rotate(360deg)}}"}</style>
      <div style={s.card}>
        <div style={s.logoWrap}>
          <span style={{ color: "#fff", fontWeight: 900, fontSize: 26 }}>C</span>
          <div style={s.dot} />
        </div>
        <div style={s.label}>Cognizant Technology Solutions</div>
        <div style={s.title}>Pega Estimator</div>
        <div style={s.sub}>
          Sign in with your Cognizant account to access the Pega Sizing &amp; Estimation Tool.
        </div>
        {errMsg && <div style={s.err}>⚠ {errMsg}</div>}
        <button style={s.btn} onClick={handleSignIn} disabled={busy}>
          Sign in with Cognizant
        </button>
        <div style={s.foot}>Secured by Microsoft Azure Active Directory</div>
      </div>
    </div>
  );
}
