// app/src/LocalSignInScreen.jsx
// Shown when VITE_AUTH_MODE=local.
// Email / password form → POST /api/auth/login → receives JWT → resolves user.

import { useState } from "react";
import { setLocalToken } from "./authMode";

const BRAND_BLUE = "#0033A0";
const BRAND_ORA  = "#FF6600";

export default function LocalSignInScreen({ onUserResolved }) {
  const [email, setEmail]       = useState("");
  const [password, setPassword] = useState("");
  const [busy, setBusy]         = useState(false);
  const [errMsg, setErrMsg]     = useState("");
  const [showSeed, setShowSeed] = useState(false);
  const [seedMsg, setSeedMsg]   = useState("");

  const handleLogin = async (e) => {
    e.preventDefault();
    setErrMsg("");
    if (!email || !password) { setErrMsg("Email and password are required."); return; }
    setBusy(true);
    try {
      const res = await fetch("/api/auth/login", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ email, password }),
      });
      let data;
      try { data = await res.json(); } catch {
        setErrMsg("API not reachable. Start the backend: cd api && npm start");
        setBusy(false);
        return;
      }
      if (!res.ok) { setErrMsg(data.message || "Login failed."); setBusy(false); return; }
      // Store token and resolve user
      setLocalToken(data.token);
      onUserResolved({
        id:          data.user.id,
        email:       data.user.email,
        username:    data.user.displayName || data.user.email,
        displayName: data.user.displayName || data.user.email,
        role:        data.user.role || "User",
        initials:    (data.user.displayName || data.user.email)
                       .split(" ").map(w => w[0]).join("").slice(0, 2).toUpperCase(),
      });
    } catch (err) {
      setErrMsg(err.message || "Network error.");
    }
    setBusy(false);
  };

  const handleSeed = async () => {
    setSeedMsg("");
    try {
      const res = await fetch("/api/auth/seed", { method: "POST" });
      let data;
      try { data = await res.json(); } catch {
        setSeedMsg("API not reachable. Start the backend: cd api && npm start");
        return;
      }
      setSeedMsg(data.message || "Seed complete.");
    } catch (err) {
      setSeedMsg("Seed failed: " + err.message);
    }
  };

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
    sub:      { color: "#7a8db0", fontSize: 13, lineHeight: 1.6, marginBottom: 24 },
    input: {
      width: "100%", padding: "11px 14px", fontSize: 14, borderRadius: 8,
      border: "1.5px solid #c0cde0", outline: "none", marginBottom: 12,
      fontFamily: "inherit",
    },
    btn: {
      width: "100%", padding: "13px 0", fontSize: 14, fontWeight: 700,
      background: `linear-gradient(135deg,${BRAND_BLUE},#0055cc)`,
      border: "none", borderRadius: 9, color: "#fff", cursor: "pointer",
      boxShadow: "0 4px 14px rgba(0,51,160,0.35)",
      opacity: busy ? 0.65 : 1,
      marginTop: 4,
    },
    err: {
      background: "#fef2f2", border: "1px solid #fca5a5", color: "#b91c1c",
      borderRadius: 7, padding: "9px 12px", fontSize: 12,
      marginBottom: 12, textAlign: "left",
    },
    info: {
      background: "#f0fdf4", border: "1px solid #86efac", color: "#166534",
      borderRadius: 7, padding: "9px 12px", fontSize: 12,
      marginBottom: 12, textAlign: "left",
    },
    modeBadge: {
      display: "inline-block", background: "#fef3c7", color: "#92400e",
      fontSize: 10, fontWeight: 700, padding: "3px 10px", borderRadius: 20,
      marginBottom: 18, letterSpacing: "0.04em",
    },
    seedLink: {
      color: "#7a8db0", fontSize: 11, marginTop: 14, cursor: "pointer",
      textDecoration: "underline", background: "none", border: "none",
      fontFamily: "inherit",
    },
    foot: { color: "#b0bec8", fontSize: 10, marginTop: 18 },
  };

  return (
    <div style={s.page}>
      <div style={s.card}>
        {/* Logo */}
        <div style={s.logoWrap}>
          <span style={{ color: "#fff", fontWeight: 900, fontSize: 26 }}>C</span>
          <div style={s.dot} />
        </div>
        <div style={s.label}>Cognizant Technology Solutions</div>
        <div style={s.title}>Pega Estimator</div>
        <div style={s.modeBadge}>🔧 LOCAL DEV MODE</div>
        <div style={s.sub}>
          Sign in with your local dev account.<br />
          Azure AD SSO is disabled in this mode.
        </div>

        {errMsg && <div style={s.err}>⚠ {errMsg}</div>}

        <form onSubmit={handleLogin}>
          <input
            style={s.input} type="email" placeholder="Email address"
            value={email} onChange={e => setEmail(e.target.value)}
            autoComplete="email" autoFocus
          />
          <input
            style={s.input} type="password" placeholder="Password"
            value={password} onChange={e => setPassword(e.target.value)}
            autoComplete="current-password"
          />
          <button style={s.btn} type="submit" disabled={busy}>
            {busy ? "Signing in…" : "Sign in"}
          </button>
        </form>

        {/* Seed helper */}
        <button style={s.seedLink} onClick={() => setShowSeed(!showSeed)}>
          First time? Seed default admin account
        </button>
        {showSeed && (
          <div style={{ marginTop: 10 }}>
            <button
              onClick={handleSeed}
              style={{
                ...s.btn,
                background: "linear-gradient(135deg,#FF6600,#e65c00)",
                fontSize: 12, padding: "10px 0",
              }}
            >
              Seed Admin User
            </button>
            {seedMsg && <div style={s.info}>{seedMsg}</div>}
            <div style={{ color: "#7a8db0", fontSize: 11, marginTop: 6 }}>
              Creates <b>admin@cognizant.com</b> / <b>Admin123!</b>
            </div>
          </div>
        )}

        <div style={s.foot}>Local development mode — no Azure AD required</div>
      </div>
    </div>
  );
}
