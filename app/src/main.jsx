// frontend/src/main.jsx
import React from "react";
import ReactDOM from "react-dom/client";
import { isLocalAuth } from "./authMode";
import App from "./PegaEstimator";

const root = ReactDOM.createRoot(document.getElementById("root"));

if (isLocalAuth) {
  // ── Local auth mode: skip MSAL entirely ──
  root.render(
    <React.StrictMode>
      <App />
    </React.StrictMode>
  );
} else {
  // ── Azure AD mode: initialise MSAL before rendering ──
  const { MsalProvider }  = await import("@azure/msal-react");
  const { msalInstance, initMsal, msalConfigValid } = await import("./msalConfig");

  if (!msalConfigValid) {
    root.render(
      <div style={{
        minHeight:"100vh", display:"flex", alignItems:"center", justifyContent:"center",
        background:"#f4f6fb", fontFamily:"'Inter','Segoe UI',sans-serif"
      }}>
        <div style={{
          background:"#fff", borderRadius:16, padding:"44px 48px", maxWidth:520,
          textAlign:"center", boxShadow:"0 8px 40px rgba(0,51,160,0.12)"
        }}>
          <div style={{ fontSize:40, marginBottom:12 }}>⚙️</div>
          <h2 style={{ color:"#0033A0", marginBottom:12 }}>MSAL Configuration Missing</h2>
          <p style={{ color:"#374868", fontSize:14, lineHeight:1.7 }}>
            Create <code style={{background:"#edf2fb",padding:"2px 6px",borderRadius:4}}>app/.env.local</code> with
            your Azure App Registration values, or set <code style={{background:"#edf2fb",padding:"2px 6px",borderRadius:4}}>VITE_AUTH_MODE=local</code> to
            use local email/password auth.
          </p>
          <pre style={{
            background:"#0d1429", color:"#a8c4f8", borderRadius:8, padding:16,
            textAlign:"left", fontSize:12, margin:"16px 0", overflowX:"auto"
          }}>{`VITE_AUTH_MODE=local          # or "azure"
VITE_MSAL_CLIENT_ID=<your-client-id>
VITE_MSAL_TENANT_ID=<your-tenant-id>`}</pre>
          <p style={{ color:"#7a8db0", fontSize:12 }}>
            Then restart the dev server (<code>npm run dev</code>).
          </p>
        </div>
      </div>
    );
  } else {
    await initMsal();
    root.render(
      <React.StrictMode>
        <MsalProvider instance={msalInstance}>
          <App />
        </MsalProvider>
      </React.StrictMode>
    );
  }
}
