// api/src/shared/auth.js
// Validates auth tokens on every API request.
//
// AUTH_MODE=local  → verifies local JWT signed with JWT_SECRET
// AUTH_MODE=azure  → verifies Azure AD JWT via jwks-rsa / SWA headers
//
// In Azure Static Web Apps: the SWA edge validates the token and injects
// x-ms-client-principal — we trust that (already validated at CDN).
//
// Standalone / local dev: we verify the Bearer token directly.

"use strict";

const jwt     = require("jsonwebtoken");
const jwksRsa = require("jwks-rsa");

const AUTH_MODE  = (process.env.AUTH_MODE || "azure").toLowerCase();
const JWT_SECRET = process.env.JWT_SECRET || "";
const TENANT     = process.env.AZURE_TENANT_ID || "";
const CLIENT     = process.env.AZURE_CLIENT_ID || "";

// JWKS client — caches keys, rate-limited
const jwks = jwksRsa({
  jwksUri:               `https://login.microsoftonline.com/${TENANT}/discovery/v2.0/keys`,
  cache:                  true,
  rateLimit:              true,
  jwksRequestsPerMinute:  5,
});

function getKey(header, cb) {
  jwks.getSigningKey(header.kid, (err, key) =>
    err ? cb(err) : cb(null, key.getPublicKey())
  );
}

function verifyBearer(token) {
  return new Promise((resolve, reject) =>
    jwt.verify(token, getKey, {
      audience: [`api://${CLIENT}`, CLIENT],
      issuer:   `https://login.microsoftonline.com/${TENANT}/v2.0`,
    }, (err, decoded) => err ? reject(err) : resolve(decoded))
  );
}

// Parse the Azure SWA principal header (base64-encoded JSON)
function parseSwaHeader(req) {
  const raw = req.headers?.["x-ms-client-principal"] || "";
  if (!raw) return null;
  try {
    const obj = JSON.parse(Buffer.from(raw, "base64").toString("utf8"));
    const claims = {};
    (obj.claims || []).forEach(c => { claims[c.typ] = c.val; });
    return {
      email: obj.userDetails
        || claims["http://schemas.xmlsoap.org/ws/2005/05/identity/claims/emailaddress"]
        || claims["preferred_username"]
        || "",
      name: claims["name"]
        || claims["http://schemas.xmlsoap.org/ws/2005/05/identity/claims/name"]
        || obj.userDetails
        || "",
      id: obj.userId || "",
    };
  } catch { return null; }
}

// ── Local JWT verification (symmetric HS256) ──────────────────────────────
function verifyLocalToken(token) {
  return new Promise((resolve, reject) =>
    jwt.verify(token, JWT_SECRET, (err, decoded) =>
      err ? reject(err) : resolve(decoded)
    )
  );
}

// Returns { email, name, id } or throws an error with .status set
async function requireAuth(request) {
  // 1. Azure SWA principal header (trusted edge-validated)
  const swa = parseSwaHeader(request);
  if (swa?.email) return swa;

  // 2. Bearer token
  const auth  = request.headers?.["authorization"] || "";
  const token = auth.replace(/^Bearer\s+/i, "").trim();
  if (!token) throw Object.assign(new Error("Authentication required."), { status: 401 });

  try {
    if (AUTH_MODE === "local") {
      // ── Local mode: verify symmetric JWT ──
      const d = await verifyLocalToken(token);
      return {
        email: d.email || d.sub || "",
        name:  d.name  || "",
        id:    d.sub   || d.email || "",
        role:  d.role  || "User",
      };
    } else {
      // ── Azure AD mode: verify via JWKS ──
      const d = await verifyBearer(token);
      return {
        email: d.preferred_username || d.email || "",
        name:  d.name  || "",
        id:    d.oid   || d.sub || "",
      };
    }
  } catch (e) {
    throw Object.assign(new Error(`Token invalid: ${e.message}`), { status: 401 });
  }
}

// Checks users container — throws 403 if not Admin
// In local mode, the JWT already contains the role claim, but we still
// verify against Cosmos as the source of truth (when available).
async function requireAdmin(request) {
  const user = await requireAuth(request);

  // In local mode with role already in JWT, trust it if Cosmos isn't reachable
  let role = user.role || "User";
  try {
    const { queryAll } = require("./cosmos");
    const rows = await queryAll("users",
      "SELECT c.role FROM c WHERE c.id = @id",
      [{ name: "@id", value: user.email.toLowerCase() }]
    );
    if (rows.length) role = rows[0].role;
  } catch {
    // Cosmos unavailable — fall back to JWT role claim (local mode)
  }

  if (role !== "Admin") {
    throw Object.assign(new Error("Admin role required."), { status: 403 });
  }
  return { ...user, role: "Admin" };
}

// Standard CORS headers
function corsHeaders() {
  return {
    "Access-Control-Allow-Origin":  process.env.CORS_ORIGIN || "*",
    "Access-Control-Allow-Methods": "GET, POST, PUT, DELETE, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type, Authorization",
  };
}

// Higher-order handler: adds CORS, auth, and structured error responses
function withAuth(handler, { adminOnly = false } = {}) {
  return async (request, context) => {
    const headers = corsHeaders();
    if (request.method === "OPTIONS") return { status: 204, headers };
    try {
      const user = adminOnly
        ? await requireAdmin(request)
        : await requireAuth(request);
      return await handler(request, context, user, headers);
    } catch (e) {
      const status = e.status || 500;
      context.log.error(`Auth error [${status}]: ${e.message}`);
      return { status, headers, jsonBody: { message: e.message } };
    }
  };
}

module.exports = { requireAuth, requireAdmin, withAuth };
