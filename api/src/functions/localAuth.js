// api/src/functions/localAuth.js
// LOCAL-MODE-ONLY auth endpoints.
// POST /api/auth/login  — email + password → JWT
// POST /api/auth/seed   — create default admin user
//
// These endpoints only work when AUTH_MODE=local.
// When Cosmos DB is not configured, an in-memory store is used
// so the frontend can be developed without any cloud dependency.

"use strict";

const { app }  = require("@azure/functions");
const jwt      = require("jsonwebtoken");
const bcrypt   = require("bcryptjs");

const SECRET    = process.env.JWT_SECRET || "change-me";
const AUTH_MODE = (process.env.AUTH_MODE || "azure").toLowerCase();

// ── Storage abstraction: Cosmos if configured, else in-memory ────────────────
const cosmosConfigured =
  process.env.COSMOS_ENDPOINT &&
  !process.env.COSMOS_ENDPOINT.includes("YOUR_ACCOUNT");

let _memStore = {};   // keyed by email

async function dbGetUser(email) {
  if (cosmosConfigured) {
    const { getItem } = require("../shared/cosmos");
    return getItem("users", email, email);
  }
  return _memStore[email] || null;
}

async function dbUpsertUser(user) {
  if (cosmosConfigured) {
    const { upsertItem } = require("../shared/cosmos");
    return upsertItem("users", user);
  }
  _memStore[user.id] = user;
  return user;
}

function corsHeaders() {
  return {
    "Access-Control-Allow-Origin":  process.env.CORS_ORIGIN || "*",
    "Access-Control-Allow-Methods": "GET, POST, PUT, DELETE, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type, Authorization",
  };
}

// ── POST /api/auth/login ─────────────────────────────────────────────────────
app.http("auth-login", {
  methods:   ["POST", "OPTIONS"],
  authLevel: "anonymous",
  route:     "auth/login",
  handler:   async (req, context) => {
    const headers = corsHeaders();
    if (req.method === "OPTIONS") return { status: 204, headers };

    if (AUTH_MODE !== "local") {
      return {
        status: 403, headers,
        jsonBody: { message: "Local auth is disabled. Set AUTH_MODE=local to enable." },
      };
    }

    let body;
    try { body = await req.json(); } catch {
      return { status: 400, headers, jsonBody: { message: "Invalid JSON body." } };
    }

    const email    = (body.email    || "").toLowerCase().trim();
    const password = (body.password || "");

    if (!email || !password) {
      return { status: 400, headers, jsonBody: { message: "Email and password are required." } };
    }

    // Look up user
    const user = await dbGetUser(email);
    if (!user || !user.passwordHash) {
      context.log.warn(`Login failed: user not found — ${email}`);
      return { status: 401, headers, jsonBody: { message: "Invalid email or password. Did you seed the admin user first?" } };
    }

    // Compare password
    const match = await bcrypt.compare(password, user.passwordHash);
    if (!match) {
      context.log.warn(`Login failed: wrong password — ${email}`);
      return { status: 401, headers, jsonBody: { message: "Invalid email or password." } };
    }

    // Issue JWT (24 h expiry for local dev convenience)
    const token = jwt.sign(
      {
        sub:   email,
        email: email,
        name:  user.displayName || email,
        role:  user.role || "User",
      },
      SECRET,
      { expiresIn: "24h" }
    );

    context.log.info(`Local login OK: ${email} (${user.role})`);

    return {
      status: 200,
      headers,
      jsonBody: {
        token,
        user: {
          id:          email,
          email:       email,
          displayName: user.displayName || email,
          role:        user.role || "User",
        },
      },
    };
  },
});

// ── POST /api/auth/seed ──────────────────────────────────────────────────────
// Creates a default admin user for first-time local setup.
app.http("auth-seed", {
  methods:   ["POST", "OPTIONS"],
  authLevel: "anonymous",
  route:     "auth/seed",
  handler:   async (req, context) => {
    const headers = corsHeaders();
    if (req.method === "OPTIONS") return { status: 204, headers };

    if (AUTH_MODE !== "local") {
      return {
        status: 403, headers,
        jsonBody: { message: "Seed is only available in local auth mode." },
      };
    }

    const adminEmail = "admin@cognizant.com";

    // Check if admin already exists
    const existing = await dbGetUser(adminEmail);
    if (existing) {
      return {
        status: 200, headers,
        jsonBody: { message: "Admin user already exists. Use admin@cognizant.com / Admin123!" },
      };
    }

    // Hash the default password
    const hash = await bcrypt.hash("Admin123!", 10);

    await dbUpsertUser({
      id:           adminEmail,
      email:        adminEmail,
      displayName:  "Admin User",
      role:         "Admin",
      passwordHash: hash,
      addedAt:      new Date().toISOString(),
    });

    context.log.info(`Seeded default admin user: admin@cognizant.com (${cosmosConfigured ? "Cosmos" : "in-memory"})`);

    return {
      status: 201, headers,
      jsonBody: { message: "Admin user created: admin@cognizant.com / Admin123!" },
    };
  },
});
