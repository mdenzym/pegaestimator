// api/src/functions/users.js
// GET  /api/users/me   current user's role  (any authenticated user)
// GET  /api/users      full user list        (Admin only)
// PUT  /api/users      replace user list     (Admin only)
//
// Identity comes from Azure AD — this table maps email → role only.

"use strict";

const { app }                            = require("@azure/functions");
const { withAuth }                       = require("../shared/auth");
const { queryAll, upsertItem, deleteItem } = require("../shared/cosmos");

// GET /api/users/me
app.http("users-me", {
  methods:   ["GET", "OPTIONS"],
  authLevel: "anonymous",
  route:     "users/me",
  handler:   withAuth(async (_req, _ctx, user, headers) => {
    const rows = await queryAll(
      "users",
      "SELECT c.role, c.displayName FROM c WHERE c.id = @id",
      [{ name: "@id", value: user.email.toLowerCase() }]
    );
    return {
      status: 200,
      headers,
      jsonBody: {
        email:       user.email,
        displayName: rows[0]?.displayName || user.name || user.email,
        role:        rows[0]?.role        || "User",
        username:    rows[0]?.displayName || user.name || user.email,
      },
    };
  }),
});

// GET /api/users  (Admin only)
app.http("users-list", {
  methods:   ["GET", "OPTIONS"],
  authLevel: "anonymous",
  route:     "users",
  handler:   withAuth(async (_req, _ctx, _user, headers) => {
    const rows = await queryAll(
      "users",
      "SELECT c.id, c.email, c.displayName, c.role, c.addedAt FROM c ORDER BY c.addedAt ASC"
    );
    return {
      status:   200,
      headers,
      jsonBody: rows.map(u => ({
        id:          u.id,
        email:       u.email,
        displayName: u.displayName || u.email,
        role:        u.role        || "User",
        username:    u.displayName || u.email,
      })),
    };
  }, { adminOnly: true }),
});

// PUT /api/users  (Admin only) — full replacement
app.http("users-put", {
  methods:   ["PUT", "OPTIONS"],
  authLevel: "anonymous",
  route:     "users",
  handler:   withAuth(async (req, _ctx, _user, headers) => {
    const incoming = await req.json();
    const now      = new Date().toISOString();

    // Delete all existing records (small table — safe full rebuild)
    const existing = await queryAll("users", "SELECT c.id FROM c");
    for (const u of existing) await deleteItem("users", u.id, u.id).catch(() => {});

    // Upsert new list
    for (const u of incoming) {
      const id = (u.email || "").toLowerCase();
      if (!id) continue;
      await upsertItem("users", {
        id,
        email:       id,
        displayName: u.displayName || u.username || id,
        role:        u.role        || "User",
        addedAt:     u.addedAt     || now,
      });
    }

    return { status: 200, headers, jsonBody: { saved: true, count: incoming.length } };
  }, { adminOnly: true }),
});
