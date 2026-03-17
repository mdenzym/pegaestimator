// api/src/functions/estimations.js
// GET    /api/estimations        list index (id, name, meta — no snapshot)
// GET    /api/estimations/{id}   return full snapshot
// PUT    /api/estimations/{id}   create or update
// DELETE /api/estimations/{id}   hard delete

"use strict";

const { app }                            = require("@azure/functions");
const { withAuth }                       = require("../shared/auth");
const { queryAll, getItem, upsertItem, deleteItem } = require("../shared/cosmos");

// GET /api/estimations
app.http("estimations-list", {
  methods:   ["GET", "OPTIONS"],
  authLevel: "anonymous",
  route:     "estimations",
  handler:   withAuth(async (_req, _ctx, _user, headers) => {
    const rows = await queryAll(
      "estimations",
      "SELECT c.id, c.name, c.customerName, c.pegaVersion, c.archetype, c.savedAt, c.savedBy, c.lastModified FROM c ORDER BY c.savedAt DESC"
    );
    return { status: 200, headers, jsonBody: rows };
  }),
});

// GET /api/estimations/{id}
app.http("estimations-get", {
  methods:   ["GET", "OPTIONS"],
  authLevel: "anonymous",
  route:     "estimations/{id}",
  handler:   withAuth(async (req, _ctx, _user, headers) => {
    const doc = await getItem("estimations", req.params.id);
    if (!doc) return { status: 404, headers, jsonBody: { message: "Estimation not found." } };
    return { status: 200, headers, jsonBody: doc.snapshot };
  }),
});

// PUT /api/estimations/{id}
app.http("estimations-save", {
  methods:   ["PUT", "OPTIONS"],
  authLevel: "anonymous",
  route:     "estimations/{id}",
  handler:   withAuth(async (req, _ctx, user, headers) => {
    const { name, snapshot }  = await req.json();
    const { id }              = req.params;
    const now                 = new Date().toISOString();
    const p                   = snapshot?.project || {};

    await upsertItem("estimations", {
      id,
      name:         name             || "",
      customerName: p.customerName   || "",
      pegaVersion:  p.pegaVersion    || "",
      archetype:    p.archetype      || "",
      savedAt:      now,
      lastModified: now,
      savedBy:      user.email,
      snapshot,   // full snapshot stored here; excluded from index queries
    });

    return { status: 200, headers, jsonBody: { id, name, savedAt: now } };
  }),
});

// DELETE /api/estimations/{id}
app.http("estimations-delete", {
  methods:   ["DELETE", "OPTIONS"],
  authLevel: "anonymous",
  route:     "estimations/{id}",
  handler:   withAuth(async (req, _ctx, _user, headers) => {
    await deleteItem("estimations", req.params.id);
    return { status: 204, headers };
  }),
});
