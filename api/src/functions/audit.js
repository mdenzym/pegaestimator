// api/src/functions/audit.js
// GET  /api/audit?limit=N   retrieve log  (Admin only)
// POST /api/audit            append entry  (any authenticated user)

"use strict";

const { app }                 = require("@azure/functions");
const { withAuth }            = require("../shared/auth");
const { queryAll, upsertItem } = require("../shared/cosmos");
const { randomUUID }          = require("crypto");

app.http("audit-get", {
  methods:   ["GET", "OPTIONS"],
  authLevel: "anonymous",
  route:     "audit",
  handler:   withAuth(async (req, _ctx, _user, headers) => {
    const limit = Math.min(
      parseInt(req.query?.get?.("limit") ?? req.query?.limit ?? "500", 10),
      2000
    );
    const rows = await queryAll(
      "auditLog",
      `SELECT TOP ${limit} * FROM c ORDER BY c.timestamp DESC`
    );
    return { status: 200, headers, jsonBody: rows };
  }, { adminOnly: true }),
});

app.http("audit-post", {
  methods:   ["POST", "OPTIONS"],
  authLevel: "anonymous",
  route:     "audit",
  handler:   withAuth(async (req, _ctx, user, headers) => {
    const body = await req.json();
    await upsertItem("auditLog", {
      id:             randomUUID(),
      timestamp:      new Date().toISOString(),
      userEmail:      user.email             || body.userEmail      || "",
      userName:       user.name              || body.userName       || "",
      action:         body.action            || "",
      estimationId:   body.estimationId      || "",
      estimationName: body.estimationName    || "",
      details:        body.details           || "",
    });
    return { status: 201, headers, jsonBody: { ok: true } };
  }),
});
