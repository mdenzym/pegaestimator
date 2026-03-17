// api/src/functions/admin.js
// GET /api/admin/config   any authenticated user (needed at app startup)
// PUT /api/admin/config   Admin role only

"use strict";

const { app }                 = require("@azure/functions");
const { withAuth }            = require("../shared/auth");
const { getItem, upsertItem } = require("../shared/cosmos");

const DOC_ID = "global";

app.http("admin-config-get", {
  methods:   ["GET", "OPTIONS"],
  authLevel: "anonymous",
  route:     "admin/config",
  handler:   withAuth(async (_req, _ctx, _user, headers) => {
    const doc = await getItem("adminConfig", DOC_ID);
    return { status: 200, headers, jsonBody: doc?.config ?? null };
  }),
});

app.http("admin-config-put", {
  methods:   ["PUT", "OPTIONS"],
  authLevel: "anonymous",
  route:     "admin/config",
  handler:   withAuth(async (req, _ctx, user, headers) => {
    const cfg = await req.json();
    await upsertItem("adminConfig", {
      id:        DOC_ID,
      config:    cfg,
      updatedAt: new Date().toISOString(),
      updatedBy: user.email,
    });
    return { status: 200, headers, jsonBody: { saved: true } };
  }, { adminOnly: true }),
});
