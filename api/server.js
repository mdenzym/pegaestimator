// api/server.js
// Simple Express server — drop-in replacement for Azure Functions local dev.
// Start with: node server.js  (or npm start)
// Same routes, same auth, same in-memory/Cosmos storage as the Functions version.
"use strict";

// ── Load local.settings.json into process.env ─────────────────────────────────
try {
  const fs   = require("fs");
  const path = require("path");
  const raw  = fs.readFileSync(path.join(__dirname, "local.settings.json"), "utf-8");
  const s    = JSON.parse(raw.replace(/^\uFEFF/, "")); // strip BOM if present
  let loaded = 0;
  Object.entries(s.Values || {}).forEach(([k, v]) => { if (!process.env[k]) { process.env[k] = String(v); loaded++; } });
  console.log(`[config] Loaded ${loaded} vars from local.settings.json`);
} catch (e) {
  console.warn("[config] Could not load local.settings.json:", e.message);
}

const express        = require("express");
const jwt            = require("jsonwebtoken");
const bcrypt         = require("bcryptjs");
const multer         = require("multer");
const { randomUUID } = require("crypto");

const PORT      = parseInt(process.env.PORT || process.env.LocalHttpPort || "7071", 10);
const SECRET    = process.env.JWT_SECRET || "change-me";
const AUTH_MODE = (process.env.AUTH_MODE || "azure").toLowerCase();

// ── Storage: Cosmos when configured, else in-memory ──────────────────────────
const cosmosConfigured =
  !!process.env.COSMOS_ENDPOINT && !process.env.COSMOS_ENDPOINT.includes("YOUR_ACCOUNT");

let _cosmos;
const cosmos = () => { if (!_cosmos) _cosmos = require("./src/shared/cosmos"); return _cosmos; };

const mem = { users: {}, estimations: {}, adminConfig: null, auditLog: [] };

const db = {
  async getUser(email) {
    return cosmosConfigured ? cosmos().getItem("users", email, email) : (mem.users[email] || null);
  },
  async upsertUser(u) {
    if (cosmosConfigured) return cosmos().upsertItem("users", u);
    mem.users[u.id] = u;
  },
  async listUsers() {
    return cosmosConfigured
      ? cosmos().queryAll("users", "SELECT c.id,c.email,c.displayName,c.role,c.addedAt FROM c ORDER BY c.addedAt ASC")
      : Object.values(mem.users);
  },
  async replaceUsers(list) {
    if (cosmosConfigured) {
      const old = await cosmos().queryAll("users", "SELECT c.id FROM c");
      for (const u of old) await cosmos().deleteItem("users", u.id, u.id).catch(() => {});
      for (const u of list) await cosmos().upsertItem("users", u);
    } else {
      mem.users = {};
      for (const u of list) mem.users[u.id] = u;
    }
  },
  async listEstimations() {
    if (cosmosConfigured)
      return cosmos().queryAll("estimations",
        "SELECT c.id,c.name,c.customerName,c.pegaVersion,c.archetype,c.savedAt,c.savedBy,c.lastModified FROM c ORDER BY c.savedAt DESC");
    return Object.values(mem.estimations).map(
      ({ id, name, customerName, pegaVersion, archetype, savedAt, savedBy, lastModified }) =>
        ({ id, name, customerName, pegaVersion, archetype, savedAt, savedBy, lastModified })
    );
  },
  async getEstimation(id) {
    return cosmosConfigured ? cosmos().getItem("estimations", id) : (mem.estimations[id] || null);
  },
  async upsertEstimation(doc) {
    if (cosmosConfigured) return cosmos().upsertItem("estimations", doc);
    mem.estimations[doc.id] = doc;
  },
  async deleteEstimation(id) {
    if (cosmosConfigured) return cosmos().deleteItem("estimations", id);
    delete mem.estimations[id];
  },
  async getAdminConfig() {
    return cosmosConfigured ? cosmos().getItem("adminConfig", "global") : mem.adminConfig;
  },
  async upsertAdminConfig(doc) {
    if (cosmosConfigured) return cosmos().upsertItem("adminConfig", doc);
    mem.adminConfig = doc;
  },
  async listAudit(limit = 500) {
    return cosmosConfigured
      ? cosmos().queryAll("auditLog", `SELECT TOP ${limit} * FROM c ORDER BY c.timestamp DESC`)
      : [...mem.auditLog].reverse().slice(0, limit);
  },
  async appendAudit(entry) {
    if (cosmosConfigured) return cosmos().upsertItem("auditLog", entry);
    mem.auditLog.push(entry);
    if (mem.auditLog.length > 2000) mem.auditLog.shift();
  },
};

// ── Auth helpers ──────────────────────────────────────────────────────────────
function authError(msg, status) { return Object.assign(new Error(msg), { status }); }

async function requireAuth(req) {
  const token = (req.headers.authorization || "").replace(/^Bearer\s+/i, "").trim();
  if (!token) throw authError("Authentication required.", 401);
  try {
    const d = await new Promise((resolve, reject) =>
      jwt.verify(token, SECRET, (e, dec) => e ? reject(e) : resolve(dec))
    );
    return { email: d.email || d.sub || "", name: d.name || "", id: d.sub || d.email || "", role: d.role || "User" };
  } catch (e) {
    throw authError(`Token invalid: ${e.message}`, 401);
  }
}

async function requireAdmin(req) {
  const user = await requireAuth(req);
  if (user.role !== "Admin") throw authError("Admin role required.", 403);
  return user;
}

function wrap(fn, { adminOnly = false } = {}) {
  return async (req, res) => {
    try {
      const user = adminOnly ? await requireAdmin(req) : await requireAuth(req);
      await fn(req, res, user);
    } catch (e) {
      res.status(e.status || 500).json({ message: e.message });
    }
  };
}

// ── Express app ───────────────────────────────────────────────────────────────
const app    = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 20 * 1024 * 1024 } });

// CORS
app.use((req, res, next) => {
  res.setHeader("Access-Control-Allow-Origin",  process.env.CORS_ORIGIN || "*");
  res.setHeader("Access-Control-Allow-Methods", "GET, POST, PUT, DELETE, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type, Authorization");
  if (req.method === "OPTIONS") return res.status(204).end();
  next();
});
app.use(express.json());

// ── Auth endpoints ────────────────────────────────────────────────────────────
// Verify current password — used by profile modal before allowing a password change
app.post("/api/auth/verify-password", async (req, res) => {
  if (AUTH_MODE !== "local") return res.status(403).json({ message: "Local auth only." });
  try {
    const user   = await requireAuth(req);
    const { password } = req.body || {};
    if (!password) return res.status(400).json({ message: "Password required." });
    const stored = await db.getUser(user.email);
    if (!stored?.passwordHash) return res.status(401).json({ message: "User not found." });
    const ok = await bcrypt.compare(password, stored.passwordHash);
    if (!ok) return res.status(401).json({ message: "Incorrect password." });
    res.json({ ok: true });
  } catch (e) {
    res.status(e.status || 500).json({ message: e.message });
  }
});
app.post("/api/auth/seed", async (req, res) => {
  if (AUTH_MODE !== "local") return res.status(403).json({ message: "Seed only available in local mode." });
  const email    = "admin@cognizant.com";
  const existing = await db.getUser(email);
  if (existing) return res.json({ message: "Admin user already exists. Use admin@cognizant.com / Admin123!" });
  const hash = await bcrypt.hash("Admin123!", 10);
  await db.upsertUser({ id: email, email, displayName: "Admin User", role: "Admin", passwordHash: hash, addedAt: new Date().toISOString() });
  res.status(201).json({ message: "Admin user created: admin@cognizant.com / Admin123!" });
});

app.post("/api/auth/login", async (req, res) => {
  if (AUTH_MODE !== "local") return res.status(403).json({ message: "Local auth is disabled." });
  const email    = (req.body?.email    || "").toLowerCase().trim();
  const password =  req.body?.password || "";
  if (!email || !password) return res.status(400).json({ message: "Email and password are required." });
  const user = await db.getUser(email);
  if (!user?.passwordHash) return res.status(401).json({ message: "Invalid email or password. Did you seed the admin user first?" });
  if (!await bcrypt.compare(password, user.passwordHash)) return res.status(401).json({ message: "Invalid email or password." });
  const token = jwt.sign({ sub: email, email, name: user.displayName, role: user.role }, SECRET, { expiresIn: "24h" });
  res.json({ token, user: { id: email, email, displayName: user.displayName, role: user.role } });
});

// ── Estimations ───────────────────────────────────────────────────────────────
app.get("/api/estimations",     wrap(async (req, res)       => res.json(await db.listEstimations())));
app.get("/api/estimations/:id", wrap(async (req, res) => {
  const doc = await db.getEstimation(req.params.id);
  if (!doc) return res.status(404).json({ message: "Estimation not found." });
  res.json(doc.snapshot);
}));
app.put("/api/estimations/:id", wrap(async (req, res, user) => {
  const { name, snapshot } = req.body || {};
  const { id }             = req.params;
  const now                = new Date().toISOString();
  const p                  = snapshot?.project || {};
  await db.upsertEstimation({ id, name: name || "", customerName: p.customerName || "", pegaVersion: p.pegaVersion || "", archetype: p.archetype || "", savedAt: now, lastModified: now, savedBy: user.email, snapshot });
  res.json({ id, name, savedAt: now });
}));
app.delete("/api/estimations/:id", wrap(async (req, res) => {
  await db.deleteEstimation(req.params.id);
  res.status(204).end();
}));

// ── Admin config ──────────────────────────────────────────────────────────────
app.get("/api/admin/config", wrap(async (req, res) => {
  const doc = await db.getAdminConfig();
  res.json(doc?.config ?? null);
}));
app.put("/api/admin/config", wrap(async (req, res, user) => {
  await db.upsertAdminConfig({ id: "global", config: req.body, updatedAt: new Date().toISOString(), updatedBy: user.email });
  res.json({ saved: true });
}, { adminOnly: true }));

// ── Users ─────────────────────────────────────────────────────────────────────
app.get("/api/users/me", wrap(async (req, res, user) => {
  res.json({ email: user.email, displayName: user.name || user.email, role: user.role, username: user.name || user.email });
}));
app.get("/api/users", wrap(async (req, res) => {
  const rows = await db.listUsers();
  res.json(rows.map(u => ({ id: u.id, email: u.email, displayName: u.displayName || u.email, role: u.role || "User", username: u.displayName || u.email })));
}, { adminOnly: true }));
app.put("/api/users", wrap(async (req, res) => {
  const now  = new Date().toISOString();
  const list = await Promise.all(
    (req.body || []).filter(u => u.email).map(async u => {
      const id  = u.email.toLowerCase();
      const doc = { id, email: id, displayName: u.displayName || u.username || id, role: u.role || "User", addedAt: u.addedAt || now };
      if (u.password) {
        doc.passwordHash = await bcrypt.hash(u.password, 10);   // plain → bcrypt
      } else {
        const existing = await db.getUser(id);                  // preserve existing hash
        if (existing?.passwordHash) doc.passwordHash = existing.passwordHash;
      }
      return doc;
    })
  );
  await db.replaceUsers(list);
  res.json({ saved: true, count: list.length });
}, { adminOnly: true }));

// ── Audit ─────────────────────────────────────────────────────────────────────
app.get("/api/audit", wrap(async (req, res) => {
  res.json(await db.listAudit(Math.min(parseInt(req.query.limit || "500"), 2000)));
}, { adminOnly: true }));
app.post("/api/audit", wrap(async (req, res, user) => {
  const body = req.body || {};
  await db.appendAudit({ id: randomUUID(), timestamp: new Date().toISOString(), userEmail: user.email, userName: user.name, action: body.action || "", estimationId: body.estimationId || "", estimationName: body.estimationName || "", details: body.details || "" });
  res.status(201).json({ ok: true });
}));

// ── Blueprint extract ─────────────────────────────────────────────────────────
const SYSTEM_PROMPT = `You are a Pega project estimation expert. Analyse the provided Pega Blueprint document.

Return ONLY a valid JSON object (no markdown, no explanation):
{
  "projectName": "string",
  "caseFeatures": [{"name":"string","itemMaturity":"New|Extend|OOB (Existing)","itemType":"Case Type|Stage|Epic|User Story","complexity":"OOTB|Low|Medium|High|Complex","channels":{"Web":bool,"Call Center":bool,"Mobile":bool,"Other":bool},"numSteps":number|null,"notes":"string"}],
  "interfaces": [{"interfaceName":"string","type":"Connect REST|Connect SOAP|Connect SQL|Connect HTTP|Connect MQ|Connect SAP|Service REST|Service SOAP|Pega|Other / Unknown","system":"string","complexity":"OOTB|Low|Medium|High|Complex","dataSourceExists":"Yes|No","numInterchanges":number,"notes":"string"}],
  "reports": [{"name":"string","type":"Emulate Existing|Brand New|Out of the Box|Correspondence","businessImpact":"Low|Medium|High","complexity":"Low|Medium|High","notes":"string"}],
  "sprintTasks": [{"taskName":"string","taskType":"Initiate Task|Infrastructure Task","inScope":"Yes|No","estimatedHrs":number,"notes":"string"}]
}`;

function parseJsonResponse(raw) {
  const clean = raw.replace(/^```[a-z]*\n?/gm, "").replace(/```$/gm, "").trim();
  return JSON.parse(clean);
}

app.post("/api/blueprint/extract", upload.single("file"), async (req, res) => {
  try {
    await requireAuth(req);

    const ANTH_ENDPOINT = process.env.ANTHROPIC_ENDPOINT;
    const ANTH_KEY      = process.env.ANTHROPIC_KEY;
    const ANTH_MODEL    = process.env.ANTHROPIC_MODEL || "claude-sonnet-4-6";
    const AOAI_ENDPOINT = process.env.AZURE_OPENAI_ENDPOINT;
    const AOAI_KEY      = process.env.AZURE_OPENAI_KEY;

    // No LLM configured — return manual prompt
    if ((!ANTH_ENDPOINT || !ANTH_KEY) && (!AOAI_ENDPOINT || !AOAI_KEY)) {
      return res.json({
        mode:    "manual",
        message: "No LLM is configured. Use the prompt below in M365 Copilot with your Blueprint PDF attached, then use Import JSON in the app.",
        prompt:  SYSTEM_PROMPT.replace("Analyse the provided Pega Blueprint document.", "Analyse the attached Pega Blueprint PDF."),
      });
    }

    if (!req.file) return res.status(400).json({ message: "No 'file' field in form data." });

    // Extract text from PDF (works with any LLM endpoint — no document type needed)
    let pdfText;
    try {
      const pdfParse = require("pdf-parse");
      const result   = await pdfParse(req.file.buffer);
      pdfText = result.text?.trim();
      if (!pdfText) throw new Error("PDF contains no extractable text (may be image-only).");
    } catch (e) {
      return res.status(422).json({ message: `Could not read PDF: ${e.message}` });
    }

    // ── Anthropic / Azure AI Foundry (Claude) — primary ──────────────────────
    if (ANTH_ENDPOINT && ANTH_KEY) {
      const resp = await fetch(ANTH_ENDPOINT, {
        method:  "POST",
        headers: { "Content-Type": "application/json", "api-key": ANTH_KEY, "anthropic-version": "2023-06-01" },
        body: JSON.stringify({
          model:      ANTH_MODEL,
          max_tokens: 4096,
          system:     SYSTEM_PROMPT,
          messages: [{
            role:    "user",
            content: `Here is the Pega Blueprint document text:\n\n${pdfText}\n\nExtract all Pega estimation data. Return ONLY the JSON.`,
          }],
        }),
      });
      if (!resp.ok) { const err = await resp.json().catch(() => ({})); throw new Error(err?.error?.message || err?.message || `Claude returned ${resp.status}: ${JSON.stringify(err)}`); }
      const data = await resp.json();
      const raw  = data.content?.[0]?.text || "";
      try   { return res.json({ mode: "anthropic", ...parseJsonResponse(raw) }); }
      catch { return res.status(422).json({ message: "Could not parse Claude response as JSON.", raw }); }
    }

    // ── Azure OpenAI (GPT-4o) — fallback ─────────────────────────────────────
    const AOAI_DEPLOY = process.env.AZURE_OPENAI_DEPLOYMENT  || "gpt-4o";
    const AOAI_VER    = process.env.AZURE_OPENAI_API_VERSION  || "2024-02-15-preview";
    const resp = await fetch(`${AOAI_ENDPOINT}/openai/deployments/${AOAI_DEPLOY}/chat/completions?api-version=${AOAI_VER}`, {
      method:  "POST",
      headers: { "Content-Type": "application/json", "api-key": AOAI_KEY },
      body: JSON.stringify({ messages: [{ role: "system", content: SYSTEM_PROMPT }, { role: "user", content: `Here is the Pega Blueprint document text:\n\n${pdfText}\n\nExtract all Pega estimation data. Return ONLY the JSON.` }], max_tokens: 4096, temperature: 0.1 }),
    });
    if (!resp.ok) { const err = await resp.json().catch(() => ({})); throw new Error(err?.error?.message || `Azure OpenAI returned ${resp.status}`); }
    const data = await resp.json();
    const raw  = data.choices?.[0]?.message?.content || "";
    try   { res.json({ mode: "azure_openai", ...parseJsonResponse(raw) }); }
    catch { res.status(422).json({ message: "Could not parse Azure OpenAI response as JSON.", raw }); }

  } catch (e) {
    res.status(e.status || 500).json({ message: e.message });
  }
});

// ── JSON parse error handler ───────────────────────────────────────────────────
app.use((err, req, res, next) => {
  if (err.type === "entity.parse.failed")
    return res.status(400).json({ message: "Invalid JSON in request body." });
  next(err);
});

// ── Start ─────────────────────────────────────────────────────────────────────
app.listen(PORT, () => {
  const cosmosEp = process.env.COSMOS_ENDPOINT || "(not set)";
  console.log(`\nPega Estimator API  →  http://localhost:${PORT}/api`);
  console.log(`Auth mode: ${AUTH_MODE}  |  Storage: ${cosmosConfigured ? "Cosmos DB" : "in-memory"}`);
  if (!cosmosConfigured) console.log(`  [debug] COSMOS_ENDPOINT = ${cosmosEp}`);
  console.log();
});
