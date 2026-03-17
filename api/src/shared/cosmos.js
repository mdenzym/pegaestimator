// api/src/shared/cosmos.js
// Cosmos DB client — one cold-start instance per Function host.
// Production:  Managed Identity via DefaultAzureCredential (no secrets in config).
// Local dev:   key auth via COSMOS_KEY env var.

"use strict";

const { CosmosClient }           = require("@azure/cosmos");
const { DefaultAzureCredential } = require("@azure/identity");

const DB = process.env.COSMOS_DB_NAME || "pega-estimator";

// Map logical names used in code to actual Cosmos container IDs
const CTR = {
  estimations: "estimations",
  adminConfig: "admin_config",
  users:       "users",
  auditLog:    "audit_log",
};

let _client = null;

function getClient() {
  if (_client) return _client;
  const endpoint = process.env.COSMOS_ENDPOINT;
  if (!endpoint) throw new Error("COSMOS_ENDPOINT env var is not set.");
  _client = process.env.COSMOS_KEY
    ? new CosmosClient({ endpoint, key: process.env.COSMOS_KEY })
    : new CosmosClient({ endpoint, aadCredentials: new DefaultAzureCredential() });
  return _client;
}

const ctr = (name) => getClient().database(DB).container(CTR[name] || name);

// ── CRUD wrappers ─────────────────────────────────────────────────────────────

async function getItem(cname, id, pk) {
  try {
    const { resource } = await ctr(cname).item(id, pk ?? id).read();
    return resource ?? null;
  } catch (e) {
    if (e.code === 404) return null;
    throw e;
  }
}

async function upsertItem(cname, item) {
  const { resource } = await ctr(cname).items.upsert(item);
  return resource;
}

async function deleteItem(cname, id, pk) {
  try { await ctr(cname).item(id, pk ?? id).delete(); }
  catch (e) { if (e.code !== 404) throw e; }
}

async function queryAll(cname, query, params = []) {
  const { resources } = await ctr(cname).items
    .query({ query, parameters: params })
    .fetchAll();
  return resources;
}

module.exports = { getItem, upsertItem, deleteItem, queryAll };
