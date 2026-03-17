# Pega Estimator — Azure Static Web Apps

Cognizant internal Pega Sizing & Estimation Tool hosted on Azure.

| Layer | Technology |
|---|---|
| Frontend | Vite + React 18, MSAL.js (Azure AD SSO) |
| Backend | Azure Functions v4 (Node.js 18) |
| Database | Azure Cosmos DB (Serverless, NoSQL) |
| Hosting | Azure Static Web Apps (Standard) |
| CI/CD | GitHub Actions |
| Auth | Azure Entra ID (Cognizant SSO — no separate passwords) |
| IaC | Bicep |

---

## Running Locally

### Prerequisites
- Node.js 18+
- Azure Functions Core Tools v4: `npm install -g azure-functions-core-tools@4`
- An Azure Cosmos DB account (free tier works) **or** the [Cosmos emulator](https://learn.microsoft.com/en-us/azure/cosmos-db/local-emulator)
- An Azure AD App Registration (see Phase 1 in DEPLOYMENT.md)

### Steps

```bash
# 1 — Clone and configure
cp frontend/.env.example frontend/.env.local
# Edit frontend/.env.local — fill in VITE_MSAL_CLIENT_ID and VITE_MSAL_TENANT_ID

cp api/local.settings.json.example api/local.settings.json   # (already present)
# Edit api/local.settings.json — fill in COSMOS_ENDPOINT, COSMOS_KEY, AZURE_TENANT_ID, AZURE_CLIENT_ID

# 2 — Install dependencies
cd frontend && npm install && cd ..
cd api      && npm install && cd ..

# 3 — Start the API (terminal 1)
cd api && npm start
# Functions listening on http://localhost:7071

# 4 — Start the frontend (terminal 2)
cd frontend && npm run dev
# App running on http://localhost:5173
# /api/* requests are proxied to port 7071 automatically
```

Sign in with your Cognizant Azure AD account. The app fetches your role from
`GET /api/users/me` on first load.

---

## Deploying to Azure

### One-time setup (30 minutes)

1. **Azure AD App Registration** — see `DEPLOYMENT.md` Phase 1
2. **Provision infrastructure**:

```bash
az group create -n rg-pega-estimator -l eastus

# Edit infra/main.parameters.json with your tenantId, clientId, githubRepo
az deployment group create \
  -g rg-pega-estimator \
  -f infra/main.bicep \
  -p @infra/main.parameters.json
```

3. **Set GitHub secrets** (Settings → Secrets → Actions):

| Secret | Where to get it |
|---|---|
| `AZURE_STATIC_WEB_APPS_API_TOKEN` | Bicep output `deployToken` |
| `VITE_MSAL_CLIENT_ID` | App Registration → Overview |
| `VITE_MSAL_TENANT_ID` | App Registration → Overview |

4. **Seed first Admin user** — add a document to the `users` Cosmos container:

```json
{
  "id": "firstname.lastname@cognizant.com",
  "email": "firstname.lastname@cognizant.com",
  "displayName": "First Admin",
  "role": "Admin",
  "addedAt": "2026-01-01T00:00:00Z"
}
```

### Ongoing deployments

Push to `main` → GitHub Actions builds and deploys in ~3 minutes.
Pull requests get an isolated preview URL automatically.

---

## Project Structure

```
pega-estimator-azure/
├── frontend/                    Vite + React app
│   ├── src/
│   │   ├── main.jsx             Entry point (MSAL init + MsalProvider)
│   │   ├── msalConfig.js        MSAL singleton, apiScopes
│   │   ├── AzureSignInScreen.jsx  Sign-in UI (replaces old LoginScreen)
│   │   └── PegaEstimator.jsx    Main app (storage replaced with /api calls)
│   ├── staticwebapp.config.json SWA routing + security headers
│   ├── vite.config.js           Build config + dev proxy → port 7071
│   ├── package.json
│   └── .env.example
│
├── api/                         Azure Functions backend
│   ├── src/
│   │   ├── shared/
│   │   │   ├── cosmos.js        Cosmos DB CRUD (Managed Identity in prod)
│   │   │   └── auth.js          JWT validation + withAuth wrapper
│   │   └── functions/
│   │       ├── estimations.js   GET list, GET one, PUT save, DELETE
│   │       ├── admin.js         GET + PUT admin config
│   │       ├── users.js         GET me, GET list, PUT roles
│   │       ├── audit.js         GET log, POST entry
│   │       └── blueprint.js     POST PDF → Azure OpenAI → JSON
│   ├── host.json
│   ├── local.settings.json      Local dev env vars (git-ignored)
│   └── package.json
│
├── infra/
│   ├── main.bicep               All Azure resources in one template
│   └── main.parameters.json     Fill in before deploying
│
├── .github/workflows/
│   └── azure-deploy.yml         CI/CD: build → test → deploy
│
├── DEPLOYMENT.md                Step-by-step deployment guide
└── README.md                    This file
```

---

## API Routes

| Method | Route | Auth | Description |
|---|---|---|---|
| GET | `/api/estimations` | Any | List all estimations |
| GET | `/api/estimations/{id}` | Any | Load full snapshot |
| PUT | `/api/estimations/{id}` | Any | Save / update |
| DELETE | `/api/estimations/{id}` | Any | Delete |
| GET | `/api/admin/config` | Any | Load admin config |
| PUT | `/api/admin/config` | Admin | Save admin config |
| GET | `/api/users/me` | Any | Current user + role |
| GET | `/api/users` | Admin | All users |
| PUT | `/api/users` | Admin | Replace user list |
| GET | `/api/audit` | Admin | Audit log |
| POST | `/api/audit` | Any | Append audit entry |
| POST | `/api/blueprint/extract` | Any | PDF → JSON extraction |

---

## Cost Estimate (50 active users / month)

| Resource | Tier | ~Cost |
|---|---|---|
| Azure Static Web Apps | Standard | $9 |
| Cosmos DB Serverless | Pay/RU | $5–15 |
| Azure Functions | Included in SWA | $0 |
| Application Insights | First 5 GB | $0 |
| Key Vault | Standard | <$1 |
| **Total** | | **~$15–25** |
