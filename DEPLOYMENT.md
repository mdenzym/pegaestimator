# Deployment Guide — Pega Estimator on Azure

## Phase 1 — Azure AD App Registration (30 min, one-time)

### 1.1  Create the registration

```bash
az login
az ad app create \
  --display-name "Pega Estimator" \
  --sign-in-audience AzureADMyOrg \
  --web-redirect-uris "https://YOUR-SWA-HOSTNAME.azurestaticapps.net" \
                      "http://localhost:5173"
```

Or in the portal:
Portal → Azure Active Directory → App registrations → New registration
- Name: Pega Estimator
- Supported account types: This organisation only
- Redirect URI: Single-page application → `https://YOUR-SWA.azurestaticapps.net`

Copy the **Application (client) ID** and **Directory (tenant) ID** — needed everywhere.

### 1.2  Expose an API scope

App registration → Expose an API → Set Application ID URI → `api://{clientId}`
→ Add a scope:
- Scope name: `Estimation.ReadWrite`
- Who can consent: Admins and users
- Save

### 1.3  API permissions

App registration → API permissions → Add a permission → Microsoft Graph → Delegated:
- `openid`, `profile`, `email`

→ Grant admin consent for Cognizant

### 1.4  Authentication settings

App registration → Authentication:
- ✓ Access tokens
- ✓ ID tokens
- Save

---

## Phase 2 — Provision Azure resources (20 min)

### 2.1  Edit parameters

Open `infra/main.parameters.json` and fill in:
- `tenantId`  — from Phase 1
- `clientId`  — from Phase 1
- `githubRepo` — e.g. `cognizant-internal/pega-estimator`

### 2.2  Deploy

```bash
az group create -n rg-pega-estimator -l eastus

az deployment group create \
  -g rg-pega-estimator \
  -f infra/main.bicep \
  -p @infra/main.parameters.json
```

Note the outputs:
- `appUrl`       — your app's public URL
- `deployToken`  — used in GitHub secret below
- `cosmosEndpoint` — needed for local.settings.json

---

## Phase 3 — Configure and deploy (10 min)

### 3.1  GitHub secrets

Repo → Settings → Secrets and variables → Actions → New repository secret:

| Name | Value |
|---|---|
| `AZURE_STATIC_WEB_APPS_API_TOKEN` | Bicep output `deployToken` |
| `VITE_MSAL_CLIENT_ID` | App registration client ID |
| `VITE_MSAL_TENANT_ID` | Azure AD tenant ID |

### 3.2  Update redirect URIs

After the first deploy you'll have the real SWA hostname.
App registration → Authentication → add `https://ACTUAL-HOSTNAME.azurestaticapps.net`

### 3.3  Push to main

```bash
git add .
git commit -m "feat: initial Azure deployment"
git push origin main
```

GitHub Actions builds and deploys in ~3 minutes.

---

## Phase 4 — Seed the first Admin user (5 min)

The `users` Cosmos container maps email addresses to roles.
Add the first admin via Azure Portal → Cosmos DB → Data Explorer:

Database: pega-estimator → Container: users → New Item

```json
{
  "id": "firstname.lastname@cognizant.com",
  "email": "firstname.lastname@cognizant.com",
  "displayName": "First Admin",
  "role": "Admin",
  "addedAt": "2026-01-01T00:00:00.000Z"
}
```

All other users default to `User` role (no Admin Config tab).
Additional role assignments can be managed inside the app under Admin Config → User Management.

---

## Phase 5 — Custom domain (optional, 30 min)

Portal → Static Web Apps → Custom domains → Add
Enter your subdomain (e.g. `pega-estimator.internal.cognizant.com`)
Copy the CNAME value → raise DNS request with Cognizant IT
Azure issues an SSL certificate automatically.

Update the App Registration redirect URI to include the custom domain.

---

## Upgrading

Push to `main` → GitHub Actions deploys automatically.

To force a manual deploy:
```bash
cd frontend && npm run build
swa deploy ./dist --deployment-token $AZURE_STATIC_WEB_APPS_API_TOKEN
```

---

## Troubleshooting

| Symptom | Fix |
|---|---|
| Sign-in redirects but returns without user | Check redirect URI in App Registration exactly matches the deployed URL |
| API 401 | AZURE_TENANT_ID / AZURE_CLIENT_ID in SWA app settings — verify via Portal |
| API 403 on admin endpoints | Add user email to Cosmos `users` container with `"role":"Admin"` |
| Cosmos 403 | Verify Managed Identity Cosmos RBAC role assignment exists |
| Blueprint returns manual prompt | Add AZURE_OPENAI_ENDPOINT + AZURE_OPENAI_KEY to SWA app settings |
| Functions not starting locally | Run `func start` inside the `api/` directory; check local.settings.json |
