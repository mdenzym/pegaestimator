// infra/main.bicep
// Provisions ALL Azure resources for the Pega Estimator in one command.
//
// Usage:
//   az group create -n rg-pega-estimator -l eastus
//   az deployment group create \
//     -g rg-pega-estimator \
//     -f infra/main.bicep \
//     -p @infra/main.parameters.json
//
// What gets created:
//   • Azure Static Web Apps (Standard) — hosts React + Functions
//   • Azure Cosmos DB (Serverless)     — 4 containers, pay-per-RU
//   • Azure Key Vault (Standard)       — secrets, Managed Identity access
//   • Application Insights             — telemetry and error tracking
//   • Log Analytics Workspace          — 90-day log retention

@description('Environment tag: dev | staging | prod')
@allowed(['dev', 'staging', 'prod'])
param environment string = 'prod'

@description('Azure region for all resources')
param location string = resourceGroup().location

@description('Azure AD tenant ID for SSO and JWT validation')
param tenantId string

@description('App Registration client ID')
param clientId string

@description('GitHub repo in org/repo format — e.g. cognizant-internal/pega-estimator')
param githubRepo string

@description('Cost-centre tag for billing reports')
param costCenter string = 'pega-practice'

// ── Derived names ─────────────────────────────────────────────────────────────
var sfx  = environment == 'prod' ? '' : '-${environment}'
var tags = {
  Application: 'Pega Estimator'
  Environment: environment
  CostCenter:  costCenter
  ManagedBy:   'Bicep IaC'
}

// ── Log Analytics ─────────────────────────────────────────────────────────────
resource laws 'Microsoft.OperationalInsights/workspaces@2023-09-01' = {
  name:     'pega-est-logs${sfx}'
  location: location
  tags:     tags
  properties: {
    sku:             { name: 'PerGB2018' }
    retentionInDays: 90
  }
}

// ── Application Insights ──────────────────────────────────────────────────────
resource ai 'Microsoft.Insights/components@2020-02-02' = {
  name:     'pega-est-ai${sfx}'
  location: location
  tags:     tags
  kind:     'web'
  properties: {
    Application_Type:                'web'
    WorkspaceResourceId:             laws.id
    IngestionMode:                   'LogAnalytics'
    publicNetworkAccessForIngestion: 'Enabled'
    publicNetworkAccessForQuery:     'Enabled'
  }
}

// ── Cosmos DB Account (Serverless — pay per RU, ~$0 at low volume) ────────────
resource cosmos 'Microsoft.DocumentDB/databaseAccounts@2024-02-15-preview' = {
  name:     'pega-est-cosmos${sfx}'
  location: location
  tags:     tags
  kind:     'GlobalDocumentDB'
  properties: {
    databaseAccountOfferType: 'Standard'
    consistencyPolicy:        { defaultConsistencyLevel: 'Session' }
    locations: [{ locationName: location, failoverPriority: 0, isZoneRedundant: false }]
    capabilities:             [{ name: 'EnableServerless' }]
    enableFreeTier:           false
    enableAutomaticFailover:  false
    publicNetworkAccess:      'Enabled'
  }
}

resource cosmosDb 'Microsoft.DocumentDB/databaseAccounts/sqlDatabases@2024-02-15-preview' = {
  parent: cosmos
  name:   'pega-estimator'
  properties: { resource: { id: 'pega-estimator' } }
}

// Container definitions — name, partition key path, TTL in seconds (-1 = never)
var containers = [
  { name: 'estimations',  pk: '/id',        ttl: -1      }
  { name: 'admin_config', pk: '/id',        ttl: -1      }
  { name: 'users',        pk: '/id',        ttl: -1      }
  { name: 'audit_log',    pk: '/userEmail', ttl: 7776000 }  // 90-day TTL
]

resource cosmosCtr 'Microsoft.DocumentDB/databaseAccounts/sqlDatabases/containers@2024-02-15-preview' = [
  for c in containers: {
    parent: cosmosDb
    name:   c.name
    properties: {
      resource: {
        id:           c.name
        partitionKey: { paths: [c.pk], kind: 'Hash' }
        defaultTtl:   c.ttl
        indexingPolicy: {
          automatic:    true
          indexingMode: 'consistent'
          includedPaths: [{ path: '/*' }]
          excludedPaths: [
            { path: '/"_etag"/?' }
            { path: '/snapshot/?' }   // exclude large JSON blobs from index
          ]
        }
      }
    }
  }
]

// ── Key Vault ─────────────────────────────────────────────────────────────────
resource kv 'Microsoft.KeyVault/vaults@2023-07-01' = {
  name:     'pega-est-kv${sfx}'
  location: location
  tags:     tags
  properties: {
    sku:                      { family: 'A', name: 'standard' }
    tenantId:                 tenantId
    enableRbacAuthorization:  true
    enableSoftDelete:         true
    softDeleteRetentionInDays: 7
    publicNetworkAccess:      'Enabled'
  }
}

// ── Azure Static Web Apps (Standard tier — needed for Managed Identity) ───────
resource swa 'Microsoft.Web/staticSites@2023-12-01' = {
  name:     'pega-est-swa${sfx}'
  location: location
  tags:     tags
  sku:      { name: 'Standard', tier: 'Standard' }
  identity: { type: 'SystemAssigned' }
  properties: {
    repositoryUrl: 'https://github.com/${githubRepo}'
    branch:        environment == 'prod' ? 'main' : environment
    buildProperties: {
      appLocation:    'frontend'
      apiLocation:    'api'
      outputLocation: 'dist'
    }
  }
}

// ── Managed Identity role assignments (no secrets in production) ──────────────

// Cosmos DB Data Contributor — lets the Function host read/write all containers
resource cosmosRbac 'Microsoft.DocumentDB/databaseAccounts/sqlRoleAssignments@2024-02-15-preview' = {
  parent: cosmos
  name:   guid(cosmos.id, swa.id, 'cosmos-data-contributor')
  properties: {
    roleDefinitionId: '${cosmos.id}/sqlRoleDefinitions/00000000-0000-0000-0000-000000000002'
    principalId:      swa.identity.principalId
    scope:            cosmos.id
  }
}

// Key Vault Secrets User — lets Functions read secrets
resource kvRbac 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: kv
  name:  guid(kv.id, swa.id, 'kv-secrets-user')
  properties: {
    roleDefinitionId: subscriptionResourceId(
      'Microsoft.Authorization/roleDefinitions',
      '4633458b-17de-408a-b874-0445c86b69e6'   // Key Vault Secrets User
    )
    principalId:  swa.identity.principalId
    principalType: 'ServicePrincipal'
  }
}

// ── App Settings injected into the Functions runtime ─────────────────────────
resource swaSettings 'Microsoft.Web/staticSites/config@2023-12-01' = {
  parent: swa
  name:   'appsettings'
  properties: {
    COSMOS_ENDPOINT:                       cosmos.properties.documentEndpoint
    COSMOS_DB_NAME:                        'pega-estimator'
    AZURE_TENANT_ID:                       tenantId
    AZURE_CLIENT_ID:                       clientId
    APPLICATIONINSIGHTS_CONNECTION_STRING: ai.properties.ConnectionString
    // COSMOS_KEY intentionally omitted — Managed Identity used in production
    // Add AZURE_OPENAI_ENDPOINT / AZURE_OPENAI_KEY manually for Blueprint AI extraction
  }
}

// ── Outputs ───────────────────────────────────────────────────────────────────
@description('Public URL of the deployed app')
output appUrl         string = 'https://${swa.properties.defaultHostname}'

@description('Cosmos DB endpoint — needed for local.settings.json')
output cosmosEndpoint string = cosmos.properties.documentEndpoint

@description('App Insights instrumentation key')
output aiKey          string = ai.properties.InstrumentationKey

@description('Key Vault name')
output kvName         string = kv.name

@description('SWA deployment token — paste into GitHub secret AZURE_STATIC_WEB_APPS_API_TOKEN')
output deployToken    string = swa.listSecrets().properties.apiKey
