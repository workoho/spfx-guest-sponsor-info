// SPDX-FileCopyrightText: 2026 Workoho GmbH <https://workoho.com>
// SPDX-License-Identifier: LicenseRef-PolyForm-Shield-1.0.0
//
// Deploys the Azure Functions hosting stack:
//   - Storage Account (identity-based access, no keys)
//   - Blob container + native OneDeploy publishing for Flex Consumption
//   - App Service Plan (FC1 / Flex Consumption, Linux)
//   - Function App (including EasyAuth and all storage role assignments)
//
// Outputs the Managed Identity principalId and the Function App URL so the
// calling template can wire up Graph permissions and expose web part config.

@description('Azure region for all resources.')
param location string

@description('Name of the Function App. Must be globally unique across Azure.')
@minLength(2)
@maxLength(58)
param functionAppName string

@description('Number of always-ready instances. 0 = on-demand (cold starts possible); 1 = one instance kept warm.')
@minValue(0)
param alwaysReadyInstances int

@description('Maximum scale-out instance count (Flex Consumption only).')
@minValue(1)
@maxValue(1000)
param maximumFlexInstances int

@description('Memory per instance in MB. 512 or 2048.')
@allowed([512, 2048])
param instanceMemoryMB int

@description('Resolved function package ZIP URL (already normalised by the caller).')
param resolvedPackageUrl string

@description('Function package version label — written to the APP_VERSION app setting for telemetry.')
param appVersion string

@description('Entra tenant ID (GUID) — used in the EasyAuth issuer URL.')
param tenantId string

@description('SharePoint tenant name without domain suffix, e.g. "contoso" — used for CORS.')
param tenantName string

@description('Client ID (appId) of the EasyAuth App Registration.')
param appClientId string

@description('Name of the Application Insights component in this resource group. Pass an empty string when monitoring is disabled.')
param appInsightsName string

@description('Name of the Azure Maps account in this resource group. Pass an empty string when Azure Maps is not deployed.')
param azureMapsAccountName string

@description('Resource tags to apply to all resources in this module.')
param tags object

// ── Derived values ────────────────────────────────────────────────────────────

var appServicePlanName = '${functionAppName}-plan'
var monitoringEnabled = !empty(appInsightsName)
// Microsoft-managed "SharePoint Online Web Client Extensibility" app. SPFx
// AadHttpClient acquires its tokens through this app in every tenant, so it is
// the only client application EasyAuth accepts (azp/appid claim). The ID lives
// in sharepoint-web-client.json, which entra-auth.bicep and the Function's own
// azp/appid check (src/getGuestSponsors.ts) read as well.
var sharePointWebClientExtensibilityAppId = loadJsonContent('sharepoint-web-client.json').appId
var deploymentContainerName = 'app-package'
// Storage account names: lowercase, no hyphens, max 24 chars.
var rawStorageAccountName = toLower(replace(functionAppName, '-', ''))
var storageAccountName = length(rawStorageAccountName) > 24
  ? substring(rawStorageAccountName, 0, 24)
  : rawStorageAccountName

// ── Storage Account ───────────────────────────────────────────────────────────
// Identity-based access only — no shared keys, no connection strings in app settings.
resource storageAccount 'Microsoft.Storage/storageAccounts@2026-09-01' = {
  name: storageAccountName
  location: location
  tags: tags
  sku: { name: 'Standard_LRS' }
  kind: 'StorageV2'
  properties: {
    supportsHttpsTrafficOnly: true
    minimumTlsVersion: 'TLS1_2'
    allowBlobPublicAccess: false
    allowSharedKeyAccess: false
    // The portal and tooling default to Entra authorization for data access.
    defaultToOAuthAuthentication: true
    // No object replication to or from accounts in other Entra tenants.
    allowCrossTenantReplication: false
  }
}

// ── Blob container for deployment package ────────────────────────────────────
// Flex Consumption cannot pull a ZIP from a remote URL; the package must live in
// a blob container. The container is created here; the native OneDeploy
// extension publishes the actual ZIP into this container during deployment.
resource blobService 'Microsoft.Storage/storageAccounts/blobServices@2026-09-01' = {
  parent: storageAccount
  name: 'default'
}

resource deploymentContainer 'Microsoft.Storage/storageAccounts/blobServices/containers@2026-09-01' = {
  parent: blobService
  name: deploymentContainerName
  properties: { publicAccess: 'None' }
}

// ── App Service Plan ──────────────────────────────────────────────────────────
// FC1 / Flex Consumption (Linux) — requires Microsoft.Web API version 2023-12-01 or later.
// Not available in all Azure regions: https://aka.ms/flex-region
resource appServicePlan 'Microsoft.Web/serverfarms@2025-03-01' = {
  name: appServicePlanName
  location: location
  tags: tags
  kind: 'functionapp'
  sku: { name: 'FC1', tier: 'FlexConsumption' }
  properties: { reserved: true } // Linux
}

// ── App settings ──────────────────────────────────────────────────────────────

// Telemetry is sent with the app's managed identity (Entra authentication).
// The Application Insights component has local (key-based) ingestion disabled,
// so the identity needs Monitoring Metrics Publisher on it (see below).
var monitoringAppSettings = monitoringEnabled
  ? [
      { name: 'APPLICATIONINSIGHTS_CONNECTION_STRING', value: appInsights!.properties.ConnectionString }
      { name: 'APPLICATIONINSIGHTS_AUTHENTICATION_STRING', value: 'Authorization=AAD' }
    ]
  : []

var sharedAppSettings = [
  // Identity-based storage connection — no account key stored anywhere.
  { name: 'AzureWebJobsStorage__accountName', value: storageAccount.name }
  { name: 'AzureWebJobsStorage__credential', value: 'managedidentity' }
  { name: 'TENANT_ID', value: tenantId }
  { name: 'ALLOWED_AUDIENCE', value: appClientId }
  { name: 'CORS_ALLOWED_ORIGIN', value: 'https://${tenantName}.sharepoint.com' }
  { name: 'SPONSOR_LOOKUP_TIMEOUT_MS', value: '5000' }
  { name: 'BATCH_TIMEOUT_MS', value: '4000' }
  { name: 'PRESENCE_TIMEOUT_MS', value: '2500' }
  // NODE_ENV no longer gates authorization or mock data (the Function checks
  // WEBSITE_SITE_NAME and LOCAL_DEV_MODE); it stays for library defaults.
  { name: 'NODE_ENV', value: 'production' }
  { name: 'APP_VERSION', value: appVersion }
]

// The Function calls Azure Maps with its managed identity. Entra requests name
// the account by its uniqueId in the x-ms-client-id header; no key is stored.
var mapsEnabled = !empty(azureMapsAccountName)
var mapsAppSettings = mapsEnabled
  ? [
      { name: 'AZURE_MAPS_CLIENT_ID', value: azureMapsAccount!.properties.uniqueId }
    ]
  : []

var effectiveSharedAppSettings = concat(sharedAppSettings, monitoringAppSettings, mapsAppSettings)

// EasyAuth configuration.
var easyAuthProperties = {
  globalValidation: {
    requireAuthentication: true
    unauthenticatedClientAction: 'Return401'
  }
  identityProviders: {
    azureActiveDirectory: {
      enabled: true
      registration: {
        clientId: appClientId
        // v2.0 issuer: the app registration requests v2 access tokens
        // (requestedAccessTokenVersion: 2 in entra-auth.bicep).
        openIdIssuer: '${environment().authentication.loginEndpoint}${tenantId}/v2.0'
      }
      validation: {
        allowedAudiences: [appClientId]
        // EasyAuth rejects tokens issued to any other client application
        // (azp/appid claim) with 403 before the function code runs.
        defaultAuthorizationPolicy: {
          allowedApplications: [sharePointWebClientExtensibilityAppId]
        }
      }
    }
  }
  login: {
    tokenStore: { enabled: false }
  }
}

// ── Function App ─────────────────────────────────────────────────────────────
resource functionApp 'Microsoft.Web/sites@2025-03-01' = {
  name: functionAppName
  location: location
  tags: tags
  kind: 'functionapp,linux'
  identity: { type: 'SystemAssigned' }
  dependsOn: [deploymentContainer]
  properties: {
    serverFarmId: appServicePlan.id
    httpsOnly: true
    functionAppConfig: {
      runtime: { name: 'node', version: '22' }
      scaleAndConcurrency: {
        maximumInstanceCount: maximumFlexInstances
        instanceMemoryMB: instanceMemoryMB
        alwaysReady: alwaysReadyInstances > 0 ? [{ name: 'http', instanceCount: alwaysReadyInstances }] : []
      }
      deployment: {
        storage: {
          type: 'blobContainer'
          value: '${storageAccount.properties.primaryEndpoints.blob}${deploymentContainerName}'
          authentication: { type: 'SystemAssignedIdentity' }
        }
      }
    }
    siteConfig: {
      appSettings: effectiveSharedAppSettings
      http20Enabled: true
      minTlsVersion: '1.2'
      // Require ECDHE (forward secrecy) + AES-GCM (AEAD). Drops legacy RSA
      // key-exchange and CBC-mode suites. Safe because all clients are modern
      // browsers via SharePoint; HTTP/2 (RFC 7540) also mandates GCM suites.
      minTlsCipherSuite: 'TLS_ECDHE_RSA_WITH_AES_128_GCM_SHA256'
      scmMinTlsVersion: '1.2'
      // Deployment runs via native OneDeploy — FTP is never used.
      ftpsState: 'Disabled'
      cors: {
        allowedOrigins: ['https://${tenantName}.sharepoint.com']
        supportCredentials: false
      }
    }
  }
}

resource authSettings 'Microsoft.Web/sites/config@2025-03-01' = {
  name: 'authsettingsV2'
  parent: functionApp
  properties: easyAuthProperties
}

// ── Basic publishing credentials off ─────────────────────────────────────────
// Code is published only through the ARM OneDeploy extension (Entra-authorized).
// Username/password access to FTP and the SCM site is never needed.
resource ftpBasicAuthPolicy 'Microsoft.Web/sites/basicPublishingCredentialsPolicies@2025-03-01' = {
  parent: functionApp
  name: 'ftp'
  properties: { allow: false }
}

resource scmBasicAuthPolicy 'Microsoft.Web/sites/basicPublishingCredentialsPolicies@2025-03-01' = {
  parent: functionApp
  name: 'scm'
  properties: { allow: false }
}

// ── Storage role assignments (identity-based, no key) ────────────────────────
// The current app uses only HTTP and timer triggers. With identity-based
// AzureWebJobsStorage, the Functions host needs blob access for timer locks,
// host artifacts, and the Flex deployment container. We also keep table access
// so host diagnostic events can still be persisted. Queue access is
// intentionally omitted because no queue- or blob-triggered workloads are
// deployed in this app.
//
// roleDefinition IDs:
//   b7e6dc6d-f1e8-4753-8033-0f276bb0955b  Storage Blob Data Owner
//   0a9a7e1f-b9d0-4cc4-a60d-0319b160aaa3  Storage Table Data Contributor
//   3913510d-42f4-4e42-8a64-420c390055eb  Monitoring Metrics Publisher
//   6be48352-4f82-47c9-ad5e-0acacefdb005  Azure Maps Search and Render Data Reader

var functionAppResourceId = resourceId('Microsoft.Web/sites', functionAppName)
var monitoringMetricsPublisherRoleId = '3913510d-42f4-4e42-8a64-420c390055eb'

resource storageBlobRole 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: storageAccount
  name: guid(storageAccount.id, functionAppResourceId, 'b7e6dc6d-f1e8-4753-8033-0f276bb0955b')
  properties: {
    roleDefinitionId: subscriptionResourceId(
      'Microsoft.Authorization/roleDefinitions',
      'b7e6dc6d-f1e8-4753-8033-0f276bb0955b'
    )
    principalId: functionApp.identity.principalId
    principalType: 'ServicePrincipal'
  }
}

resource storageTableRole 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: storageAccount
  name: guid(storageAccount.id, functionAppResourceId, '0a9a7e1f-b9d0-4cc4-a60d-0319b160aaa3')
  properties: {
    roleDefinitionId: subscriptionResourceId(
      'Microsoft.Authorization/roleDefinitions',
      '0a9a7e1f-b9d0-4cc4-a60d-0319b160aaa3'
    )
    principalId: functionApp.identity.principalId
    principalType: 'ServicePrincipal'
  }
}

// ── Azure Maps role assignment ───────────────────────────────────────────────
// Geocoding and the static map image for getAddressMap. Search and Render Data
// Reader covers exactly the two data actions the Function uses
// (services/search/read, services/render/read); Azure Maps Data Reader would
// add every other read API of the account.
var azureMapsSearchRenderReaderRoleId = '6be48352-4f82-47c9-ad5e-0acacefdb005'

resource azureMapsAccount 'Microsoft.Maps/accounts@2023-06-01' existing = if (mapsEnabled) {
  name: azureMapsAccountName
}

resource azureMapsReaderRole 'Microsoft.Authorization/roleAssignments@2022-04-01' = if (mapsEnabled) {
  scope: azureMapsAccount
  name: guid(
    resourceId('Microsoft.Maps/accounts', azureMapsAccountName),
    functionAppResourceId,
    azureMapsSearchRenderReaderRoleId
  )
  properties: {
    roleDefinitionId: subscriptionResourceId(
      'Microsoft.Authorization/roleDefinitions',
      azureMapsSearchRenderReaderRoleId
    )
    principalId: functionApp.identity.principalId
    principalType: 'ServicePrincipal'
  }
}

// Telemetry ingestion with Entra authentication (APPLICATIONINSIGHTS_AUTHENTICATION_STRING).
resource appInsights 'Microsoft.Insights/components@2020-02-02' existing = if (monitoringEnabled) {
  name: appInsightsName
}

resource monitoringMetricsPublisherRole 'Microsoft.Authorization/roleAssignments@2022-04-01' = if (monitoringEnabled) {
  scope: appInsights
  name: guid(appInsights.id, functionAppResourceId, monitoringMetricsPublisherRoleId)
  properties: {
    roleDefinitionId: subscriptionResourceId(
      'Microsoft.Authorization/roleDefinitions',
      monitoringMetricsPublisherRoleId
    )
    principalId: functionApp.identity.principalId
    principalType: 'ServicePrincipal'
  }
}

// ── Native Flex package publish (OneDeploy) ─────────────────────────────────
// Flex Consumption uses OneDeploy to copy a ready-to-run ZIP from a remote URL
// into the configured deployment container. This keeps code publishing in the
// native Microsoft.Web control plane instead of a custom deployment script.
resource functionAppOneDeploy 'Microsoft.Web/sites/extensions@2025-03-01' = {
  parent: functionApp
  name: 'onedeploy'
  dependsOn: [storageBlobRole]
  // The Azure Functions Flex docs require packageUri/remoteBuild here, but the
  // current Bicep type provider does not model onedeploy's request body yet.
  #disable-next-line BCP187
  properties: {
    packageUri: resolvedPackageUrl
    remoteBuild: false
  }
}

// ── Outputs ───────────────────────────────────────────────────────────────────

@description('Object ID of the system-assigned Managed Identity — needed for Graph role assignments and setup-graph-permissions.ps1.')
output managedIdentityObjectId string = functionApp.identity.principalId

@description('The Function App name.')
output functionAppName string = functionAppName

@description('Base URL of the Function App.')
output functionAppUrl string = 'https://${functionAppName}.azurewebsites.net'

@description('Full endpoint URL for the getGuestSponsors function.')
output sponsorApiEndpointUrl string = 'https://${functionAppName}.azurewebsites.net/api/getGuestSponsors'

@description('Name of the Storage Account used by the Functions runtime.')
output deploymentStorageAccountName string = storageAccount.name
