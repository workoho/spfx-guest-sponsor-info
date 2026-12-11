targetScope = 'resourceGroup'

metadata name = 'Guest Sponsor API for Microsoft Entra B2B'
metadata description = 'Deploys the Azure-only hosting stack for the Guest Sponsor Info Function App, including its user-assigned managed identity, Storage, Flex Consumption hosting, EasyAuth configuration, Log Analytics Workspace, and Application Insights. The Entra App Registration and Microsoft Graph role assignments are managed separately by entra-auth.bicep.'
metadata repository = 'https://github.com/workoho/spfx-guest-sponsor-info'
metadata author = 'Workoho GmbH'
metadata license = 'PolyForm-Shield-1.0.0'

@metadata({ category: 'Basics' })
@description('Azure region for all resources.')
param location string = resourceGroup().location

@metadata({ category: 'Basics' })
@description('Entra tenant ID (GUID).')
param tenantId string = tenant().tenantId

@metadata({ category: 'Basics' })
@description('Tenant name without domain suffix, e.g. "contoso". The pre-provision hook fills this for direct azd runs when it is still empty.')
param tenantName string = ''

@metadata({ category: 'Basics' })
@description('Client ID (appId) of the Entra App Registration used by EasyAuth. The pre-provision hook fills this for direct azd runs when it is still empty.')
param appClientId string = ''

@metadata({ category: 'Basics' })
@description('Name for the Function App (2–58 characters, letters, numbers, and hyphens only). Leave empty to auto-generate a deterministic name scoped to this resource group — re-deployments always produce the same name, and the URL is not easily guessable.')
@minLength(2)
@maxLength(58)
param functionAppName string = 'gsi-${uniqueString(resourceGroup().id)}'

@metadata({ category: 'Hosting' })
@description('Number of always-ready (pre-warmed) instances. 0 = purely on-demand, cold starts possible (default). 1 = one instance kept warm — eliminates cold starts (~€2-5/month).')
param alwaysReadyInstances string = '0'

@metadata({ category: 'Hosting' })
@description('Hard upper bound on the number of instances the Flex Consumption plan may scale out to. Acts as a cost ceiling — scale-out stops at this limit regardless of demand. Valid range: 1-1000. Default: 10.')
param maximumFlexInstances string = '10'

@metadata({ category: 'Hosting' })
@description('Memory allocated to each Flex Consumption instance in MB. Valid values: 512 or 2048. Higher memory allows more concurrent requests per instance but costs more per GB-second. Default: 512.')
@allowed(['512', '2048'])
param instanceMemoryMB string = '512'

@metadata({ category: 'Deployment' })
@description('Function package version to deploy. "latest" (default) = the release this template belongs to (version.json), so code and infrastructure always come from the same tagged release. SemVer without "v" prefix, e.g. "1.4.2" = pin to that specific release. The native Flex OneDeploy publish step re-runs whenever the resolved package URL changes.')
param appVersion string = 'latest'

@metadata({ category: 'Deployment' })
@description('Migration step of the system-assigned identity for installations that ran as it before the user-assigned identity. "active": attached and in use while the user-assigned identity receives its roles. "standby": the app runs as the user-assigned identity; the system-assigned one stays attached with its roles for a rollback. "removed" (default): only the user-assigned identity. The pre-provision hook sets "active" for an existing app that still runs as its system-assigned identity. See docs/deployment.md, "Moving to the user-assigned managed identity".')
@allowed(['active', 'standby', 'removed'])
param systemAssignedIdentity string = 'removed'

@metadata({ category: 'Deployment' })
@description('Override the computed package ZIP URL. Leave empty (default) to auto-compute from appVersion. Use only when hosting the ZIP at a custom location.')
param packageUrl string = ''

@metadata({ category: 'Tags' })
@description('Optional deployment environment tag applied to the resource group and all deployed resources. Leave empty to omit. Examples: prod, production, dev, nonprod.')
param environment string = ''

@metadata({ category: 'Tags' })
@description('Optional workload criticality tag applied to the resource group and all deployed resources. Leave empty to omit. Examples: low, medium, high, mission-critical, business-critical.')
param criticality string = ''

@metadata({ category: 'Tags' })
@description('Additional resource tags to apply to all deployed resources. The built-in tags "application", optional "environment" and "criticality", "managed-by", "repository-url", "documentation-url", "support-url", "publisher", "license", "package-version", and the legacy compatibility tag "source" are always set automatically and cannot be overridden when present.')
param tags object = {}

@metadata({ category: 'Azure Maps' })
@description('Deploy Azure Maps account for inline address map preview.')
@allowed(['true', 'false'])
param deployAzureMaps string = 'true'

@metadata({ category: 'Azure Maps' })
@description('Optional custom Azure Maps account name. Leave empty to auto-generate.')
param azureMapsAccountName string = ''

@metadata({ category: 'Azure Maps' })
@description('Azure region for the Azure Maps account. Must be one of the regions supported by Microsoft.Maps/accounts (westeurope, northeurope, westus2, eastus, westcentralus, global). Defaults to westeurope. Required when the resource group location is not supported by Azure Maps (e.g. germanywestcentral).')
@allowed([
  'westeurope'
  'northeurope'
  'westus2'
  'eastus'
  'westcentralus'
  'global'
])
param azureMapsLocation string = 'westeurope'

@metadata({ category: 'Monitoring' })
@description('Enable operational email alert for probable service outage (5xx/504 spike or low success rate).')
param enableServiceOutageAlert bool = true

@metadata({ category: 'Monitoring' })
@description('Deploy the monitoring stack (Log Analytics, Application Insights, action groups, and KQL alerts). Default: true.')
@allowed(['true', 'false'])
param enableMonitoring string = 'true'

@metadata({ category: 'Monitoring' })
@description('Enable operational email alert for auth/config regressions (AUTH_CONFIG_* reason codes).')
param enableAuthConfigRegressionAlert bool = true

@metadata({ category: 'Monitoring' })
@description('Enable info-only alert for likely attack/noise spikes (high 401/403 from many IPs).')
param enableLikelyAttackInfoAlert bool = true

@metadata({ category: 'Monitoring' })
@description('KQL alert evaluation frequency in minutes.')
@minValue(1)
param alertEvaluationFrequencyInMinutes int = 5

@metadata({ category: 'Monitoring' })
@description('KQL alert lookback window in minutes.')
@minValue(5)
param alertWindowInMinutes int = 15

@metadata({ category: 'Monitoring' })
@description('Minimum total requests in window before service outage alert can fire.')
@minValue(1)
param serviceOutageMinRequests int = 20

@metadata({ category: 'Monitoring' })
@description('5xx/504 count threshold for service outage alert.')
@minValue(1)
param serviceOutageFailureCountThreshold int = 10

@metadata({ category: 'Monitoring' })
@description('Success-rate percentage threshold below which service outage alert can fire.')
@minValue(1)
@maxValue(99)
param serviceOutageSuccessRatePercentThreshold int = 70

@metadata({ category: 'Monitoring' })
@description('AUTH_CONFIG_* trace count threshold for config-regression alert.')
@minValue(1)
param authConfigRegressionHitsThreshold int = 1

@metadata({ category: 'Monitoring' })
@description('401/403 count threshold for likely-attack info alert.')
@minValue(1)
param likelyAttackDeniedCountThreshold int = 50

@metadata({ category: 'Monitoring' })
@description('Unique client IP threshold for likely-attack info alert.')
@minValue(1)
param likelyAttackUniqueIpThreshold int = 20

@metadata({ category: 'Monitoring' })
@description('Denied-rate percentage threshold for likely-attack info alert.')
@minValue(1)
@maxValue(100)
param likelyAttackDenyRatePercentThreshold int = 80

@metadata({ category: 'Monitoring' })
@description('Minimum successful requests required before likely-attack info alert fires (avoid pure outage overlap).')
@minValue(0)
param likelyAttackMinSuccessThreshold int = 1

@metadata({ category: 'Monitoring' })
@description('Enable info-only alert when a newer GitHub release of the function is available.')
param enableNewReleaseAlert bool = true

@metadata({ category: 'Monitoring' })
@description('Enable operational alert when a hard-deleted Entra object remains referenced as a sponsor (Graph 404).')
param enableBrokenSponsorAlert bool = false

@metadata({ category: 'Monitoring' })
@description('Enable the Application Insights Failure Anomalies smart detector alert rule. Default: false, so the rule stays disabled unless explicitly activated.')
@allowed(['true', 'false'])
param enableFailureAnomaliesAlert string = 'false'

@metadata({ category: 'Monitoring' })
@description('KQL evaluation frequency for the new-release alert in minutes.')
@minValue(5)
param newReleaseAlertEvaluationFrequencyInMinutes int = 60

@metadata({ category: 'Monitoring' })
@description('KQL lookback window for the new-release alert in minutes (default 720 = 12 h covers two 6-hour timer intervals).')
@minValue(60)
param newReleaseAlertWindowInMinutes int = 720

@metadata({ category: 'Monitoring' })
@description('Action group resource IDs for operational email alerts. Leave empty to create alert rules without notifications.')
param operationalActionGroupResourceIds array = []

@metadata({ category: 'Monitoring' })
@description('Action group resource IDs for info-only alerts. Leave empty to create alert rules without notifications.')
param infoActionGroupResourceIds array = []

@metadata({ category: 'Monitoring' })
@description('Optional notification email used to auto-create default operational/info action groups. Leave empty to skip auto-creation.')
param defaultAlertNotificationEmail string = ''

@metadata({ category: 'Monitoring' })
@description('Short name for the auto-created operational action group (max 12 chars).')
@maxLength(12)
param defaultOperationalActionGroupShortName string = 'GSIOps'

@metadata({ category: 'Monitoring' })
@description('Short name for the auto-created info action group (max 12 chars).')
@maxLength(12)
param defaultInfoActionGroupShortName string = 'GSIInfo'

@metadata({ category: 'Telemetry' })
@description('Enable Customer Usage Attribution (CUA): an empty nested deployment named pid-18fb4033-c9f3-41fa-a5db-e3a03b012939 is created in your resource group. Microsoft forwards aggregated Azure consumption figures for that GUID to Workoho via Partner Center — no personal data or resource details ever leave your subscription. Set to false to opt out. See https://aka.ms/partnercenter-attribution')
param enableTelemetry bool = true

var deployAzureMapsEnabled = deployAzureMaps == 'true'
var enableMonitoringEnabled = enableMonitoring == 'true'
var enableFailureAnomaliesAlertEnabled = enableFailureAnomaliesAlert == 'true'
var alwaysReadyInstancesValue = int(alwaysReadyInstances)
var maximumFlexInstancesValue = int(maximumFlexInstances)
var instanceMemoryMBValue = instanceMemoryMB == '512' ? 512 : 2048
var repositoryUrl = 'https://github.com/workoho/spfx-guest-sponsor-info'
var docsUrl = 'https://guest-sponsor-info.workoho.cloud'
var licenseId = 'PolyForm-Shield-1.0.0'
var baseReleaseUrl = '${repositoryUrl}/releases'
// Release version of this template, stamped by scripts/set-version.sh.
var templateReleaseVersion = loadJsonContent('version.json').version
// Strip a leading 'v' from appVersion so both '1.4.2' and 'v1.4.2' work correctly.
var requestedAppVersion = startsWith(appVersion, 'v') ? substring(appVersion, 1) : appVersion
// "latest" resolves to this template's own release instead of GitHub's mutable
// releases/latest redirect, so a deployment is reproducible from the template.
var resolvedAppVersion = appVersion == 'latest' ? templateReleaseVersion : requestedAppVersion
var resolvedPackageUrl = !empty(packageUrl)
  ? packageUrl
  : '${baseReleaseUrl}/download/v${resolvedAppVersion}/released-package.zip'
var baseBuiltInTags = {
  application: 'guest-sponsor-info'
  'managed-by': 'bicep'
  'repository-url': repositoryUrl
  'documentation-url': docsUrl
  'support-url': '${repositoryUrl}/issues'
  publisher: 'Workoho GmbH'
  license: licenseId
  source: repositoryUrl
  'package-version': resolvedAppVersion
}
var environmentTag = empty(environment)
  ? {}
  : {
      environment: environment
    }
var criticalityTag = empty(criticality)
  ? {}
  : {
      criticality: criticality
    }
var optionalBuiltInTags = union(environmentTag, criticalityTag)
var builtInTags = union(baseBuiltInTags, optionalBuiltInTags)
var effectiveTags = union(builtInTags, tags)
var resourceGroupEffectiveTags = union(resourceGroup().tags, effectiveTags)
var azureMapsName = empty(azureMapsAccountName)
  ? toLower('maps${uniqueString(resourceGroup().id, functionAppName)}')
  : toLower(azureMapsAccountName)

// ── Customer Usage Attribution (Partner Center tracking) ─────────────────────
// Empty nested deployment whose name carries the Partner Center GUID. Azure
// records this GUID against every resource group deployment that includes this
// template, allowing Workoho to see adoption metrics in Partner Center without
// collecting any customer data. See https://learn.microsoft.com/partner-center/marketplace-offers/azure-partner-customer-usage-attribution
// The no-deployments-resources rule is suppressed: Microsoft's CUA pattern
// intentionally requires a named nested deployment — a Bicep module cannot
// carry the pid- prefix required for attribution.
#disable-next-line no-deployments-resources
resource partnerAttribution 'Microsoft.Resources/deployments@2026-06-01' = if (enableTelemetry) {
  name: 'pid-18fb4033-c9f3-41fa-a5db-e3a03b012939'
  properties: {
    mode: 'Incremental'
    template: {
      '$schema': 'https://schema.management.azure.com/schemas/2019-04-01/deploymentTemplate.json#'
      contentVersion: '1.0.0.0'
      resources: []
    }
  }
}

// Keep azd-owned resource group tags such as azd-env-name and add the same
// workload metadata that is applied to the deployed resources.
resource resourceGroupTags 'Microsoft.Resources/tags@2025-04-01' = {
  name: 'default'
  properties: {
    tags: resourceGroupEffectiveTags
  }
}

// ── Monitoring module ────────────────────────────────────────────────────────
// Log Analytics, Application Insights, Action Groups, and KQL alert rules are
// managed in a dedicated module to keep this orchestration template focused.
module monitoring './modules/monitoring.bicep' = if (enableMonitoringEnabled) {
  name: 'monitoring'
  params: {
    location: location
    functionAppName: functionAppName
    tags: effectiveTags
    enableServiceOutageAlert: enableServiceOutageAlert
    enableAuthConfigRegressionAlert: enableAuthConfigRegressionAlert
    enableLikelyAttackInfoAlert: enableLikelyAttackInfoAlert
    alertEvaluationFrequencyInMinutes: alertEvaluationFrequencyInMinutes
    alertWindowInMinutes: alertWindowInMinutes
    serviceOutageMinRequests: serviceOutageMinRequests
    serviceOutageFailureCountThreshold: serviceOutageFailureCountThreshold
    serviceOutageSuccessRatePercentThreshold: serviceOutageSuccessRatePercentThreshold
    authConfigRegressionHitsThreshold: authConfigRegressionHitsThreshold
    likelyAttackDeniedCountThreshold: likelyAttackDeniedCountThreshold
    likelyAttackUniqueIpThreshold: likelyAttackUniqueIpThreshold
    likelyAttackDenyRatePercentThreshold: likelyAttackDenyRatePercentThreshold
    likelyAttackMinSuccessThreshold: likelyAttackMinSuccessThreshold
    enableNewReleaseAlert: enableNewReleaseAlert
    newReleaseAlertEvaluationFrequencyInMinutes: newReleaseAlertEvaluationFrequencyInMinutes
    newReleaseAlertWindowInMinutes: newReleaseAlertWindowInMinutes
    enableBrokenSponsorAlert: enableBrokenSponsorAlert
    enableFailureAnomaliesAlert: enableFailureAnomaliesAlertEnabled
    operationalActionGroupResourceIds: operationalActionGroupResourceIds
    infoActionGroupResourceIds: infoActionGroupResourceIds
    defaultAlertNotificationEmail: defaultAlertNotificationEmail
    defaultOperationalActionGroupShortName: defaultOperationalActionGroupShortName
    defaultInfoActionGroupShortName: defaultInfoActionGroupShortName
  }
}

// ── Function App module ───────────────────────────────────────────────────────
// Storage Account, App Service Plan (FC1/Flex Consumption), Function App,
// EasyAuth, OneDeploy publishing, and storage role assignments are all
// managed in a dedicated module.
module functionApp './modules/functionapp.bicep' = {
  params: {
    location: location
    functionAppName: functionAppName
    alwaysReadyInstances: alwaysReadyInstancesValue
    maximumFlexInstances: maximumFlexInstancesValue
    instanceMemoryMB: instanceMemoryMBValue
    resolvedPackageUrl: resolvedPackageUrl
    appVersion: resolvedAppVersion
    tenantId: tenantId
    tenantName: tenantName
    appClientId: appClientId
    appInsightsName: enableMonitoringEnabled
      #disable-next-line BCP318 // Safe: monitoring module is always deployed when enableMonitoringEnabled=true.
      ? monitoring.outputs.appInsightsName
      : ''
    azureMapsAccountName: deployAzureMapsEnabled ? azureMapsAccount.name : ''
    tags: effectiveTags
    systemAssignedIdentity: systemAssignedIdentity
  }
}

// ── Azure Maps account (optional; used by inline map preview in SPFx card) ───
// Key authentication is off: the Function renders the map with its managed
// identity (role assignment in modules/functionapp.bicep), so no key exists
// that could reach the browser. Re-deploying an installation that still used
// a key switches it off here as well.
resource azureMapsAccount 'Microsoft.Maps/accounts@2023-06-01' = if (deployAzureMapsEnabled) {
  name: azureMapsName
  location: azureMapsLocation
  tags: effectiveTags
  sku: {
    name: 'G2'
  }
  kind: 'Gen2'
  properties: {
    disableLocalAuth: true
  }
}

// ── Outputs ──────────────────────────────────────────────────────────────────

@description('The base URL of the deployed Function App. Paste this into the SPFx web part property pane (Azure Function Base URL field).')
output functionAppUrl string = functionApp.outputs.functionAppUrl

@description('The full function endpoint URL — use this for curl/Postman testing or health checks. The web part property pane only needs the base URL (functionAppUrl).')
output sponsorApiEndpointUrl string = functionApp.outputs.sponsorApiEndpointUrl

@description('Object ID (principalId) of the user-assigned managed identity the Function App runs as — needed for setup-graph-permissions.ps1.')
output managedIdentityObjectId string = functionApp.outputs.managedIdentityObjectId

@description('Client ID of the user-assigned managed identity the Function App runs as.')
output managedIdentityClientId string = functionApp.outputs.managedIdentityClientId

@description('Name of the Application Insights component (empty when enableMonitoring=false).')
#disable-next-line BCP318
output appInsightsName string = enableMonitoringEnabled ? monitoring.outputs.appInsightsName : ''

@description('Azure Maps account name (empty when deployAzureMaps=false).')
output azureMapsAccountName string = deployAzureMapsEnabled ? azureMapsAccount.name : ''

@description('Name of the Storage Account. For Flex Consumption: this account hosts the deployment container configured on the Function App. Re-run the deployment wizard or use az functionapp deployment source config-zip to publish updated code. For Consumption: the runtime uses this account for trigger state and blob/queue/table operations.')
output deploymentStorageAccountName string = functionApp.outputs.deploymentStorageAccountName

@description('The function package version deployed, as SemVer without "v" prefix. "latest" resolves to the release this template belongs to.')
output deployedAppVersion string = resolvedAppVersion

@description('The Function App name (auto-generated or explicitly supplied).')
output functionAppName string = functionApp.outputs.functionAppName
