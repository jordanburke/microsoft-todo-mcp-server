// Microsoft To Do MCP (HTTP mode) on Azure Container Apps.
//
// Deployed twice by infra/deploy.ps1:
//   1. deployApp = false: identity, Key Vault, ACR, Log Analytics, storage and the Container Apps
//      environment. Its outputs give the app's future URL, which the Entra app needs.
//   2. deployApp = true: the container app itself, once the Entra app exists, its secret and the
//      two server keys are in Key Vault, and the image is in ACR.

targetScope = 'resourceGroup'

@description('Short prefix for resource names, lower case letters and digits.')
@maxLength(12)
param namePrefix string = 'vltodomcp'

param location string = resourceGroup().location

@description('Object id of the person running the deploy. Gets Key Vault Secrets Officer so the script can write secrets.')
param deployerObjectId string

param deployApp bool = false

@description('Entra app (client) id. Needed when deployApp = true.')
param clientId string = ''

@description('Entra tenant id (GUID). Sign-ins from other tenants are refused.')
param tenantId string = tenant().tenantId

@description('Image in ACR, for example mstodo-mcp:20261208-1. Needed when deployApp = true.')
param image string = ''

@description('Comma-separated redirect URI patterns MCP clients may register with this server.')
param redirectUriPatterns string = 'https://claude.ai/*'

@description('Optional comma-separated allow-list (object ids, UPNs or emails). Empty allows anyone in the tenant.')
param allowedUsers string = ''

@description('0 lets the app scale to zero (cold start of a few seconds). 1 keeps it warm.')
@minValue(0)
@maxValue(1)
param minReplicas int = 0

var suffix = uniqueString(resourceGroup().id)
var appName = '${namePrefix}-app'
var kvName = take('${namePrefix}kv${suffix}', 24)
var acrName = take('${namePrefix}acr${suffix}', 50)
var storageName = take('${namePrefix}st${suffix}', 24)
var shareName = 'http-store'

// Built-in role definition ids.
var roleAcrPull = '7f951dda-4ed3-4680-a7ca-43fe172d538d'
var roleKvSecretsUser = '4633458b-17de-408a-b874-0445c86b69e6'
var roleKvSecretsOfficer = 'b86a8fe4-44ce-4948-aee5-eccb2c155cd7'

resource identity 'Microsoft.ManagedIdentity/userAssignedIdentities@2023-01-31' = {
  name: '${namePrefix}-id'
  location: location
}

resource logs 'Microsoft.OperationalInsights/workspaces@2023-09-01' = {
  name: '${namePrefix}-logs'
  location: location
  properties: {
    sku: { name: 'PerGB2018' }
    retentionInDays: 30
  }
}

resource kv 'Microsoft.KeyVault/vaults@2023-07-01' = {
  name: kvName
  location: location
  properties: {
    tenantId: tenant().tenantId
    sku: { family: 'A', name: 'standard' }
    enableRbacAuthorization: true
    enableSoftDelete: true
    softDeleteRetentionInDays: 30
    enablePurgeProtection: true
  }
}

resource kvAppRead 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: kv
  name: guid(kv.id, identity.id, roleKvSecretsUser)
  properties: {
    principalId: identity.properties.principalId
    principalType: 'ServicePrincipal'
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roleKvSecretsUser)
  }
}

resource kvDeployerWrite 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: kv
  name: guid(kv.id, deployerObjectId, roleKvSecretsOfficer)
  properties: {
    principalId: deployerObjectId
    principalType: 'User'
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roleKvSecretsOfficer)
  }
}

resource acr 'Microsoft.ContainerRegistry/registries@2023-07-01' = {
  name: acrName
  location: location
  sku: { name: 'Basic' }
  properties: { adminUserEnabled: false }
}

resource acrPull 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  scope: acr
  name: guid(acr.id, identity.id, roleAcrPull)
  properties: {
    principalId: identity.properties.principalId
    principalType: 'ServicePrincipal'
    roleDefinitionId: subscriptionResourceId('Microsoft.Authorization/roleDefinitions', roleAcrPull)
  }
}

// Sign-ins and Microsoft's tokens, encrypted by the server with TOKEN_ENCRYPTION_KEY.
resource storage 'Microsoft.Storage/storageAccounts@2023-05-01' = {
  name: storageName
  location: location
  kind: 'StorageV2'
  sku: { name: 'Standard_LRS' }
  properties: {
    minimumTlsVersion: 'TLS1_2'
    allowBlobPublicAccess: false
    supportsHttpsTrafficOnly: true
  }
}

resource fileService 'Microsoft.Storage/storageAccounts/fileServices@2023-05-01' = {
  parent: storage
  name: 'default'
}

resource share 'Microsoft.Storage/storageAccounts/fileServices/shares@2023-05-01' = {
  parent: fileService
  name: shareName
  properties: { shareQuota: 1 }
}

resource env 'Microsoft.App/managedEnvironments@2024-03-01' = {
  name: '${namePrefix}-env'
  location: location
  properties: {
    appLogsConfiguration: {
      destination: 'log-analytics'
      logAnalyticsConfiguration: {
        customerId: logs.properties.customerId
        sharedKey: logs.listKeys().primarySharedKey
      }
    }
  }
}

resource envStorage 'Microsoft.App/managedEnvironments/storages@2024-03-01' = {
  parent: env
  name: 'httpstore'
  properties: {
    azureFile: {
      accountName: storage.name
      accountKey: storage.listKeys().keys[0].value
      shareName: shareName
      accessMode: 'ReadWrite'
    }
  }
}

var baseUrl = 'https://${appName}.${env.properties.defaultDomain}'

resource app 'Microsoft.App/containerApps@2024-03-01' = if (deployApp) {
  name: appName
  location: location
  identity: {
    type: 'UserAssigned'
    userAssignedIdentities: { '${identity.id}': {} }
  }
  dependsOn: [ kvAppRead, acrPull ]
  properties: {
    managedEnvironmentId: env.id
    configuration: {
      activeRevisionsMode: 'Single'
      ingress: {
        external: true
        targetPort: 3100
        transport: 'http'
        allowInsecure: false
      }
      registries: [
        { server: acr.properties.loginServer, identity: identity.id }
      ]
      secrets: [
        { name: 'client-secret', keyVaultUrl: '${kv.properties.vaultUri}secrets/client-secret', identity: identity.id }
        { name: 'jwt-signing-key', keyVaultUrl: '${kv.properties.vaultUri}secrets/jwt-signing-key', identity: identity.id }
        { name: 'token-encryption-key', keyVaultUrl: '${kv.properties.vaultUri}secrets/token-encryption-key', identity: identity.id }
      ]
    }
    template: {
      containers: [
        {
          name: 'mstodo-mcp'
          image: '${acr.properties.loginServer}/${image}'
          resources: { cpu: json('0.25'), memory: '0.5Gi' }
          env: concat([
            { name: 'MSTODO_HTTP_BASE_URL', value: baseUrl }
            { name: 'MSTODO_HTTP_HOST', value: '0.0.0.0' }
            { name: 'MSTODO_HTTP_PORT', value: '3100' }
            { name: 'MSTODO_HTTP_STORE', value: '/data/http-store' }
            { name: 'MSTODO_HTTP_REDIRECT_URIS', value: redirectUriPatterns }
            { name: 'CLIENT_ID', value: clientId }
            { name: 'TENANT_ID', value: tenantId }
            { name: 'CLIENT_SECRET', secretRef: 'client-secret' }
            { name: 'JWT_SIGNING_KEY', secretRef: 'jwt-signing-key' }
            { name: 'TOKEN_ENCRYPTION_KEY', secretRef: 'token-encryption-key' }
          ], empty(allowedUsers) ? [] : [
            { name: 'MSTODO_HTTP_ALLOWED_USERS', value: allowedUsers }
          ])
          volumeMounts: [
            { volumeName: 'httpstore', mountPath: '/data' }
          ]
          probes: [
            { type: 'Liveness', httpGet: { path: '/health', port: 3100 }, periodSeconds: 30 }
            { type: 'Readiness', httpGet: { path: '/health', port: 3100 }, periodSeconds: 10 }
          ]
        }
      ]
      volumes: [
        {
          name: 'httpstore'
          storageType: 'AzureFile'
          storageName: envStorage.name
          // The container runs as "node" (uid 1000); SMB mounts are root-owned without this.
          mountOptions: 'uid=1000,gid=1000,dir_mode=0700,file_mode=0600'
        }
      ]
      // One replica: the sign-in store is a shared folder, and one is plenty for a company this size.
      scale: { minReplicas: minReplicas, maxReplicas: 1 }
    }
  }
}

output baseUrl string = baseUrl
output redirectUri string = '${baseUrl}/oauth/callback'
output mcpUrl string = '${baseUrl}/mcp'
output keyVaultName string = kv.name
output acrName string = acr.name
