<#
.SYNOPSIS
  Deploys the Microsoft To Do MCP server (HTTP mode) to Azure Container Apps.

.DESCRIPTION
  Safe to run again. On each run it:
    1. Creates the resource group and base resources (Key Vault, ACR, storage, Container Apps environment).
    2. Creates or updates the single-tenant Entra app, its Graph permissions and redirect URI,
       and grants tenant-wide admin consent.
    3. Puts the client secret and the two server keys in Key Vault. The keys are created once
       and never replaced: replacing either one signs everyone out.
    4. Builds the image in ACR and deploys the container app.

  Needs: Azure CLI 2.60+ signed in (az login) as someone who can create resources in the
  subscription and app registrations in Entra. Admin consent needs a Global Admin, Privileged
  Role Admin or Cloud Application Admin. Run it from the repo root or the infra folder.

.EXAMPLE
  ./infra/deploy.ps1 -ResourceGroup rg-todo-mcp -Location westus2
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory)] [string] $ResourceGroup,
  [string] $Location = 'westus2',
  [string] $NamePrefix = 'vltodomcp',
  [string] $AppDisplayName = 'Vetnique To Do MCP',
  # Redirect URIs MCP clients (claude.ai, Copilot Studio) may register with this server.
  [string] $RedirectUriPatterns = 'https://claude.ai/*',
  # Optional allow-list: object ids, UPNs or emails, comma-separated. Empty = anyone in the tenant.
  [string] $AllowedUsers = '',
  [ValidateRange(0, 1)] [int] $MinReplicas = 0,
  # Add a new client secret even if the app already has one in Key Vault.
  [switch] $RotateClientSecret,
  # Skip the admin consent step (for example, if someone else grants it in the portal).
  [switch] $SkipAdminConsent
)

$ErrorActionPreference = 'Stop'
# az acr build streams the build log, which holds Unicode (pnpm prints ✓). On Windows the CLI's
# Python writes in cp1252 by default and crashes on it, so make it write UTF-8.
$env:PYTHONIOENCODING = 'utf-8'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$RepoRoot = Split-Path -Parent $PSScriptRoot
if (-not (Test-Path (Join-Path $RepoRoot 'Dockerfile'))) { $RepoRoot = (Get-Location).Path }
$Bicep = Join-Path $RepoRoot 'infra/main.bicep'

function Invoke-Az {
  # Runs az and throws on a non-zero exit, so a failed step stops the script.
  $out = & az @args
  if ($LASTEXITCODE -ne 0) { throw "az $($args -join ' ') failed (exit $LASTEXITCODE)" }
  return $out
}

function New-RandomKey {
  $bytes = New-Object byte[] 48
  [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($bytes)
  return [Convert]::ToBase64String($bytes)
}

function Set-KvSecret([string] $Vault, [string] $Name, [string] $Value) {
  # Writes through a temp file so the value never appears on a command line or in history.
  $tmp = New-TemporaryFile
  try {
    Set-Content -Path $tmp -Value $Value -NoNewline -Encoding ascii
    for ($i = 1; $i -le 12; $i++) {
      & az keyvault secret set --vault-name $Vault --name $Name --file $tmp --encoding ascii --output none 2>$null
      if ($LASTEXITCODE -eq 0) { return }
      Write-Host "  Waiting for Key Vault permissions to apply ($i/12)..."
      Start-Sleep -Seconds 10
    }
    throw "Could not write secret $Name to $Vault"
  } finally { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
}

function Test-KvSecret([string] $Vault, [string] $Name) {
  & az keyvault secret show --vault-name $Vault --name $Name --query id --output tsv 2>$null | Out-Null
  return ($LASTEXITCODE -eq 0)
}

# ---------------------------------------------------------------------------
Write-Host "==> Checking Azure sign-in"
$account = Invoke-Az account show --output json | ConvertFrom-Json
$tenantId = $account.tenantId
$deployerId = Invoke-Az ad signed-in-user show --query id --output tsv
Write-Host "  Subscription: $($account.name)  Tenant: $tenantId"

Write-Host "==> Resource group $ResourceGroup ($Location)"
Invoke-Az group create --name $ResourceGroup --location $Location --output none

Write-Host "==> Base resources (phase 1)"
$phase1 = Invoke-Az deployment group create --resource-group $ResourceGroup --template-file $Bicep `
  --parameters namePrefix=$NamePrefix deployerObjectId=$deployerId deployApp=false `
  --query properties.outputs --output json | ConvertFrom-Json
$baseUrl = $phase1.baseUrl.value
$redirectUri = $phase1.redirectUri.value
$kvName = $phase1.keyVaultName.value
$acrName = $phase1.acrName.value
Write-Host "  Server URL will be $baseUrl"

# ---------------------------------------------------------------------------
Write-Host "==> Entra app '$AppDisplayName'"
$appId = Invoke-Az ad app list --display-name $AppDisplayName --query "[0].appId" --output tsv
$newApp = [string]::IsNullOrWhiteSpace($appId)
if ($newApp) {
  $appId = Invoke-Az ad app create --display-name $AppDisplayName --sign-in-audience AzureADMyOrg `
    --web-redirect-uris $redirectUri --query appId --output tsv
  Write-Host "  Created app $appId"
} else {
  Invoke-Az ad app update --id $appId --web-redirect-uris $redirectUri --output none
  Write-Host "  Updated app $appId"
}

# Delegated Graph permissions, looked up by name so no GUIDs are hard-coded.
$graphAppId = '00000003-0000-0000-c000-000000000000'
$scopeNames = 'openid','profile','email','offline_access','User.Read','Tasks.Read','Tasks.ReadWrite','Tasks.Read.Shared','Tasks.ReadWrite.Shared'
$graphScopes = Invoke-Az ad sp show --id $graphAppId --query oauth2PermissionScopes --output json | ConvertFrom-Json
$access = foreach ($name in $scopeNames) {
  $scope = $graphScopes | Where-Object { $_.value -eq $name }
  if (-not $scope) { throw "Graph scope $name not found" }
  @{ id = $scope.id; type = 'Scope' }
}
$rra = ConvertTo-Json -Depth 5 -InputObject @(@{ resourceAppId = $graphAppId; resourceAccess = @($access) })
$rraFile = New-TemporaryFile
Set-Content -Path $rraFile -Value $rra -Encoding ascii
Invoke-Az ad app update --id $appId --required-resource-accesses "@$rraFile" --output none
Remove-Item $rraFile -Force

& az ad sp show --id $appId --query id --output tsv 2>$null | Out-Null
if ($LASTEXITCODE -ne 0) { Invoke-Az ad sp create --id $appId --output none; Write-Host "  Created enterprise app" }

if (-not $SkipAdminConsent) {
  Write-Host "  Granting admin consent (retries while the new app replicates)"
  $granted = $false
  for ($i = 1; $i -le 6 -and -not $granted; $i++) {
    & az ad app permission admin-consent --id $appId 2>$null
    if ($LASTEXITCODE -eq 0) { $granted = $true } else { Start-Sleep -Seconds 15 }
  }
  if (-not $granted) { Write-Warning "Admin consent failed. Grant it in Entra > App registrations > $AppDisplayName > API permissions." }
}

# ---------------------------------------------------------------------------
Write-Host "==> Key Vault secrets ($kvName)"
if ($newApp -or $RotateClientSecret -or -not (Test-KvSecret $kvName 'client-secret')) {
  $secret = Invoke-Az ad app credential reset --id $appId --append --display-name "container-app $(Get-Date -Format yyyyMMdd)" `
    --years 1 --query password --output tsv
  Set-KvSecret $kvName 'client-secret' $secret
  $secret = $null
  Write-Host "  Stored a new client secret (expires in 1 year: set a reminder)"
} else { Write-Host "  Client secret already stored" }

foreach ($name in 'jwt-signing-key','token-encryption-key') {
  if (Test-KvSecret $kvName $name) { Write-Host "  $name already stored (kept)" }
  else { Set-KvSecret $kvName $name (New-RandomKey); Write-Host "  Created $name" }
}

# ---------------------------------------------------------------------------
$tag = "mstodo-mcp:$(Get-Date -Format yyyyMMdd-HHmmss)"
Write-Host "==> Building $tag in $acrName"
Invoke-Az acr build --registry $acrName --image $tag $RepoRoot --output none

Write-Host "==> Container app (phase 2)"
$phase2 = Invoke-Az deployment group create --resource-group $ResourceGroup --template-file $Bicep `
  --parameters namePrefix=$NamePrefix deployerObjectId=$deployerId deployApp=true `
    clientId=$appId tenantId=$tenantId image=$tag minReplicas=$MinReplicas `
    redirectUriPatterns=$RedirectUriPatterns allowedUsers=$AllowedUsers `
  --query properties.outputs --output json | ConvertFrom-Json

$mcpUrl = $phase2.mcpUrl.value
Write-Host ""
Write-Host "Done."
Write-Host "  MCP URL:  $mcpUrl"
Write-Host "  Check:    $baseUrl/health  (should return 200)"
Write-Host "  claude.ai: Organization settings > Connectors > Add > Custom > Web, URL $mcpUrl"
