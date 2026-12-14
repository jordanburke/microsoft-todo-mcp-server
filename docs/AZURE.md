# Deploying to Azure Container Apps (Vetnique)

This fork runs the server's HTTP mode (`mstodo-http`) on Azure Container Apps so anyone in the tenant can use it from claude.ai and Copilot Studio. Each person signs in with their own Entra account and sees their own To Do lists, plus any lists shared with them.

## What gets created

`infra/main.bicep` creates a user-assigned managed identity, Key Vault (RBAC), a Basic Azure Container Registry, Log Analytics, a storage account with a 1 GiB Azure Files share, a Container Apps environment, and the container app. The share holds the server's encrypted sign-in store, so people stay signed in across restarts and scale-to-zero. The app runs one replica.

`infra/deploy.ps1` also creates a single-tenant Entra app with the delegated Graph scopes the server asks for (`User.Read`, `Tasks.Read`, `Tasks.ReadWrite`, `Tasks.Read.Shared`, `Tasks.ReadWrite.Shared`, plus `openid`, `profile`, `email`, `offline_access`), and grants admin consent.

## Deploy

You need the Azure CLI (2.60 or later), signed in with `az login`, with rights to create resources and app registrations. Admin consent needs Global Admin, Privileged Role Admin or Cloud Application Admin.

```powershell
git clone https://github.com/vetmrckneed/microsoft-todo-mcp-server
cd microsoft-todo-mcp-server
git checkout azure-container-apps
./infra/deploy.ps1 -ResourceGroup rg-todo-mcp -Location westus2
```

The script is safe to run again. Run it again to deploy a new image after you change the code. It never replaces `jwt-signing-key` or `token-encryption-key` in Key Vault, because replacing either one signs everyone out.

## Connect claude.ai

In claude.ai, go to **Organization settings > Connectors > Add > Custom > Web** and enter the MCP URL the script prints (it ends in `/mcp`). Leave the OAuth client on automatic registration. The server handles registration itself, so you don't need a client ID or secret. Members then connect from **Customize > Connectors** and sign in with Microsoft.

## Connect Copilot Studio

Add Copilot Studio's redirect URI to the allowed patterns and run the script again:

```powershell
./infra/deploy.ps1 -ResourceGroup rg-todo-mcp -RedirectUriPatterns "https://claude.ai/*,https://<copilot-redirect-host>/*"
```

Copilot Studio shows its redirect URI when you add an MCP server with OAuth. This setup is not yet tested with Copilot Studio.

## Limit who can sign in

By default, anyone in the tenant can sign in, and each person sees only their own data. To limit it, either pass `-AllowedUsers "a@vetnique.com,b@vetnique.com"`, or turn on **Assignment required** on the enterprise app in Entra and assign a group.

## Upkeep

The Entra client secret expires one year after the deploy. Run `./infra/deploy.ps1 -ResourceGroup rg-todo-mcp -RotateClientSecret` before then. Logs are in the Log Analytics workspace (`ContainerAppConsoleLogs_CL`).

To pull upstream fixes, use **Sync fork** on GitHub, merge `main` into this branch, and run the script again.
