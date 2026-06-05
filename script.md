# Enterprise Teams Agent — Fresh Environment Setup

End-to-end runbook to deploy a .NET 8 Microsoft 365 Agents SDK bot that wraps a Microsoft Foundry persistent agent and surfaces it in Microsoft Teams via Azure Bot Service + Azure App Service. All steps verified on Windows + PowerShell + Azure CLI.

---

## 0. Prerequisites

- **Windows + PowerShell 7** (commands assume `pwsh`)
- **.NET 8 SDK** — installed at `C:\Program Files\dotnet\dotnet.exe` (not on PATH; use full path)
- **Azure CLI 2.60+** (`az --version`)
- **Azure subscription** with permission to create resource groups, role assignments, App Service, Bot Service, Cognitive Services
- **Microsoft 365 tenant admin** (or app-catalog upload permission) for publishing the Teams app
- **Existing Microsoft Foundry project** with a model deployment (e.g. `gpt-4o`)

Set up shell variables (reuse in all later steps):

```powershell
$dotnet  = "C:\Program Files\dotnet\dotnet.exe"
$tenantId      = "<your-tenant-guid>"
$subId         = "<your-subscription-guid>"
$rg            = "rg-<name>-demo"
$location      = "westus2"                            # F1 plan quota confirmed here
$foundryAcct   = "<foundry-account-name>"             # Cognitive Services account
$foundryProj   = "<foundry-project-name>"             # AI project under the account
$foundryEndpt  = "https://$foundryAcct.services.ai.azure.com/api/projects/$foundryProj"
$modelDeploy   = "gpt-4o"

$uamiName      = "uami-teamsagent"
$botName       = "bot-teamsagent"
$planName      = "asp-teamsagent-$location"
$appName       = "app-teamsagent-$(Get-Random -Minimum 1000 -Maximum 9999)"  # must be globally unique

az login --tenant $tenantId
az account set --subscription $subId
```

---

## 1. Azure resources

### 1.1 Resource group + user-assigned managed identity

```powershell
az group create -n $rg -l $location

az identity create -g $rg -n $uamiName -l $location

$uami = az identity show -g $rg -n $uamiName -o json | ConvertFrom-Json
$uamiClientId    = $uami.clientId
$uamiPrincipalId = $uami.principalId
$uamiResourceId  = $uami.id
"$uamiClientId / $uamiPrincipalId"
```

### 1.2 Role assignments — Foundry data plane

The Foundry agents API enforces RBAC at the **project sub-resource scope**, not the account scope. Assign roles at both for safety, but the project scope is the critical one.

```powershell
$acctScope = "/subscriptions/$subId/resourceGroups/$rg/providers/Microsoft.CognitiveServices/accounts/$foundryAcct"
$projScope = "$acctScope/projects/$foundryProj"

foreach ($scope in @($acctScope, $projScope)) {
  az role assignment create `
    --assignee-object-id $uamiPrincipalId --assignee-principal-type ServicePrincipal `
    --role "Cognitive Services User" --scope $scope
  az role assignment create `
    --assignee-object-id $uamiPrincipalId --assignee-principal-type ServicePrincipal `
    --role "Azure AI Developer" --scope $scope
  az role assignment create `
    --assignee-object-id $uamiPrincipalId --assignee-principal-type ServicePrincipal `
    --role "Cognitive Services OpenAI User" --scope $scope
}
```

> Required data action is `Microsoft.CognitiveServices/accounts/AIServices/agents/read` — `Cognitive Services User` grants `Microsoft.CognitiveServices/*` which covers it. `Azure AI Administrator` does NOT include this data action.

### 1.3 Register required providers

```powershell
az provider register --namespace Microsoft.Web --wait
az provider register --namespace Microsoft.BotService --wait
az provider register --namespace Microsoft.CognitiveServices --wait
```

### 1.4 App Service plan + Web App (Windows F1)

> Linux F1 still consumes VM quota and fails in most regions when quota=0. **Windows F1 in westus2** works without VM quota.

```powershell
az appservice plan create -g $rg -n $planName --sku F1 --location $location  # Windows by default

az webapp create -g $rg -p $planName -n $appName --runtime "dotnet:8"

# Attach the UAMI
az webapp identity assign -g $rg -n $appName --identities $uamiResourceId

# App settings (UAMI clientId tells DefaultAzureCredential which identity to use)
az webapp config appsettings set -g $rg -n $appName --settings `
  AZURE_CLIENT_ID=$uamiClientId `
  ASPNETCORE_ENVIRONMENT=Production
```

### 1.5 Azure Bot resource (UserAssignedMSI)

```powershell
az bot create -g $rg -n $botName --app-type UserAssignedMSI `
  --appid $uamiClientId --tenant-id $tenantId `
  --msi-resource-id $uamiResourceId `
  --endpoint "https://$appName.azurewebsites.net/api/messages" `
  --sku F0
```

Enable channels (Teams + Web Chat for testing):

```powershell
az bot msteams create -g $rg -n $botName
# Web Chat is enabled by default; Direct Line optional
```

Verify `msaAppMSIResourceId` actually persisted (read via raw ARM — `az bot show` under-reports it):

```powershell
az rest --method GET --url "https://management.azure.com/subscriptions/$subId/resourceGroups/$rg/providers/Microsoft.BotService/botServices/$botName?api-version=2022-09-15" `
  --query "properties.{appId:msaAppId,type:msaAppType,msi:msaAppMSIResourceId,endpoint:endpoint}"
```

If `msi` is null, PATCH it directly:

```powershell
$body = @{
  properties = @{
    msaAppMSIResourceId = $uamiResourceId
    msaAppType          = "UserAssignedMSI"
    msaAppId            = $uamiClientId
    msaAppTenantId      = $tenantId
    endpoint            = "https://$appName.azurewebsites.net/api/messages"
    displayName         = $botName
  }
} | ConvertTo-Json -Depth 5 -Compress
$body | Out-File -Encoding utf8 botpatch.json
az rest --method PATCH `
  --url "https://management.azure.com/subscriptions/$subId/resourceGroups/$rg/providers/Microsoft.BotService/botServices/$botName?api-version=2022-09-15" `
  --body "@botpatch.json"
```

---

## 2. Application code (project layout)

Create folder, scaffold a Web SDK project. Files below are the verified working set.

```text
teamsagent/
  FoundryAgent.csproj
  Program.cs
  EnterpriseTeamsAgent.cs
  AspNetExtensions.cs
  appsettings.json
  teamsApp/
    manifest.json
    color.png     (192x192)
    outline.png   (32x32, transparent)
```

### 2.1 `FoundryAgent.csproj`

```xml
<Project Sdk="Microsoft.NET.Sdk.Web">
  <PropertyGroup>
    <TargetFramework>net8.0</TargetFramework>
    <Nullable>enable</Nullable>
    <ImplicitUsings>enable</ImplicitUsings>
    <RootNamespace>FoundryAgent</RootNamespace>
  </PropertyGroup>

  <ItemGroup>
    <!-- Microsoft Agent Framework (preview) -->
    <PackageReference Include="Microsoft.Agents.AI"         Version="1.0.0-preview.251002.1" />
    <PackageReference Include="Microsoft.Agents.AI.AzureAI" Version="1.0.0-preview.251002.1" />

    <!-- M365 Agents SDK hosting -->
    <PackageReference Include="Microsoft.Agents.Hosting.AspNetCore" Version="1.5.*" />
    <PackageReference Include="Microsoft.Agents.Authentication.Msal" Version="1.5.*" />

    <!-- Auth + telemetry -->
    <PackageReference Include="Azure.Identity" Version="1.17.1" />
    <PackageReference Include="OpenTelemetry"                          Version="1.12.0" />
    <PackageReference Include="OpenTelemetry.Extensions.Hosting"        Version="1.12.0" />
    <PackageReference Include="OpenTelemetry.Instrumentation.AspNetCore" Version="1.12.0" />
    <PackageReference Include="OpenTelemetry.Instrumentation.Http"      Version="1.12.0" />
    <PackageReference Include="OpenTelemetry.Exporter.Console"          Version="1.12.0" />
    <PackageReference Include="Azure.Monitor.OpenTelemetry.Exporter"    Version="1.4.0" />
  </ItemGroup>

  <ItemGroup>
    <None Update="appsettings.json">
      <CopyToOutputDirectory>PreserveNewest</CopyToOutputDirectory>
    </None>
  </ItemGroup>
</Project>
```

### 2.2 `appsettings.json`

```json
{
  "AZURE_AI_FOUNDRY_ENDPOINT": "https://<foundryAcct>.services.ai.azure.com/api/projects/<foundryProj>",
  "AZURE_AI_FOUNDRY_MODEL_DEPLOYMENT": "gpt-4o",
  "AZURE_AI_FOUNDRY_AGENT_ID": "",
  "APPLICATIONINSIGHTS_CONNECTION_STRING": "",

  "Logging": {
    "LogLevel": {
      "Default": "Information",
      "Microsoft.AspNetCore": "Warning",
      "Microsoft.Agents": "Information"
    }
  },
  "AllowedHosts": "*",

  "TokenValidation": {
    "Enabled": true,
    "Audiences": [ "<uamiClientId>" ],
    "TenantId": "<tenantId>"
  },

  "Connections": {
    "ServiceConnection": {
      "Settings": {
        "AuthType": "UserManagedIdentity",
        "AuthorityEndpoint": "https://login.microsoftonline.com",
        "TenantId": "<tenantId>",
        "ClientId": "<uamiClientId>",
        "Scopes": [ "https://api.botframework.com/.default" ]
      }
    }
  },

  "ConnectionsMap": [
    { "ServiceUrl": "*", "Connection": "ServiceConnection" }
  ]
}
```

> Leave `AZURE_AI_FOUNDRY_AGENT_ID` blank on first run — the app creates a persistent agent and prints its ID. Set the value in appsettings (or App Service config) to reuse the same agent across restarts.

### 2.3 `Program.cs`

```csharp
using Azure.AI.Agents.Persistent;
using Azure.Identity;
using Azure.Monitor.OpenTelemetry.Exporter;
using FoundryAgent;
using Microsoft.Agents.AI;
using Microsoft.Agents.Builder.App;
using Microsoft.Agents.Hosting.AspNetCore;
using Microsoft.Agents.Storage;
using OpenTelemetry;
using OpenTelemetry.Resources;
using OpenTelemetry.Trace;

var builder = WebApplication.CreateBuilder(args);

builder.Configuration.AddJsonFile("appsettings.json", optional: true, reloadOnChange: true);
builder.Configuration.AddEnvironmentVariables();
if (builder.Environment.IsDevelopment())
    builder.Configuration.AddUserSecrets<Program>(optional: true);

var endpoint     = builder.Configuration["AZURE_AI_FOUNDRY_ENDPOINT"]    ?? throw new InvalidOperationException("AZURE_AI_FOUNDRY_ENDPOINT");
var deployment   = builder.Configuration["AZURE_AI_FOUNDRY_MODEL_DEPLOYMENT"] ?? throw new InvalidOperationException("AZURE_AI_FOUNDRY_MODEL_DEPLOYMENT");
var existingId   = builder.Configuration["AZURE_AI_FOUNDRY_AGENT_ID"];
var appInsights  = builder.Configuration["APPLICATIONINSIGHTS_CONNECTION_STRING"];

builder.Services.AddOpenTelemetry()
    .ConfigureResource(r => r.AddService("FoundryAgent.Teams"))
    .WithTracing(t =>
    {
        t.AddSource("FoundryAgent.App")
         .AddSource("Microsoft.Agents.AI*")
         .AddSource("Experimental.Microsoft.Extensions.AI")
         .AddSource("Azure.AI.Agents.*")
         .AddAspNetCoreInstrumentation()
         .AddHttpClientInstrumentation();
        if (!string.IsNullOrWhiteSpace(appInsights))
            t.AddAzureMonitorTraceExporter(o => o.ConnectionString = appInsights);
        else
            t.AddConsoleExporter();
    });

var credential       = new DefaultAzureCredential();
var persistentClient = new PersistentAgentsClient(endpoint, credential);

string agentId = existingId ?? string.Empty;
if (string.IsNullOrWhiteSpace(agentId))
{
    var created = await persistentClient.Administration.CreateAgentAsync(
        model: deployment,
        name: "EnterpriseAssistant",
        instructions: "You are a helpful enterprise assistant. Answer clearly and concisely.");
    agentId = created.Value.Id;
    Console.WriteLine($"[FoundryAgent] Created assistant: {agentId} — set AZURE_AI_FOUNDRY_AGENT_ID to reuse.");
}
else
{
    Console.WriteLine($"[FoundryAgent] Reusing assistant: {agentId}");
}

AIAgent aiAgent = await persistentClient.GetAIAgentAsync(agentId);
builder.Services.AddSingleton(aiAgent);

builder.Services.AddHttpClient();
builder.Services.AddSingleton<IStorage, MemoryStorage>();
builder.AddAgentApplicationOptions();
builder.AddAgent<EnterpriseTeamsAgent>();
builder.Services.AddAgentAspNetAuthentication(builder.Configuration);

var app = builder.Build();
app.UseAuthentication();
app.UseAuthorization();
app.MapAgentRootEndpoint();
app.MapAgentApplicationEndpoints(requireAuth: !app.Environment.IsDevelopment());
app.Run();
```

### 2.4 `EnterpriseTeamsAgent.cs`

```csharp
using System.Collections.Concurrent;
using Microsoft.Agents.AI;
using Microsoft.Agents.Builder;
using Microsoft.Agents.Builder.App;
using Microsoft.Agents.Builder.State;
using Microsoft.Agents.Core.Models;

namespace FoundryAgent;

public class EnterpriseTeamsAgent : AgentApplication
{
    private readonly AIAgent _aiAgent;
    private readonly ConcurrentDictionary<string, AgentThread> _threads = new();

    public EnterpriseTeamsAgent(AgentApplicationOptions options, AIAgent aiAgent) : base(options)
    {
        _aiAgent = aiAgent;
        OnConversationUpdate(ConversationUpdateEvents.MembersAdded, OnMembersAddedAsync);
        OnActivity(ActivityTypes.Message, OnMessageAsync);
    }

    private async Task OnMembersAddedAsync(ITurnContext ctx, ITurnState state, CancellationToken ct)
    {
        foreach (var m in ctx.Activity.MembersAdded ?? [])
        {
            if (m.Id != ctx.Activity.Recipient.Id)
                await ctx.SendActivityAsync("Hi! I'm your Enterprise Assistant. Ask me anything.", cancellationToken: ct);
        }
    }

    private async Task OnMessageAsync(ITurnContext ctx, ITurnState state, CancellationToken ct)
    {
        var key    = ctx.Activity.Conversation.Id;
        var thread = _threads.GetOrAdd(key, _ => _aiAgent.GetNewThread());
        var reply  = await _aiAgent.RunAsync(ctx.Activity.Text ?? string.Empty, thread, cancellationToken: ct);
        await ctx.SendActivityAsync(reply.Text, cancellationToken: ct);
    }
}
```

### 2.5 `AspNetExtensions.cs`

Copy verbatim from the M365 Agents SDK **EmptyAgent** sample:
<https://github.com/microsoft/Agents-for-net/blob/main/src/samples/Basic/EmptyAgent/AspNetExtensions.cs>

It defines `AddAgentAspNetAuthentication(IConfiguration)` and the `TokenValidationOptions` POCO used by `appsettings.json`.

### 2.6 Build locally

```powershell
& $dotnet restore
& $dotnet build -c Release
```

---

## 3. Teams app package

### 3.1 `teamsApp/manifest.json`

```json
{
  "$schema": "https://developer.microsoft.com/json-schemas/teams/v1.17/MicrosoftTeams.schema.json",
  "manifestVersion": "1.17",
  "version": "1.0.0",
  "id": "<NEW-GUID-FOR-TEAMS-APP>",
  "packageName": "com.contoso.enterpriseassistant",
  "developer": {
    "name": "Contoso",
    "websiteUrl": "https://contoso.com",
    "privacyUrl": "https://contoso.com/privacy",
    "termsOfUseUrl": "https://contoso.com/terms"
  },
  "icons": { "color": "color.png", "outline": "outline.png" },
  "name":        { "short": "Enterprise Assistant", "full": "Enterprise Assistant" },
  "description": { "short": "AI assistant powered by Foundry.", "full": "Conversational assistant backed by a Microsoft Foundry persistent agent." },
  "accentColor": "#0078D4",
  "bots": [
    {
      "botId": "<uamiClientId>",
      "scopes": [ "personal", "team", "groupChat" ],
      "supportsFiles": false,
      "isNotificationOnly": false
    }
  ],
  "permissions":   [ "identity", "messageTeamMembers" ],
  "validDomains":  []
}
```

### 3.2 Zip and upload

```powershell
Compress-Archive -Path teamsApp\manifest.json,teamsApp\color.png,teamsApp\outline.png `
  -DestinationPath EnterpriseAssistant.zip -Force
```

Upload via **Teams Admin Center → Teams apps → Manage apps → Upload new app**, then publish org-wide.

---

## 4. Deploy to App Service

### 4.1 Publish + zip

```powershell
& $dotnet publish FoundryAgent.csproj -c Release -o .\publish
Compress-Archive -Path .\publish\* -DestinationPath app.zip -Force
```

### 4.2 Deploy

```powershell
az webapp deploy -g $rg -n $appName --src-path app.zip --type zip
```

### 4.3 Smoke-test

```powershell
(Invoke-WebRequest "https://$appName.azurewebsites.net/" -UseBasicParsing -SkipHttpErrorCheck).StatusCode  # expect 200
(Invoke-WebRequest "https://$appName.azurewebsites.net/api/messages" -Method POST -ContentType "application/json" -Body "{}" -UseBasicParsing -SkipHttpErrorCheck).StatusCode  # expect 401 (auth required)
```

If you see **500**, download logs:

```powershell
Remove-Item weblogs.zip,weblogs -Recurse -Force -ErrorAction SilentlyContinue
az webapp log download -g $rg -n $appName --log-file weblogs.zip
Expand-Archive weblogs.zip -DestinationPath weblogs -Force
Get-Content weblogs\LogFiles\eventlog.xml -Tail 80
```

---

## 5. Test

1. **Azure portal → Bot resource → Test in Web Chat** → send "hi". Wait 30–60s after deploy; first request cold-starts the F1 plan.
2. **Microsoft Teams → Apps → Enterprise Assistant** (built-in for users in your org once published) → start chat → send "hi".

---

## 6. Troubleshooting cheatsheet

| Symptom | Cause | Fix |
|---|---|---|
| Startup `PermissionDenied … agents/read` | Role missing at **project** scope | Assign `Cognitive Services User` + `Azure AI Developer` to UAMI principal at `/accounts/<acct>/projects/<proj>` |
| Startup `PermissionDenied` after assignment | Token cached | Restart webapp; wait 60s; restart again |
| `/api/messages` returns 401 to anonymous POST | Working as intended | Bot Service requests carry a signed JWT |
| Web Chat shows nothing / "Sending…" forever | `msaAppMSIResourceId` not set on bot | PATCH bot via `az rest` (see §1.5); verify with raw ARM GET (`az bot show` under-reports) |
| Web app 500 on first GET | Foundry permission or missing app setting | Check `weblogs\LogFiles\eventlog.xml`; verify `AZURE_CLIENT_ID` env var matches UAMI clientId |
| `az appservice plan create` fails on Linux F1 | VM quota = 0 | Use Windows F1 in `westus2` (no VM quota required) |
| Runtime `DOTNETCORE:8.0` rejected | Wrong format for Windows | Use `--runtime "dotnet:8"` |
| Teams app not visible to users | Not yet org-published | Teams Admin Center → Manage apps → set status to Allowed → publish |

---

## 7. Reference IDs (current deployment)

| Item | Value |
|---|---|
| Tenant | `c508696d-bdfc-487a-b57b-138782c41da2` |
| Subscription | `852f8491-61e9-4d75-b79a-9744a28c42a5` |
| Resource group | `rg-sbodhankar-aveva-demo` |
| UAMI clientId | `ddc47a1e-4aec-435b-8f19-21139946ba9c` |
| UAMI principalId | `e397a80b-27ac-466d-a989-28083bab2843` |
| Foundry account | `sbodhankar-aveva-demo-resource` |
| Foundry project | `sbodhankar-aveva-demo` |
| Persistent agent | `asst_B2fzeruWUjtlECbQTYGm2rv3` |
| App Service plan | `asp-teamsagent-westus2` (Windows F1) |
| Web App | `app-teamsagent-4112` |
| Azure Bot | `bot-teamsagent` |
| Teams app GUID | `8b3ca731-c544-4c5c-9029-81e2a3515b4a` |
