# Foundry Agent (Basic) — .NET 8 + Microsoft Agent Framework

A minimal console app that:

1. Takes a user question from stdin.
2. Sends it to a model deployed in **Azure AI Foundry** through the **Microsoft Agent Framework**.
3. Prints the model's response.
4. Emits **OpenTelemetry** traces around the agent run, model invocation and response generation.
5. Ships those traces to **Azure Application Insights**, where they can also be viewed via **Azure AI Foundry → Observability** when the AI project is linked to the same Application Insights resource.

## Architecture

```
User
 → .NET Agent App (this console)
 → Microsoft Agent Framework (AIAgent / ChatClientAgent)
 → Azure AI Foundry model endpoint (Azure OpenAI deployment)
 → OpenTelemetry (ActivitySource + Microsoft.Agents.AI / Azure SDK sources)
 → Application Insights / Azure AI Foundry Observability
```

## Prerequisites

- .NET 8 SDK
- An Azure subscription
- Azure CLI (`az login`) — used by `DefaultAzureCredential` for local dev

## 1. Create a Foundry project and deploy a model

1. Go to <https://ai.azure.com> and create (or open) an **AI Foundry project**.
2. In the project, open **Models + endpoints → Deploy model**.
3. Pick a chat model (e.g. `gpt-4o-mini`) and deploy it. Note the **deployment name** (e.g. `gpt-4o-mini`).
4. Open the project's **Overview** page and copy the **Azure OpenAI endpoint**, which looks like:
   ```
   https://<your-foundry-resource>.openai.azure.com/
   ```
   (If you only see a Foundry endpoint such as `https://<project>.services.ai.azure.com/api/projects/<project>`, open the linked Azure OpenAI resource and copy its endpoint.)

## 2. Grant yourself access

On the underlying Azure OpenAI / AI Services resource:

- Assign yourself **Cognitive Services OpenAI User** (or `Cognitive Services User`) so `DefaultAzureCredential` can call inference.

Then `az login` in your terminal.

## 3. Set up Application Insights

1. Create an **Application Insights** resource in the Azure portal (workspace-based).
2. Copy its **Connection string**.
3. In your Foundry project, open **Observability** (or **Tracing**) and link the same Application Insights resource. Traces emitted by this app will then show up under Foundry's observability view as well as in Application Insights directly.

## 4. Configure the app

Set these via environment variables (recommended) or `appsettings.json`:

| Setting                                  | Description                                         |
| ---------------------------------------- | --------------------------------------------------- |
| `AZURE_AI_FOUNDRY_ENDPOINT`              | Azure OpenAI / Foundry endpoint URL                 |
| `AZURE_AI_FOUNDRY_MODEL_DEPLOYMENT`      | Deployment name (e.g. `gpt-4o-mini`)                |
| `APPLICATIONINSIGHTS_CONNECTION_STRING`  | App Insights connection string                      |
| `AZURE_TENANT_ID` / `AZURE_CLIENT_ID` / `AZURE_CLIENT_SECRET` | Optional, used by `DefaultAzureCredential` for service-principal auth |
| `AZURE_AI_FOUNDRY_API_KEY`               | **Local demo only** — bypasses Entra auth           |

PowerShell example:

```powershell
$env:AZURE_AI_FOUNDRY_ENDPOINT          = "https://<your-resource>.openai.azure.com/"
$env:AZURE_AI_FOUNDRY_MODEL_DEPLOYMENT  = "gpt-4o-mini"
$env:APPLICATIONINSIGHTS_CONNECTION_STRING = "InstrumentationKey=...;IngestionEndpoint=..."
```

## 5. Run locally

```powershell
dotnet restore
dotnet run
```

Then chat:

```
You> Explain private endpoints in simple terms.
Agent> A private endpoint is a network interface inside your virtual network that ...
You> exit
```

## 6. View telemetry

- **Application Insights → Transaction search / End-to-end transaction** — look for spans:
  - `agent.run`
  - `model.invoke`
  - `response.generate`
  - plus framework spans under `Microsoft.Agents.AI*` and `Azure.*`
- **Azure AI Foundry → Observability** — the same traces, with GenAI-aware views (when the project is linked to the same App Insights resource).

## Project layout

```
FoundryAgent.csproj   - .NET 8 console project
Program.cs            - Agent + OTel wiring + chat loop
appsettings.json      - Config keys (empty defaults)
```

## Publish to Microsoft Teams

This project now also hosts the agent as an ASP.NET Core bot endpoint
(`POST /api/messages`) using the **Microsoft 365 Agents SDK** and is wired
for **User-Assigned Managed Identity (UAMI)** authentication against Azure
Bot Service. The included [`teamsApp/manifest.json`](teamsApp/manifest.json)
sideloads it into Microsoft Teams.

### A. Create the UAMI and Azure Bot

1. **Create a User-Assigned Managed Identity** in your resource group
   (`rg-sbodhankar-aveva-demo`). Note its **Client ID** and **Tenant ID**.
2. **Create an Azure Bot** resource:
   - **Type of App:** *User-Assigned Managed Identity*
   - **App ID:** the UAMI's **Client ID**
   - **App Tenant ID:** your tenant ID
   - **Messaging endpoint:** `https://<your-public-host>/api/messages`
3. On the Azure Bot, open **Channels** and **add the Microsoft Teams channel**.
4. On the Azure Bot's **Configuration** blade, copy the **Microsoft App ID**
   (this is the same UAMI Client ID) — it is the value for both
   `<BOT_APP_ID>` (Teams manifest / token audience) and `<UAMI_CLIENT_ID>`
   (used by MSAL to acquire tokens for Bot Framework).

### B. Grant the UAMI access to Azure AI Foundry

The running host uses `DefaultAzureCredential` (which will pick up the UAMI
when deployed to Azure App Service / Container Apps with the identity assigned).
Assign the UAMI:

- **Azure AI User** on the Foundry project
  (`sbodhankar-aveva-demo`), so it can call the persistent agent
  `asst_B2fzeruWUjtlECbQTYGm2rv3`.

### C. Fill in placeholders

In [`appsettings.json`](appsettings.json):

| Placeholder        | Value                                   |
| ------------------ | --------------------------------------- |
| `<BOT_APP_ID>`     | UAMI Client ID (also the Bot App ID)    |
| `<UAMI_CLIENT_ID>` | UAMI Client ID                          |

In [`teamsApp/manifest.json`](teamsApp/manifest.json):

| Placeholder           | Value                                                              |
| --------------------- | ------------------------------------------------------------------ |
| `<TEAMS_APP_ID_GUID>` | A new GUID for the Teams app (e.g. `[guid]::NewGuid()` in PowerShell) |
| `<BOT_APP_ID>`        | Same UAMI Client ID as above                                       |

### D. Host the bot endpoint

Deploy to any HTTPS endpoint reachable by Azure Bot Service (App Service,
Container Apps, AKS, etc.) with the UAMI **assigned to the compute resource**.

For local development you can tunnel with `devtunnel` or `ngrok`:

```powershell
dotnet run
# in another shell:
devtunnel host -p 5000 --allow-anonymous
```

Then set the Azure Bot **messaging endpoint** to
`https://<tunnel-host>/api/messages`. Locally, `DefaultAzureCredential` will
fall back to `az login` (so make sure the signed-in user has the
**Azure AI User** role on the Foundry project).

### E. Build the Teams app package and sideload

1. The `teamsApp/` folder already contains placeholder
   [`color.png`](teamsApp/color.png) (192×192) and
   [`outline.png`](teamsApp/outline.png) (32×32) icons — replace with your
   own branding before shipping.
2. Zip the **contents** of `teamsApp/` (not the folder itself) into
   `EnterpriseAssistant.zip`:
   ```powershell
   Compress-Archive -Path teamsApp\* -DestinationPath EnterpriseAssistant.zip -Force
   ```
3. In Teams: **Apps → Manage your apps → Upload an app → Upload a custom app**
   and select `EnterpriseAssistant.zip`. (Custom app upload must be enabled
   in your Teams admin policy.)
4. Open the app in a personal chat and say hi — messages flow:
   `Teams → Azure Bot → POST /api/messages → AgentApplication → AIAgent → Foundry`.

### F. Project layout (Teams mode)

```
FoundryAgent.csproj        - ASP.NET Core Web SDK project
Program.cs                 - Host + OTel + Foundry AIAgent + bot endpoints
EnterpriseTeamsAgent.cs    - AgentApplication that bridges Teams ↔ AIAgent
AspNetExtensions.cs        - Sample-distributed JWT validation helper
appsettings.json           - Foundry + TokenValidation + Connections (UAMI)
teamsApp/manifest.json     - Teams app manifest
teamsApp/color.png         - 192x192 app icon
teamsApp/outline.png       - 32x32 outline icon
```

## Next steps (not yet implemented)

- Add tools/function calling to the agent (weather, search, internal APIs).
- Persist `AgentThread` state in durable storage (Cosmos DB / Blob) instead of in-memory.
- Add retrieval-augmented generation (Foundry Search index or Azure AI Search).
- Add evaluators (groundedness, relevance) via Foundry Evaluations.
- Move secrets into Azure Key Vault.
- Add APIM in front of the Foundry endpoint for throttling, logging, and policy.
- Add Foundry Content Safety / governance policies on the deployment.
