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
{
    builder.Configuration.AddUserSecrets<Program>(optional: true);
}

var endpoint = builder.Configuration["AZURE_AI_FOUNDRY_ENDPOINT"]
    ?? throw new InvalidOperationException("AZURE_AI_FOUNDRY_ENDPOINT is required.");
var deployment = builder.Configuration["AZURE_AI_FOUNDRY_MODEL_DEPLOYMENT"]
    ?? throw new InvalidOperationException("AZURE_AI_FOUNDRY_MODEL_DEPLOYMENT is required.");
var existingAgentId = builder.Configuration["AZURE_AI_FOUNDRY_AGENT_ID"];
var appInsightsConn = builder.Configuration["APPLICATIONINSIGHTS_CONNECTION_STRING"];

// ---- OpenTelemetry ----
var otel = builder.Services.AddOpenTelemetry()
    .ConfigureResource(r => r.AddService("FoundryAgent.Teams"))
    .WithTracing(t =>
    {
        t.AddSource("FoundryAgent.App")
         .AddSource("Microsoft.Agents.AI*")
         .AddSource("Experimental.Microsoft.Extensions.AI")
         .AddSource("Azure.AI.Agents.*")
         .AddAspNetCoreInstrumentation()
         .AddHttpClientInstrumentation();

        if (!string.IsNullOrWhiteSpace(appInsightsConn))
        {
            t.AddAzureMonitorTraceExporter(o => o.ConnectionString = appInsightsConn);
        }
        else
        {
            t.AddConsoleExporter();
        }
    });

// ---- Azure AI Foundry agent (singleton, reused for every Teams turn) ----
var credential = new DefaultAzureCredential();
var persistentClient = new PersistentAgentsClient(endpoint, credential);

string agentId = existingAgentId ?? string.Empty;
if (string.IsNullOrWhiteSpace(agentId))
{
    var created = await persistentClient.Administration.CreateAgentAsync(
        model: deployment,
        name: "EnterpriseAssistant",
        instructions: "You are a helpful enterprise assistant. Answer clearly and concisely.");
    agentId = created.Value.Id;
    Console.WriteLine($"[FoundryAgent] Created new Foundry assistant: {agentId}");
    Console.WriteLine("[FoundryAgent] Set AZURE_AI_FOUNDRY_AGENT_ID to reuse it on next startup.");
}
else
{
    Console.WriteLine($"[FoundryAgent] Reusing Foundry assistant: {agentId}");
}

AIAgent aiAgent = await persistentClient.GetAIAgentAsync(agentId);
builder.Services.AddSingleton(aiAgent);

// ---- M365 Agents SDK hosting ----
builder.Services.AddHttpClient();
builder.Services.AddSingleton<IStorage, MemoryStorage>();

builder.AddAgentApplicationOptions();
builder.AddAgent<EnterpriseTeamsAgent>();

// Azure Bot Service / Entra JWT validation (configured in appsettings "TokenValidation").
builder.Services.AddAgentAspNetAuthentication(builder.Configuration);

var app = builder.Build();

app.UseAuthentication();
app.UseAuthorization();

app.MapAgentRootEndpoint();
app.MapAgentApplicationEndpoints(requireAuth: !app.Environment.IsDevelopment());

app.Run();
