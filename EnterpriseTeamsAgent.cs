using System.Collections.Concurrent;
using Microsoft.Agents.AI;
using Microsoft.Agents.Builder;
using Microsoft.Agents.Builder.App;
using Microsoft.Agents.Builder.State;
using Microsoft.Agents.Core.Models;

namespace FoundryAgent;

public class EnterpriseTeamsAgent : AgentApplication
{
    private readonly AIAgent _agent;
    private readonly ILogger<EnterpriseTeamsAgent> _logger;

    // Per-conversation AgentThread keeps the Foundry assistant thread alive across turns.
    private static readonly ConcurrentDictionary<string, AgentThread> _threads = new();

    public EnterpriseTeamsAgent(AgentApplicationOptions options, AIAgent agent, ILogger<EnterpriseTeamsAgent> logger)
        : base(options)
    {
        _agent = agent;
        _logger = logger;

        OnConversationUpdate(ConversationUpdateEvents.MembersAdded, WelcomeAsync);
        OnActivity(ActivityTypes.Message, OnMessageAsync, rank: RouteRank.Last);
    }

    private static async Task WelcomeAsync(ITurnContext turnContext, ITurnState turnState, CancellationToken cancellationToken)
    {
        foreach (var member in turnContext.Activity.MembersAdded ?? [])
        {
            if (member.Id != turnContext.Activity.Recipient?.Id)
            {
                await turnContext.SendActivityAsync(
                    "Hi! I'm your enterprise assistant. Ask me anything.",
                    cancellationToken: cancellationToken);
            }
        }
    }

    private async Task OnMessageAsync(ITurnContext turnContext, ITurnState turnState, CancellationToken cancellationToken)
    {
        var text = turnContext.Activity.Text?.Trim();
        if (string.IsNullOrEmpty(text))
        {
            return;
        }

        var conversationId = turnContext.Activity.Conversation?.Id ?? "default";
        var thread = _threads.GetOrAdd(conversationId, _ => _agent.GetNewThread());

        try
        {
            var response = await _agent.RunAsync(text, thread, cancellationToken: cancellationToken);
            var reply = response?.ToString();
            if (string.IsNullOrWhiteSpace(reply))
            {
                reply = "(no response)";
            }
            await turnContext.SendActivityAsync(reply, cancellationToken: cancellationToken);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Agent invocation failed for conversation {ConversationId}", conversationId);
            await turnContext.SendActivityAsync(
                "Sorry, something went wrong calling the assistant.",
                cancellationToken: cancellationToken);
        }
    }
}
