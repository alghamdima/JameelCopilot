using System.Collections.Generic;
using Newtonsoft.Json.Linq;

namespace JameelCopilot.Services.Chat
{
    /// <summary>
    /// Outcome of a single <c>RunTurnAsync</c> invocation. The history items
    /// appended to <see cref="ConversationContext.History"/> during this turn
    /// are duplicated here for callers that want to re-render or log them
    /// without re-walking the entire history.
    /// </summary>
    public sealed class TurnResult
    {
        public StopReason StopReason { get; set; }
        public string FinalAssistantText { get; set; } = "";
        public int RoundsUsed { get; set; }
        public IReadOnlyList<JObject> AppendedItems { get; set; } = new List<JObject>();
        public string ErrorMessage { get; set; }

        /// <summary>Characters sent over the turn's requests (history and tool schemas, every round): its size.</summary>
        public int RequestChars { get; set; }

        /// <summary>Tokens the service counted, summed over the turn; null when it reported none.</summary>
        public int? PromptTokens { get; set; }

        public int? CompletionTokens { get; set; }
    }
}
