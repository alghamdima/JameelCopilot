using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using JameelCopilot.Services.Chat;

namespace JameelCopilot.Services.Tools
{
    /// <summary>
    /// Tool: outlook_summarize_period. A period's mail without reading it into
    /// the chat (agent design 5.6): counts from Outlook in code, then each batch
    /// of emails summarised in its own request, then the batches merged. Only the
    /// merged topics return. Above <see cref="PeriodSummary.AskAbove"/> emails it
    /// first answers with the count and an estimate, for the user to agree to.
    /// Stop works between batches.
    /// </summary>
    public sealed class OutlookSummarizePeriodTool : IOutlookTool
    {
        public const string ToolName = "outlook_summarize_period";

        // Newsletters, notices and the like, by their sender.
        private static readonly Regex Automated = new Regex(
            @"no-?reply|do-?not-?reply|notification|newsletter|digest|mailer-daemon|postmaster|\bnews@|\balerts?@",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private readonly Func<ConversationContext, string, CancellationToken, Task<TurnResult>> _ask;
        private readonly int _askAbove;

        /// <param name="ask">One structured request to the model; null where no model is available.</param>
        public OutlookSummarizePeriodTool(Func<ConversationContext, string, CancellationToken, Task<TurnResult>> ask, int askAbove = PeriodSummary.AskAbove)
        {
            _ask = ask;
            _askAbove = askAbove;
        }

        public string Name => ToolName;

        public async Task<string> ExecuteAsync(string argsJson, IOutlookSurface surface, CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();
            if (_ask == null) return Error("unavailable", "A period's summary is not available here.");
            JObject args;
            try
            {
                args = ToolArgs.Parse(argsJson ?? "{}");
            }
            catch (JsonException)
            {
                return Error("invalid_arguments", "The arguments are not a JSON object.");
            }
            if (!TryDate(args["date_from"], out var from) || !TryDate(args["date_to"], out var to) || to <= from)
            {
                return Error("invalid_arguments", "date_from and date_to are required ISO-8601 dates, date_from first.");
            }
            var language = (string)args["language"] == "Arabic" ? "Arabic" : "English";
            var folderId = args["folder_id"]?.Type == JTokenType.String ? (string)args["folder_id"] : null;
            var scope = args["scope"]?.Type == JTokenType.String ? (string)args["scope"] : "auto";

            var filter = new SearchMessagesArgs { DateFrom = from, DateTo = to, FolderId = folderId, Scope = scope };
            var total = surface.CountMessages(filter, ct);
            var period = new JObject(new JProperty("from", (string)args["date_from"]), new JProperty("to", (string)args["date_to"]));
            if (total == 0)
            {
                return new JObject(new JProperty("period", period), new JProperty("messages_in_period", 0)).ToString(Formatting.None);
            }
            if (total > _askAbove && !(args["confirmed"]?.Type == JTokenType.Boolean && (bool)args["confirmed"]))
            {
                return new JObject(
                    new JProperty("status", "needs_confirmation"),
                    new JProperty("period", period),
                    new JProperty("messages_in_period", total),
                    new JProperty("estimated_tokens", Math.Min(total, PeriodSummary.MaxEmails) * PeriodSummary.TokensPerEmail),
                    new JProperty("message", "Tell the user how many emails this is and the estimated tokens, and ask before going on. "
                        + "Call again with confirmed:true only if they agree, or narrow the period.")).ToString(Formatting.None);
            }

            filter.MaxResults = Math.Min(total, PeriodSummary.MaxEmails);
            var found = surface.SearchMessages(filter, ct)?.Messages ?? new MessageSummary[0];
            var includeAutomated = args["include_automated"]?.Type == JTokenType.Boolean && (bool)args["include_automated"];
            var mail = found.Where(m => includeAutomated || !Automated.IsMatch(m.From ?? "")).ToList();
            var unread = surface.CountMessages(new SearchMessagesArgs { DateFrom = from, DateTo = to, FolderId = folderId, Scope = scope, ReadStatus = "unread" }, ct);
            var senders = surface.AggregateMessages(new AggregateMessagesArgs { DateFrom = from, DateTo = to, FolderId = folderId, Scope = scope, GroupBy = "sender", TopN = 10 }, ct)
                ?? new AggregationBucket[0];

            var parts = new List<JObject>();
            var failed = 0;
            for (var at = 0; at < mail.Count; at += PeriodSummary.BatchSize)
            {
                ct.ThrowIfCancellationRequested();
                var ids = mail.Skip(at).Take(PeriodSummary.BatchSize).Select(m => m.Id).ToArray();
                var details = surface.ReadMessages(ids, true, PeriodSummary.BatchSize, ct) ?? new MessageDetail[0];
                var answer = await AskAsync(PeriodSummary.BatchInstructions(language), PeriodSummary.EmailsContext(details), "Summarise these emails.", ct).ConfigureAwait(false);
                if (answer == null) failed++;
                else parts.Add(PeriodSummary.Keep(answer, new HashSet<string>(details.Select(d => d.Id)), PeriodSummary.MaxBatchTopics));
            }
            if (parts.Count == 0 && mail.Count > 0) return Error("summary_failed", "No part of the period could be summarised.");

            var known = new HashSet<string>(mail.Select(m => m.Id));
            var merged = parts.Count == 1 ? parts[0] : parts.Count == 0 ? PeriodSummary.Keep(null, known, 0) : await MergeAsync(parts, known, language, ct).ConfigureAwait(false);

            return new JObject(
                new JProperty("period", period),
                new JProperty("messages_in_period", total),
                new JProperty("summarized", mail.Count),
                new JProperty("automated_skipped", found.Count - mail.Count),
                new JProperty("not_read", Math.Max(0, total - found.Count)),
                new JProperty("parts_failed", failed),
                new JProperty("unread", unread),
                new JProperty("top_senders", new JArray(senders.Select(b => new JObject(new JProperty("sender", b.Label), new JProperty("count", b.Count))))),
                new JProperty("topics", merged["topics"]),
                new JProperty("needs_reply", merged["needs_reply"]),
                new JProperty("note", "Write the report from these counts and topics. An id opens its email with outlook_read_message."))
                .ToString(Formatting.None);
        }

        // The merge request; if it fails, the parts' topics side by side, most important of each first.
        private async Task<JObject> MergeAsync(List<JObject> parts, ISet<string> known, string language, CancellationToken ct)
        {
            var answer = await AskAsync(PeriodSummary.MergeInstructions(language), PeriodSummary.TopicsContext(parts), "Merge these topics.", ct).ConfigureAwait(false);
            if (answer != null) return PeriodSummary.Keep(answer, known, PeriodSummary.MaxTopics);
            var side = new JObject(
                new JProperty("topics", new JArray(parts.SelectMany(p => (JArray)p["topics"]))),
                new JProperty("needs_reply", new JArray(parts.SelectMany(p => (JArray)p["needs_reply"]))));
            return PeriodSummary.Keep(side, known, PeriodSummary.MaxTopics);
        }

        private async Task<JObject> AskAsync(string instructions, string context, string request, CancellationToken ct)
        {
            var result = await _ask(StructuredAnswers.NewContext(instructions, context, null), request, ct).ConfigureAwait(false);
            if (result.StopReason == StopReason.Cancelled) throw new OperationCanceledException(ct);
            return result.StopReason == StopReason.Completed ? StructuredAnswers.ParseObject(result.FinalAssistantText) : null;
        }

        private static bool TryDate(JToken token, out DateTimeOffset value)
        {
            value = default(DateTimeOffset);
            return token != null && token.Type == JTokenType.String
                && DateTimeOffset.TryParse((string)token, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out value);
        }

        private static string Error(string code, string message) =>
            new JObject(new JProperty("error", new JObject(new JProperty("code", code), new JProperty("message", message)))).ToString(Formatting.None);
    }
}
