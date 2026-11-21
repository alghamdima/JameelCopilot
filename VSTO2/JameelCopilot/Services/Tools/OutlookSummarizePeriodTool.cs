using System;
using System.Collections.Generic;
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
    /// the chat (agent design 5.6): one search gives the set (its count, unread
    /// and senders describe the same mail the topics do), then each batch of
    /// emails is summarised in its own request, then the batches are merged, in
    /// levels when there are many. Only the merged topics return. Above
    /// <see cref="PeriodSummary.AskAbove"/> emails it first answers with the count
    /// and an estimate, and goes on only when called again for the same period.
    /// Stop works between batches.
    /// </summary>
    public sealed class OutlookSummarizePeriodTool : IOutlookTool
    {
        public const string ToolName = "outlook_summarize_period";

        // Newsletters, notices and the like, by the sender's name (what Outlook gives) or address.
        private static readonly Regex Automated = new Regex(
            @"no.?reply|do.?not.?reply|\bnotifications?\b|\bnewsletters?\b|\bdigest\b|\bnews\b|\balerts?\b|\bmailer\b|mailer-daemon|postmaster|\bautomated\b|نشرة|إشعار|تنبيه",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private readonly Func<ConversationContext, string, CancellationToken, Task<TurnResult>> _ask;
        private readonly int _askAbove;
        private readonly HashSet<string> _estimated = new HashSet<string>(StringComparer.Ordinal);   // periods the user was told the cost of

        /// <param name="ask">One structured request to the model; null where no model is available.</param>
        public OutlookSummarizePeriodTool(Func<ConversationContext, string, CancellationToken, Task<TurnResult>> ask, int askAbove = PeriodSummary.AskAbove)
        {
            _ask = ask;
            _askAbove = askAbove;
        }

        public string Name => ToolName;

        /// <summary>
        /// What the model tells the user before a large summary, with both numbers written in: told only "the count and
        /// the estimated tokens", the model gave the count alone (acceptance run, 2026-11-21). At the search's limit the
        /// count is a floor.
        /// </summary>
        internal static string ConfirmMessage(int emails, bool atLeast, int tokens)
        {
            var culture = System.Globalization.CultureInfo.InvariantCulture;
            return "Tell the user both numbers: " + (atLeast ? "at least " : "") + emails.ToString("N0", culture) + " emails in this period, "
                + "and about " + tokens.ToString("N0", culture) + " tokens to summarise them. Ask before going on; "
                + "call again with confirmed:true only if they agree, or narrow the period.";
        }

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
            // As a search reads them: in UTC, so "+03:00" is not read three hours late.
            var from = SearchMessagesArgsParser.ParseDate(args["date_from"], isUpperBound: false);
            var to = SearchMessagesArgsParser.ParseDate(args["date_to"], isUpperBound: true);
            if (from == null || to == null || to <= from)
            {
                return Error("invalid_arguments", "date_from and date_to are required ISO-8601 dates, date_from first.");
            }
            var language = (string)args["language"] == "Arabic" ? "Arabic" : "English";
            var folderId = args["folder_id"]?.Type == JTokenType.String ? (string)args["folder_id"] : null;
            var scope = args["scope"]?.Type == JTokenType.String ? (string)args["scope"] : "auto";
            var period = new JObject(new JProperty("from", from.Value.ToString("o")), new JProperty("to", to.Value.ToString("o")));

            // One search: the count, the unread and the senders below describe the mail the topics come from.
            var search = surface.SearchMessages(new SearchMessagesArgs { DateFrom = from, DateTo = to, FolderId = folderId, Scope = scope, MaxResults = PeriodSummary.MaxEmails }, ct)
                ?? new SearchResult();
            var found = search.Messages ?? new MessageSummary[0];
            var total = Math.Max(search.TotalMatches, found.Count);
            if (total == 0)
            {
                return new JObject(new JProperty("period", period), new JProperty("messages_in_period", 0)).ToString(Formatting.None);
            }
            var key = period.ToString(Formatting.None) + "|" + folderId + "|" + scope;
            var confirmed = args["confirmed"]?.Type == JTokenType.Boolean && (bool)args["confirmed"] && _estimated.Contains(key);
            if (total > _askAbove && !confirmed)
            {
                _estimated.Add(key);
                var tokens = Math.Min(total, PeriodSummary.MaxEmails) * PeriodSummary.TokensPerEmail;
                return new JObject(
                    new JProperty("status", "needs_confirmation"),
                    new JProperty("period", period),
                    new JProperty("messages_in_period", total),
                    new JProperty("estimated_tokens", tokens),
                    new JProperty("message", ConfirmMessage(total, search.Truncated || total >= PeriodSummary.MaxEmails, tokens))).ToString(Formatting.None);
            }

            var includeAutomated = args["include_automated"]?.Type == JTokenType.Boolean && (bool)args["include_automated"];
            var mail = found.Where(m => includeAutomated || !Automated.IsMatch(m.From ?? "")).ToList();
            var unread = surface.SearchMessages(new SearchMessagesArgs { DateFrom = from, DateTo = to, FolderId = folderId, Scope = scope, ReadStatus = "unread", MaxResults = 1 }, ct)?.TotalMatches ?? 0;
            var senders = found.GroupBy(m => m.From ?? "").OrderByDescending(g => g.Count()).Take(10)
                .Select(g => new JObject(new JProperty("sender", g.Key), new JProperty("count", g.Count())));

            var cost = new Cost();
            var parts = new List<JObject>();
            var failed = 0;
            for (var at = 0; at < mail.Count; at += PeriodSummary.BatchSize)
            {
                ct.ThrowIfCancellationRequested();
                var ids = mail.Skip(at).Take(PeriodSummary.BatchSize).Select(m => m.Id).ToArray();
                var details = surface.ReadMessages(ids, true, PeriodSummary.BatchSize, ct) ?? new MessageDetail[0];
                var answer = await AskAsync(PeriodSummary.BatchInstructions(language), PeriodSummary.EmailsContext(details), "Summarise these emails.", cost, ct).ConfigureAwait(false);
                if (answer != null)
                {
                    parts.Add(PeriodSummary.Keep(answer, new HashSet<string>(details.Select(d => d.Id)), PeriodSummary.MaxBatchTopics));
                    continue;
                }
                failed++;
                // The first batch failing (a refused key, the service down) ends it: the rest would fail the same way.
                if (parts.Count == 0) return Error("summary_failed", "The period could not be summarised. Try again.");
            }

            var known = new HashSet<string>(mail.Select(m => m.Id));
            var merged = parts.Count == 0 ? PeriodSummary.Keep(null, known, 0)
                : parts.Count == 1 ? parts[0]
                : await MergeAsync(parts, known, language, cost, ct).ConfigureAwait(false);

            return new JObject(
                new JProperty("period", period),
                new JProperty("messages_in_period", total),
                new JProperty("summarized", mail.Count),
                new JProperty("automated_skipped", found.Count - mail.Count),
                new JProperty("not_read", Math.Max(0, total - found.Count)),
                new JProperty("parts_failed", failed),
                new JProperty("merged", merged["merged"]?.Value<bool>() ?? true),
                new JProperty("unread", unread),
                new JProperty("top_senders", new JArray(senders)),
                new JProperty("topics", merged["topics"]),
                new JProperty("needs_reply", merged["needs_reply"]),
                new JProperty("cost", new JObject(new JProperty("requests", cost.Requests), new JProperty("characters", cost.Characters))),
                new JProperty("note", "Write the report from these counts and topics; say if parts failed or were not merged. An id opens its email with outlook_read_message."))
                .ToString(Formatting.None);
        }

        // Merged in groups of at most MergeGroup parts, level by level, so no request carries every part.
        // A failed merge keeps the parts' topics interleaved, the most important of each first, and says so.
        private async Task<JObject> MergeAsync(List<JObject> parts, ISet<string> known, string language, Cost cost, CancellationToken ct)
        {
            while (parts.Count > 1)
            {
                var next = new List<JObject>();
                for (var at = 0; at < parts.Count; at += PeriodSummary.MergeGroup)
                {
                    ct.ThrowIfCancellationRequested();
                    var group = parts.Skip(at).Take(PeriodSummary.MergeGroup).ToList();
                    if (group.Count == 1) { next.Add(group[0]); continue; }
                    var answer = await AskAsync(PeriodSummary.MergeInstructions(language), PeriodSummary.TopicsContext(group), "Merge these topics.", cost, ct).ConfigureAwait(false);
                    var part = answer != null ? PeriodSummary.Keep(answer, known, PeriodSummary.MaxTopics) : PeriodSummary.Interleave(group, known);
                    if (answer == null || group.Any(g => g["merged"]?.Value<bool>() == false)) part["merged"] = false;
                    next.Add(part);
                }
                parts = next;
            }
            return parts[0];
        }

        // A structured answer, or null when it failed, was stopped short or holds no topic list.
        private async Task<JObject> AskAsync(string instructions, string context, string request, Cost cost, CancellationToken ct)
        {
            var result = await _ask(StructuredAnswers.NewContext(instructions, context, null), request, ct).ConfigureAwait(false);
            cost.Requests++;
            cost.Characters += result.RequestChars;
            if (result.StopReason == StopReason.Cancelled) throw new OperationCanceledException(ct);
            var text = result.FinalAssistantText ?? "";
            if (result.StopReason != StopReason.Completed || text.EndsWith(ApiErrors.CutAtLimit, StringComparison.Ordinal)) return null;
            var answer = StructuredAnswers.ParseObject(text);
            return answer?["topics"] is JArray ? answer : null;
        }

        private static string Error(string code, string message) =>
            new JObject(new JProperty("error", new JObject(new JProperty("code", code), new JProperty("message", message)))).ToString(Formatting.None);

        // What the batch and merge requests cost; the chat turn's own size does not include them.
        private sealed class Cost
        {
            public int Requests;
            public int Characters;
        }
    }
}
