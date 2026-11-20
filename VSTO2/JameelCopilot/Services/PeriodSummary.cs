using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using Newtonsoft.Json.Linq;
using JameelCopilot.Services.Tools;

namespace JameelCopilot.Services
{
    /// <summary>
    /// A period's mail summarised in stages (agent design 5.6): each batch of
    /// emails in its own structured request, then the batches' topics merged in
    /// one more. Only the merged topics reach the chat. The host keeps only ids
    /// it gave out.
    /// </summary>
    internal static class PeriodSummary
    {
        public const int BatchSize = 30;
        public const int AskAbove = 200;      // more emails than this: the user is told the cost and asked first
        public const int MaxEmails = 1000;    // the most one summary reads
        public const int ExcerptChars = 1200;
        public const int MaxBatchTopics = 8;
        public const int MaxTopics = 12;
        public const int MaxIdsPerTopic = 10;
        public const int MaxReplies = 20;
        public const int MergeGroup = 8;       // parts per merge request; more are merged in levels

        // Tokens one email costs in a batch, roughly (its header and excerpt), for the estimate the user sees.
        public const int TokensPerEmail = 400;

        private const string Format =
            "Format: {\"topics\":[{\"topic\":\"<a short title>\",\"summary\":\"<one or two sentences: what happened, decisions, figures and dates>\",\"ids\":[\"<the ids of its emails>\"]}],"
            + "\"needs_reply\":[{\"id\":\"<id>\",\"why\":\"<what the user is asked to do>\"}]}";

        public static string BatchInstructions(string language) =>
            "Summarise the emails under Context, one part of a longer period, as topics. Reply language: " + language + ".\n"
            + "Group emails on the same matter into one topic. At most " + MaxBatchTopics + " topics, the most important first; "
            + "leave out newsletters and notices unless they ask something of the user. "
            + "needs_reply lists the emails that ask the user for an answer or an action. Use only ids given under Context.\n"
            + Format;

        public static string MergeInstructions(string language) =>
            "Merge the topic lists under Context, each from one part of the same period, into one list. Reply language: " + language + ".\n"
            + "Join topics on the same matter and keep all their ids. At most " + MaxTopics + " topics, the most important first. "
            + "Keep every needs_reply entry. Use only ids given under Context.\n"
            + Format;

        /// <summary>Each email: its header on one line, then an excerpt of its cleaned text behind "> ".</summary>
        public static string EmailsContext(IEnumerable<MessageDetail> mail)
        {
            var sb = new StringBuilder();
            foreach (var m in mail)
            {
                sb.Append("id: ").Append(m.Id)
                  .Append(" | From: ").Append(StructuredAnswers.OneLine(m.From))
                  .Append(" | Received: ").Append(m.ReceivedAt.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture))
                  .Append(" | Subject: ").Append(StructuredAnswers.OneLine(m.Subject)).Append('\n')
                  .Append(StructuredAnswers.Quote(MailText.ForModel(m.BodyPlaintext, m.Subject, keepThread: false, out _), ExcerptChars))
                  .Append("\n\n");
            }
            return sb.ToString();
        }

        /// <summary>The batches' topics as the merge request reads them.</summary>
        public static string TopicsContext(IEnumerable<JObject> batches) =>
            string.Join("\n\n", batches.Select((b, i) => "Part " + (i + 1) + ":\n" + b.ToString(Newtonsoft.Json.Formatting.None)));

        /// <summary>The answer's topics and needs_reply, with only the ids the host gave (<paramref name="known"/>).</summary>
        public static JObject Keep(JObject answer, ISet<string> known, int maxTopics)
        {
            var topics = new JArray((answer?["topics"] as JArray ?? new JArray()).OfType<JObject>()
                .Select(t => new JObject(
                    new JProperty("topic", StructuredAnswers.Field(t, "topic", 120)),
                    new JProperty("summary", StructuredAnswers.Field(t, "summary", 600)),
                    new JProperty("ids", new JArray(Ids(t["ids"], known).Take(MaxIdsPerTopic)))))
                .Where(t => ((string)t["topic"]).Length > 0)
                .Take(maxTopics));
            var replies = new JArray((answer?["needs_reply"] as JArray ?? new JArray()).OfType<JObject>()
                .Where(r => r["id"]?.Type == JTokenType.String && known.Contains((string)r["id"]))
                .GroupBy(r => (string)r["id"]).Select(g => g.First())
                .Take(MaxReplies)
                .Select(r => new JObject(new JProperty("id", (string)r["id"]), new JProperty("why", StructuredAnswers.Field(r, "why", 200)))));
            return new JObject(new JProperty("topics", topics), new JProperty("needs_reply", replies));
        }

        /// <summary>When a merge fails: the parts' topics taken in turn (each part's first, then each part's second), so no part is left out.</summary>
        public static JObject Interleave(IReadOnlyList<JObject> parts, ISet<string> known)
        {
            var lists = parts.Select(p => (p["topics"] as JArray ?? new JArray()).ToList()).ToList();
            var turns = Enumerable.Range(0, lists.Count == 0 ? 0 : lists.Max(l => l.Count))
                .SelectMany(i => lists.Where(l => i < l.Count).Select(l => l[i]));
            var side = new JObject(
                new JProperty("topics", new JArray(turns)),
                new JProperty("needs_reply", new JArray(parts.SelectMany(p => p["needs_reply"] as JArray ?? new JArray()))));
            return Keep(side, known, MaxTopics);
        }

        private static IEnumerable<string> Ids(JToken ids, ISet<string> known) =>
            (ids as JArray ?? new JArray()).Where(i => i.Type == JTokenType.String).Select(i => (string)i).Where(known.Contains).Distinct();
    }
}
