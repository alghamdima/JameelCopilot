using System;
using System.Collections.Generic;
using System.Linq;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using JameelCopilot.Diagnostics;
using JameelCopilot.Services.Tools;

namespace JameelCopilot.Services.Chat
{
    /// <summary>
    /// What a turn keeps of the earlier turns' tool results: a record, not the
    /// emails. Every field stays (ids, subjects, senders, recipients, dates,
    /// counts) except the long texts, and a list of results keeps its first
    /// items. "Open the second one" or "who was copied" still resolve; for
    /// what was left out, the model calls the tool again. The current turn
    /// keeps its results whole, unless it grows past <see cref="TurnBudgetChars"/>:
    /// then its older rounds become records too, so the request still fits.
    /// The history the pane stores is what the requests held.
    /// </summary>
    internal static class HistoryCompactor
    {
        // Its own name: a tool's result may carry a "note" of its own (outlook_resolve_people does).
        internal const string Marker = "jc_record";
        internal const string Note = "Shortened result of an earlier turn: long texts, and the items of a list past the first 10, are left out. Call the tool again for what is missing.";
        internal const string FitNote = "Shortened to keep this request within its limit: long texts, and the items of a list past the first 10, are left out. Answer from what is left.";

        /// <summary>
        /// A guard against a request the model cannot take, not a bound: past this many characters of history,
        /// a turn's results older than its last two rounds go as records (the evals' turns stay far below it).
        /// shortcut: a fixed number until the model's context window is known (agent design 9.1); then a share of it.
        /// </summary>
        internal const int TurnBudgetChars = 200000;

        // A count, an error or a short answer stays as it was.
        private const int KeepWholeUpTo = 500;
        private const int ListItems = 10;
        private static readonly HashSet<string> TextFields = new HashSet<string> { "body_plaintext", "snippet", "content_plaintext", "quoted_plaintext" };

        /// <summary>Replaces each tool result in the history (all of earlier turns) with its record; a copy, never the stored item.</summary>
        public static void CompactEarlierTurns(IList<JObject> history) => CompactBefore(history, history.Count, Note);

        /// <summary>Replaces each tool result before <paramref name="end"/> with its record, as a copy, marked with <paramref name="note"/>.</summary>
        public static void CompactBefore(IList<JObject> history, int end, string note)
        {
            for (var i = 0; i < end && i < history.Count; i++)
            {
                var item = history[i];
                if ((string)item["type"] != "function_call_output") continue;
                var output = (string)item["output"];
                string record;
                try
                {
                    record = Record(output, note);
                }
                catch (Exception ex)
                {
                    // A record is a saving, never a reason for a turn to fail: the result goes as it was.
                    TraceLog.Write("History record skipped: " + TraceLog.Code(ex), "CustomApi");
                    continue;
                }
                if (record == output) continue;
                var copy = (JObject)item.DeepClone();
                copy["output"] = record;
                history[i] = copy;
            }
        }

        /// <summary>The history's text in characters: messages, call arguments and results.</summary>
        public static int Size(IEnumerable<JObject> history) =>
            history.Sum(item => Length(item["content"]) + Length(item["arguments"]) + Length(item["output"]));

        private static int Length(JToken token) => token != null && token.Type == JTokenType.String ? ((string)token).Length : 0;

        internal static string Record(string output, string note = Note)
        {
            if (output == null || output.Length <= KeepWholeUpTo || output.StartsWith("{\"" + Marker + "\"", StringComparison.Ordinal)) return output;
            JObject result;
            try
            {
                result = ToolArgs.Parse(output);   // dates stay as written
            }
            catch (JsonException)
            {
                var end = char.IsHighSurrogate(output[KeepWholeUpTo - 1]) ? KeepWholeUpTo - 1 : KeepWholeUpTo;
                return output.Substring(0, end) + " [" + note + "]";
            }
            if (result[Marker] != null) return output;   // a record already
            Shorten(result);
            result.AddFirst(new JProperty(Marker, note));
            return result.ToString(Formatting.None);
        }

        private static void Shorten(JToken token)
        {
            if (token is JObject obj)
            {
                foreach (var property in obj.Properties().ToList())
                {
                    if (TextFields.Contains(property.Name)) property.Remove();
                    else if (property.Value is JArray list && list.Count > ListItems && list.Any(x => x is JObject))
                    {
                        // A list of results (messages, events, folders); a list of names (to, cc, attendees) stays whole.
                        var left = list.Count - ListItems;
                        while (list.Count > ListItems) list.RemoveAt(ListItems);
                        if (obj[property.Name + "_left_out"] == null) property.AddAfterSelf(new JProperty(property.Name + "_left_out", left));
                        Shorten(list);
                    }
                    else Shorten(property.Value);
                }
            }
            else if (token is JArray array)
            {
                foreach (var child in array) Shorten(child);
            }
        }
    }
}
