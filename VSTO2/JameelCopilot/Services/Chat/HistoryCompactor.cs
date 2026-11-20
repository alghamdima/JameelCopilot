using System.Collections.Generic;
using System.Linq;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using JameelCopilot.Services.Tools;

namespace JameelCopilot.Services.Chat
{
    /// <summary>
    /// What a turn keeps of the earlier turns' tool results: a record, not the
    /// emails. Every field stays (ids, subjects, senders, recipients, dates,
    /// counts) except the long texts, and a list keeps its first items. "Open
    /// the second one" or "who was copied" still resolve; to answer from an
    /// email's content again, the model reads it again. The current turn keeps
    /// its results whole.
    /// </summary>
    internal static class HistoryCompactor
    {
        internal const string Note = "Shortened result of an earlier turn: email texts removed. Read an email again to answer from its content.";

        // A count, an error or a short answer stays as it was.
        private const int KeepWholeUpTo = 500;
        private const int ListItems = 10;
        private static readonly HashSet<string> TextFields = new HashSet<string> { "body_plaintext", "snippet", "content_plaintext", "quoted_plaintext" };

        /// <summary>Replaces each tool result in the history (all of earlier turns) with its record; a copy, never the stored item.</summary>
        public static void CompactEarlierTurns(IList<JObject> history)
        {
            for (var i = 0; i < history.Count; i++)
            {
                var item = history[i];
                if ((string)item["type"] != "function_call_output") continue;
                var output = (string)item["output"];
                var record = Record(output);
                if (record == output) continue;
                var copy = (JObject)item.DeepClone();
                copy["output"] = record;
                history[i] = copy;
            }
        }

        internal static string Record(string output)
        {
            if (output == null || output.Length <= KeepWholeUpTo || output.Contains(Note)) return output;
            JObject result;
            try
            {
                result = ToolArgs.Parse(output);   // dates stay as written
            }
            catch (JsonException)
            {
                return output.Substring(0, KeepWholeUpTo) + " [" + Note + "]";
            }
            Shorten(result);
            result.AddFirst(new JProperty("note", Note));
            return result.ToString(Formatting.None);
        }

        private static void Shorten(JToken token)
        {
            if (token is JObject obj)
            {
                foreach (var property in obj.Properties().ToList())
                {
                    if (TextFields.Contains(property.Name)) property.Remove();
                    else if (property.Value is JArray list && list.Count > ListItems)
                    {
                        var left = list.Count - ListItems;
                        while (list.Count > ListItems) list.RemoveAt(ListItems);
                        property.AddAfterSelf(new JProperty(property.Name + "_left_out", left));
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
