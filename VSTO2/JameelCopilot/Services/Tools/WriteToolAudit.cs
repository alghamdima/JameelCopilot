using System;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace JameelCopilot.Services.Tools
{
    /// <summary>
    /// The line the chat shows after the model changed the mailbox through one
    /// of the four write tools. The tools answer only {"ok":true}, so the line
    /// is made from the tool's name and its arguments.
    /// </summary>
    public static class WriteToolAudit
    {
        /// <summary>The line for a write tool's call; null for any other tool.</summary>
        public static string Line(string toolName, string argsJson)
        {
            JObject args = null;
            try { args = Prefs.StoredJson.Parse(argsJson ?? ""); }
            catch (JsonException) { }
            args = args ?? new JObject();

            switch (toolName)
            {
                case "outlook_mark_as_read":
                    return args["read"]?.Type == JTokenType.Boolean && !(bool)args["read"]
                        ? "Wrote: marked an email as unread."
                        : "Wrote: marked an email as read.";
                case "outlook_flag_message":
                    switch (Text(args, "flag"))
                    {
                        case "complete": return "Wrote: marked an email's flag complete.";
                        case "none": return "Wrote: cleared an email's flag.";
                        default: return "Wrote: flagged an email for follow-up.";
                    }
                case "outlook_set_category":
                    // Read as the tool reads it, so a number is shown as the category it became.
                    string category = null;
                    try { category = (string)args["category"]; }
                    catch (ArgumentException) { }
                    return "Wrote: set the category \"" + StructuredAnswers.OneLine(category) + "\" on an email.";
                case "outlook_create_draft":
                    return "Wrote: saved a draft in Drafts.";
                default:
                    return null;
            }
        }

        private static string Text(JObject args, string name) =>
            args[name]?.Type == JTokenType.String ? (string)args[name] : null;
    }
}
