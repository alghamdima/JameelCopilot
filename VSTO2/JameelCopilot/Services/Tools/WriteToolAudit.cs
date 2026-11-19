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
        /// <summary>What a write tool tells the model when Outlook did not change the email.</summary>
        public const string NotChanged = "The email could not be changed. It may have been moved or deleted.";

        /// <summary>The line for a write tool's call; null for any other tool.</summary>
        public static string Line(string toolName, string argsJson)
        {
            // Parsed as the tools parse them (JObject.Parse), so a value reads as the tool read it.
            JObject args = null;
            try { args = JObject.Parse(argsJson ?? ""); }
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
                    string category = null;
                    try { category = (string)args["category"]; }
                    catch (ArgumentException) { }
                    var shown = StructuredAnswers.OneLine(category);
                    if (shown.Length > 60) shown = shown.Substring(0, 60) + "...";
                    return "Wrote: set the category \"" + shown + "\" on an email.";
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
