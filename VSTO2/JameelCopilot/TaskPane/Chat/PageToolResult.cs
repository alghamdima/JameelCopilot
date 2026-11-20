using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using JameelCopilot.Services;
using JameelCopilot.Services.Tools;

namespace JameelCopilot.TaskPane.Chat
{
    /// <summary>
    /// What the page gets of a tool's result. The model keeps the tool's own words; a failure's
    /// message is written for the model and can hold an exception's text or a path, so the page
    /// gets the failure's code with ApiErrors' text (it shows it on a PDF export's error card).
    /// </summary>
    internal static class PageToolResult
    {
        public static string For(string toolName, bool ok, string resultJson)
        {
            if (ok) return resultJson;   // a failed call's output is always error-shaped (CustomApiChatService.DispatchAsync)
            string code = null;
            try
            {
                var error = ToolArgs.Parse(resultJson)["error"];
                if (error is JObject e && e["code"]?.Type == JTokenType.String) code = (string)e["code"];
            }
            catch (JsonException) { }
            var message = toolName == "outlook_export_pdf" ? ApiErrors.ForExport(code) : ApiErrors.StepFailed;
            return new JObject(new JProperty("error", new JObject(
                new JProperty("code", code ?? "failed"),
                new JProperty("message", message)))).ToString(Formatting.None);
        }
    }
}
