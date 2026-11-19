using System.IO;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace JameelCopilot.Services.Tools
{
    /// <summary>
    /// A tool call's arguments, every value as the model wrote it. JObject.Parse turns a string
    /// that looks like an ISO date and time into a DateTime: a category "2026-11-19T10:00:00" was
    /// written as "11/19/2026 10:00:00", a time with an offset came back in local time, and a
    /// search for "10:00+03:00" then read that local 10:00 as UTC (three hours late in Riyadh).
    /// Every tool reads its arguments through here; an Excel date cell is typed from the string
    /// (ExcelCellCoercer), not from a date token.
    /// </summary>
    internal static class ToolArgs
    {
        /// <summary>Throws JsonException on bad JSON, a value that is not an object, or text after it.</summary>
        public static JObject Parse(string json)
        {
            using (var reader = new JsonTextReader(new StringReader(json ?? "")) { DateParseHandling = DateParseHandling.None })
            {
                var args = JObject.Load(reader);
                while (reader.Read())   // a comment after the object is fine, as it was for JObject.Parse
                {
                    if (reader.TokenType != JsonToken.Comment) throw new JsonReaderException("Additional text after the arguments.");
                }
                return args;
            }
        }
    }
}
