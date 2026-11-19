using System;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using JameelCopilot.Services;
using JameelCopilot.Services.Tools;
using JameelCopilot.Tests.Helpers;
using Xunit;

namespace JameelCopilot.Tests.Services.Tools
{
    /// <summary>A tool call's arguments reach the tool as the model wrote them.</summary>
    public class ToolArgsTests
    {
        [Theory]
        [InlineData("2026-11-19")]
        [InlineData("2026-11-19T10:00:00")]
        [InlineData("2026-11-19T10:00:00+03:00")]
        [InlineData("2026-11-19T07:00:00Z")]
        public void ADateLikeString_StaysAString(string value)
        {
            var args = ToolArgs.Parse("{\"date_from\":\"" + value + "\"}");

            Assert.Equal(JTokenType.String, args["date_from"].Type);
            Assert.Equal(value, (string)args["date_from"]);
        }

        [Theory]
        [InlineData("{\"a\":1}{\"a\":2}")]   // two calls a gateway ran together: refused, as JObject.Parse refuses them
        [InlineData("{\"a\":1} x")]
        [InlineData("[1]")]
        [InlineData("")]
        [InlineData("{\"a\":")]
        public void WhatIsNotOneObject_IsRefused(string json)
        {
            Assert.ThrowsAny<JsonException>(() => ToolArgs.Parse(json));
        }

        [Fact]
        public void SpaceOrACommentAfterTheObject_IsFine()
        {
            Assert.Equal(1, (int)ToolArgs.Parse("  {\"a\":1}\r\n ")["a"]);
            Assert.Equal(1, (int)ToolArgs.Parse("{\"a\":1} // done")["a"]);   // JObject.Parse took it too
        }

        // A PDF titled like a date is a PDF with that title, not refused as "title must be a string".
        [Fact]
        public void APdfTitledLikeADate_KeepsItsTitle()
        {
            var markdown = "# Notes\n\nText.";
            var args = ExportPdfArgsParser.Parse("{\"title\":\"2026-11-19T10:00:00\",\"content_markdown\":" + JsonConvert.ToString(markdown) + "}");

            Assert.Equal("2026-11-19T10:00:00", args.Title);
        }

        // The dispatcher parses and writes the arguments again before the tool sees them; that must change
        // nothing. A time with an offset other than this PC's came back in local time through JObject.Parse.
        [Fact]
        public async Task TheDispatcher_PassesDatesThroughUnchanged()
        {
            var offset = TimeZoneInfo.Local.GetUtcOffset(new DateTime(2026, 11, 19)) == TimeSpan.FromHours(5) ? "+06:00" : "+05:00";
            var json = "{\"date_from\":\"2026-11-19\",\"start\":\"2026-11-19T10:00:00" + offset + "\"}";
            string seen = null;
            var dispatcher = new ToolDispatcher(new IOutlookTool[] { new Echo(a => seen = a) }, surface: null);

            using (TestCultures.ArabicDecimals())
                await dispatcher.DispatchAsync("outlook_echo", json, CancellationToken.None);

            Assert.Equal(json, seen);
        }

        // The old path: a time with an offset became local time, which the search then read as UTC.
        [Fact]
        public void ASearchFrom10InRiyadh_Is7Utc()
        {
            var args = SearchMessagesArgsParser.ParseSearch("{\"date_from\":\"2026-11-19T10:00:00+03:00\"}");

            Assert.Equal(new DateTimeOffset(2026, 11, 19, 7, 0, 0, TimeSpan.Zero), args.DateFrom.Value.ToUniversalTime());
        }

        private sealed class Echo : IOutlookTool
        {
            private readonly Action<string> _seen;
            public Echo(Action<string> seen) { _seen = seen; }
            public string Name => "outlook_echo";
            public Task<string> ExecuteAsync(string argsJson, IOutlookSurface surface, CancellationToken ct)
            {
                _seen(argsJson);
                return Task.FromResult("{\"ok\":true}");
            }
        }
    }
}
