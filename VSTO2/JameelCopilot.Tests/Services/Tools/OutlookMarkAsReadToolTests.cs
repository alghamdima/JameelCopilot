using System;
using System.Threading;
using System.Threading.Tasks;
using JameelCopilot.Services.Tools;
using Xunit;

namespace JameelCopilot.Tests.Services.Tools
{
    public class OutlookMarkAsReadToolTests
    {
        [Fact]
        public async Task Execute_CallsSurface_AndReturnsOk()
        {
            string observedId = null; bool? observedRead = null;
            var surface = new Surface
            {
                OnMark = (id, r) => { observedId = id; observedRead = r; }
            };
            var tool = new OutlookMarkAsReadTool();
            var json = await tool.ExecuteAsync(
                "{\"message_id\":\"m1\",\"read\":true}", surface, CancellationToken.None);
            Assert.Contains("\"ok\":true", json);
            Assert.Equal("m1", observedId);
            Assert.True(observedRead);
        }

        [Fact]
        public async Task Execute_ReturnsErrorWhenArgsInvalid()
        {
            var surface = new Surface { OnMark = (_, __) => { } };
            var tool = new OutlookMarkAsReadTool();
            var json = await tool.ExecuteAsync(
                "{\"message_id\":\"m1\"}", surface, CancellationToken.None);
            Assert.Contains("\"code\":\"invalid_arguments\"", json);
        }

        // Outlook did not change the email (gone, not an email, refused): the model is told so, never "ok".
        [Fact]
        public async Task Execute_ReportsAnEmailThatWasNotChanged()
        {
            var surface = new Surface { OnMark = (_, __) => { }, Changed = false };
            var json = await new OutlookMarkAsReadTool().ExecuteAsync("{\"message_id\":\"m1\",\"read\":true}", surface, CancellationToken.None);
            Assert.Contains("\"code\":\"not_changed\"", json);
            Assert.DoesNotContain("\"ok\":true", json);
        }

        private sealed class Surface : MinimalSurface
        {
            public Action<string, bool> OnMark { get; set; }
            public bool Changed { get; set; } = true;
            public override bool MarkAsRead(string messageId, bool read) { OnMark(messageId, read); return Changed; }
        }
    }
}
