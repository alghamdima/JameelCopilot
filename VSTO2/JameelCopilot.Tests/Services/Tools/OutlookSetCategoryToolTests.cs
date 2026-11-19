using System;
using System.Threading;
using System.Threading.Tasks;
using JameelCopilot.Services.Tools;
using Xunit;

namespace JameelCopilot.Tests.Services.Tools
{
    public class OutlookSetCategoryToolTests
    {
        [Fact]
        public async Task Execute_CallsSurface_AndReturnsOk()
        {
            string observedId = null, observedCat = null;
            var surface = new Surface { OnSet = (i, c) => { observedId = i; observedCat = c; } };
            var tool = new OutlookSetCategoryTool();
            var json = await tool.ExecuteAsync(
                "{\"message_id\":\"m1\",\"category\":\"Important\"}",
                surface, CancellationToken.None);
            Assert.Contains("\"ok\":true", json);
            Assert.Equal("m1", observedId);
            Assert.Equal("Important", observedCat);
        }

        [Fact]
        public async Task Execute_RejectsEmptyCategory()
        {
            var surface = new Surface { OnSet = (_, __) => { } };
            var tool = new OutlookSetCategoryTool();
            var json = await tool.ExecuteAsync(
                "{\"message_id\":\"m1\",\"category\":\"\"}",
                surface, CancellationToken.None);
            Assert.Contains("\"code\":\"invalid_arguments\"", json);
        }

        // Outlook did not change the email (gone, not an email, refused): the model is told so, never "ok".
        [Fact]
        public async Task Execute_ReportsAnEmailThatWasNotChanged()
        {
            var surface = new Surface { OnSet = (_, __) => { }, Changed = false };
            var json = await new OutlookSetCategoryTool().ExecuteAsync("{\"message_id\":\"m1\",\"category\":\"Finance\"}", surface, CancellationToken.None);
            Assert.Contains("\"code\":\"not_changed\"", json);
            Assert.DoesNotContain("\"ok\":true", json);
        }

        private sealed class Surface : MinimalSurface
        {
            public Action<string, string> OnSet { get; set; }
            public bool Changed { get; set; } = true;
            public override bool SetCategory(string messageId, string category) { OnSet(messageId, category); return Changed; }
        }
    }
}
