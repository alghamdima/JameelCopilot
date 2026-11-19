using System.IO;
using JameelCopilot.Services.Tools;
using JameelCopilot.Tests.Helpers;
using Xunit;

namespace JameelCopilot.Tests.Services.Tools
{
    /// <summary>
    /// When the model changes the mailbox by itself (a write tool an
    /// administrator enabled), the chat says what it changed.
    /// </summary>
    public class WriteToolAuditTests
    {
        [Theory]
        [InlineData("outlook_mark_as_read", "{\"message_id\":\"m1\",\"read\":true}", "Wrote: marked an email as read.")]
        [InlineData("outlook_mark_as_read", "{\"message_id\":\"m1\",\"read\":false}", "Wrote: marked an email as unread.")]
        [InlineData("outlook_flag_message", "{\"message_id\":\"m1\",\"flag\":\"todo\"}", "Wrote: flagged an email for follow-up.")]
        [InlineData("outlook_flag_message", "{\"message_id\":\"m1\",\"flag\":\"complete\"}", "Wrote: marked an email's flag complete.")]
        [InlineData("outlook_flag_message", "{\"message_id\":\"m1\",\"flag\":\"none\"}", "Wrote: cleared an email's flag.")]
        [InlineData("outlook_set_category", "{\"message_id\":\"m1\",\"category\":\"Finance\\nQ4\"}", "Wrote: set the category \"Finance Q4\" on an email.")]
        [InlineData("outlook_set_category", "{\"message_id\":\"m1\",\"category\":2026}", "Wrote: set the category \"2026\" on an email.")]
        [InlineData("outlook_create_draft", "{\"subject\":\"Hi\",\"body_plaintext\":\"x\"}", "Wrote: saved a draft in Drafts.")]
        public void EachWriteTool_HasItsLine(string tool, string args, string line)
        {
            Assert.Equal(line, WriteToolAudit.Line(tool, args));
        }

        // The line names the category the tool wrote, even for a value JSON reads as a number or a date.
        [Theory]
        [InlineData("Finance")]
        [InlineData("2026")]
        [InlineData("\"2026-11-19T10:00:00\"")]
        public async System.Threading.Tasks.Task TheCategoryLine_NamesWhatTheToolWrote(string value)
        {
            var json = value.StartsWith("\"") || value == "2026" ? value : "\"" + value + "\"";
            var args = "{\"message_id\":\"m1\",\"category\":" + json + "}";
            var surface = new Categories();

            await new OutlookSetCategoryTool().ExecuteAsync(args, surface, System.Threading.CancellationToken.None);

            Assert.Equal("Wrote: set the category \"" + surface.Written + "\" on an email.", WriteToolAudit.Line("outlook_set_category", args));
        }

        [Fact]
        public void ALongCategory_IsShownCut_NeverInsideAnEmoji()
        {
            var line = WriteToolAudit.Line("outlook_set_category", "{\"category\":\"" + new string('x', 200) + "\"}");
            Assert.Equal("Wrote: set the category \"" + new string('x', 60) + "...\" on an email.", line);

            var emoji = WriteToolAudit.Line("outlook_set_category", "{\"category\":\"" + new string('x', 59) + "😀tail\"}");
            Assert.Equal("Wrote: set the category \"" + new string('x', 59) + "...\" on an email.", emoji);
        }

        // A value that looks like a date reaches Outlook as the model wrote it, not as a date in the PC's calendar.
        [Fact]
        public async System.Threading.Tasks.Task ADateLikeValue_IsWrittenAsTyped()
        {
            var surface = new Categories();
            using (JameelCopilot.Tests.Helpers.TestCultures.ArabicDecimals())
            {
                await new OutlookSetCategoryTool().ExecuteAsync("{\"message_id\":\"m1\",\"category\":\"2026-11-19T10:00:00\"}", surface, System.Threading.CancellationToken.None);
                await new OutlookCreateDraftTool().ExecuteAsync("{\"subject\":\"2026-11-19T10:00:00\",\"body_plaintext\":\"x\"}", surface, System.Threading.CancellationToken.None);
            }

            Assert.Equal("2026-11-19T10:00:00", surface.Written);
            Assert.Equal("2026-11-19T10:00:00", surface.Draft.Subject);
        }

        private sealed class Categories : MinimalSurface
        {
            public string Written;
            public CreateDraftArgs Draft;
            public override bool SetCategory(string messageId, string category) { Written = category; return true; }
            public override CreatedDraft CreateDraft(CreateDraftArgs args) { Draft = args; return new CreatedDraft { DraftId = "d1", Location = "Drafts" }; }
        }

        // A write tool an administrator can enable without a line would change the mailbox in silence.
        [Fact]
        public void EveryWriteTool_TheSettingsKnow_HasALine()
        {
            foreach (var tool in JameelCopilot.Services.MachineSettings.AllWriteTools)
                Assert.NotNull(WriteToolAudit.Line(tool, "{}"));
        }

        [Theory]
        [InlineData("outlook_search_messages", "{}")]
        [InlineData("jc_propose_meeting", "{}")]
        [InlineData(null, "{}")]
        public void OtherTools_HaveNone(string tool, string args)
        {
            Assert.Null(WriteToolAudit.Line(tool, args));
        }

        [Theory]
        [InlineData("not json")]
        [InlineData("{\"flag\":{\"x\":1}}")]
        [InlineData(null)]
        public void BadArguments_StillGiveALine_AndNeverThrow(string args)
        {
            Assert.Equal("Wrote: flagged an email for follow-up.", WriteToolAudit.Line("outlook_flag_message", args));
        }

        // The service says when the mailbox changed (CustomApiChatServiceTests); both panes show the line.
        [Theory]
        [InlineData("Chat", "ChatController.cs")]
        [InlineData("InboxCopilot", "InboxCopilotController.cs")]
        public void BothPanes_ShowTheLine(string folder, string file)
        {
            var source = File.ReadAllText(RepoFiles.Find("VSTO2", "JameelCopilot", "TaskPane", folder, file));
            var handler = source.Substring(source.IndexOf("public override void OnMailboxChanged(string line)", System.StringComparison.Ordinal));

            Assert.Contains("_owner.RunScript(\"jameelcopilot.appendAuditRow(\" + JsString(line) + \");\")", handler.Substring(0, 200));
        }
    }
}
