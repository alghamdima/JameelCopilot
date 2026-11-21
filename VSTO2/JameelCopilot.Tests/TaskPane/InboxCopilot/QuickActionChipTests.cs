using System.Linq;
using JameelCopilot.TaskPane.InboxCopilot;
using Xunit;

namespace JameelCopilot.Tests.TaskPane.InboxCopilot
{
    /// <summary>
    /// One Inbox pane: the chips for the selected email, for the mailbox, and
    /// the reports that used to live in a second, look-alike pane.
    /// </summary>
    public class QuickActionChipTests
    {
        private static string[] Titles(int selected) => QuickActionChip.Groups(selected).Select(g => g.Title).ToArray();

        private static string[] Labels(int selected, string group) =>
            QuickActionChip.Groups(selected).Single(g => g.Title == group).Chips.Select(c => c.Label).ToArray();

        [Fact]
        public void NoSelection_OffersTheMailboxAndTheReports()
        {
            Assert.Equal(new[] { "My mailbox", "Reports" }, Titles(0));
            Assert.Equal(new[] { "Start my day", "Prioritize my inbox", "Waiting for a reply", "Tidy my inbox", "Prepare for my next meeting", "New meeting" }, Labels(0, "My mailbox"));
            // With an email selected its own chips schedule the meeting, and no label starts with a symbol.
            Assert.DoesNotContain("New meeting", Labels(1, "My mailbox"));
            var everyLabel = new[] { 0, 1, 2 }.SelectMany(n => QuickActionChip.Groups(n)).SelectMany(g => g.Chips).Select(c => c.Label)
                .Concat(new[] { (string)QuickActionChip.AttachmentChip()["label"] });
            Assert.All(everyLabel, label => Assert.True(char.IsLetter(label[0]), label));
            Assert.Equal(QuickActionChip.TidyChipId, QuickActionChip.Groups(0).Single(g => g.Title == "My mailbox").Chips[3].Id);
            Assert.Equal(QuickActionChip.PrioritizeChipId, QuickActionChip.Groups(0).Single(g => g.Title == "My mailbox").Chips[1].Id);
            Assert.Equal(QuickActionChip.WaitingChipId, QuickActionChip.Groups(0).Single(g => g.Title == "My mailbox").Chips[2].Id);
            var day = QuickActionChip.Groups(0).Single(g => g.Title == "My mailbox").Chips[0];   // the day leads when nothing is selected
            Assert.Equal("action", day.Mode);
            Assert.Equal(QuickActionChip.DayChipId, day.Id);
            Assert.True(day.Primary);
            Assert.False(QuickActionChip.Groups(1).Single(g => g.Title == "My mailbox").Chips[0].Primary);   // Draft a reply leads then
        }

        [Fact]
        public void OneEmailSelected_LeadsWithDraftAReply()
        {
            Assert.Equal(new[] { "This email", "My mailbox", "Reports" }, Titles(1));
            Assert.Equal(new[] { "Draft a reply", "Summarize", "Action items", "Translate", "Schedule a meeting" }, Labels(1, "This email"));
            var actionItems = QuickActionChip.Groups(1)[0].Chips[2];   // a card with "Add to tasks", not a text answer
            Assert.Equal("action", actionItems.Mode);
            Assert.Equal(QuickActionChip.TodosChipId, actionItems.Id);
            Assert.True(QuickActionChip.TryGetPromptChip(QuickActionChip.Groups(1)[0].Chips[3].Id, out var translate, out _));
            Assert.Contains("into Arabic", translate);

            var reply = QuickActionChip.Groups(1)[0].Chips[0];
            Assert.Equal("action", reply.Mode);
            Assert.Equal(QuickActionChip.ReplyChipId, reply.Id);
            Assert.True(reply.Primary);
            Assert.Null(reply.Prompt);
        }

        [Fact]
        public void SeveralSelected_OffersToWorkOnThemTogether_NotAReply()
        {
            Assert.Equal(new[] { "Selected emails", "My mailbox", "Reports" }, Titles(3));
            Assert.Equal(new[] { "Summarize all", "Triage" }, Labels(3, "Selected emails"));
            Assert.DoesNotContain(QuickActionChip.Groups(3).SelectMany(g => g.Chips), c => c.Id == QuickActionChip.ReplyChipId);
        }

        // The Reports pane is gone; its six reports are a group here.
        [Fact]
        public void Reports_AreAllHere()
        {
            Assert.Equal(
                new[] { "Week digest", "My to-dos", "With a person", "Project status", "Email stats", "While I was out" },
                Labels(0, "Reports"));
        }

        // The owner once got "[name or email]" sent as it stood, and then "stopped".
        [Fact]
        public void PromptWithAPlaceholder_WaitsInTheInput_TheOthersAreSent()
        {
            foreach (var chip in QuickActionChip.Groups(1).SelectMany(g => g.Chips).Where(c => c.Mode != "action"))
            {
                Assert.False(string.IsNullOrWhiteSpace(chip.Prompt), chip.Label);
                Assert.Equal(chip.Prompt.Contains("[") ? "fill" : "send", chip.Mode);
            }
            var reports = QuickActionChip.Groups(0).Single(g => g.Title == "Reports").Chips;
            Assert.Equal(new[] { "With a person", "Project status", "While I was out" }, reports.Where(c => c.Mode == "fill").Select(c => c.Label));
        }

        // A chip is what the user reads: no tool name in it.
        [Fact]
        public void Prompts_NameNoTool()
        {
            Assert.All(QuickActionChip.Groups(1).SelectMany(g => g.Chips), c => Assert.DoesNotContain("outlook_", c.Prompt ?? ""));
        }

        [Fact]
        public void ToJson_IsWhatThePageTakes()
        {
            var json = QuickActionChip.ToJson(QuickActionChip.Groups(1));

            Assert.Equal("This email", (string)json[0]["title"]);
            Assert.Equal(
                "{\"label\":\"Draft a reply\",\"mode\":\"action\",\"id\":\"reply\",\"primary\":true}",
                json[0]["chips"][0].ToString(Newtonsoft.Json.Formatting.None));
            Assert.Equal("{\"label\":\"Summarize\",\"mode\":\"action\",\"id\":\"summarize\"}", json[0]["chips"][1].ToString(Newtonsoft.Json.Formatting.None));
            Assert.Equal("fill", (string)json[2]["chips"][2]["mode"]);
        }

        // These chips are known by id, never by text: a typed message that begins like one is the user's own.
        [Theory]
        [InlineData(1, "This email", "Summarize", QuickActionChip.SummarizeChipId, "Summarize the selected message", "Summarize this email.")]
        [InlineData(1, "This email", "Translate", QuickActionChip.TranslateChipId, "Translate the main message body", "Translate the selected email.")]
        [InlineData(0, "My mailbox", "Prepare for my next meeting", QuickActionChip.PrepMeetingChipId, "Find my next upcoming meeting", "Prepare for my next meeting.")]
        public void TheChipsThePaneRuns_AreActions_WithTheirPromptKeptByTheHost(int selected, string group, string label, string id, string promptStart, string shownLine)
        {
            var chip = QuickActionChip.Groups(selected).Single(g => g.Title == group).Chips.Single(c => c.Label == label);

            Assert.Equal(("action", id, null), (chip.Mode, chip.Id, chip.Prompt));
            Assert.True(QuickActionChip.TryGetPromptChip(id, out var prompt, out var shown));
            Assert.StartsWith(promptStart, prompt, System.StringComparison.Ordinal);
            Assert.Equal(shownLine, shown);
        }

        [Fact]
        public void TheOtherChips_AreRunAsCardsOrSent()
        {
            var schedule = QuickActionChip.Groups(1)[0].Chips.Single(c => c.Label == "Schedule a meeting");
            Assert.Equal(("action", QuickActionChip.ScheduleChipId), (schedule.Mode, schedule.Id));
            Assert.Equal("{\"label\":\"Summarize attachment\",\"mode\":\"action\",\"id\":\"summarize_attachment\"}", QuickActionChip.AttachmentChip().ToString(Newtonsoft.Json.Formatting.None));
            Assert.True(QuickActionChip.TryGetPromptChip(QuickActionChip.AttachmentChipId, out var attachment, out _));
            Assert.StartsWith("Summarize the attached file(s)", attachment);
            Assert.False(QuickActionChip.TryGetPromptChip(QuickActionChip.ReplyChipId, out _, out _));
            Assert.False(QuickActionChip.TryGetPromptChip(null, out _, out _));
        }

        // The last tool round answers from what was found (CustomApiChatServiceTests): no pane asks again
        // with words of its own, and chip lines are made in one place.
        [Theory]
        [InlineData("Chat", "ChatController.cs")]
        [InlineData("InboxCopilot", "InboxCopilotController.cs")]
        public void NoPane_AsksTheModelAgainInItsOwnWords(string folder, string file)
        {
            var source = JameelCopilot.Tests.Helpers.RepoFiles.ReadWithParts("VSTO2", "JameelCopilot", "TaskPane", folder, file);

            Assert.Contains("await _chat.RunTurnAsync(ctx, userText, _toolHost, sink, ", source);
            Assert.DoesNotContain("CancellationToken.None", source.Substring(source.IndexOf("await _chat.RunTurnAsync(ctx, userText, _toolHost, sink, ", System.StringComparison.Ordinal), 120));   // Stop must reach the turn
            Assert.DoesNotContain("ctx.UseTools = false", source);   // the old second ask under the rewrite prompt
            Assert.DoesNotContain("ChipLineMark", source);   // chip lines are made by StructuredAnswers.ChipLine
        }

        // Every chip whose answer is a card takes the turn, shows its working line and its failure the same
        // way: through RunCardAsync, not a copy of it (Prioritize and Tidy had their own).
        [Theory]
        [InlineData("RunPrioritizeAsync", "prio")]
        [InlineData("RunDayAsync", "day")]
        [InlineData("RunTodosAsync", "todos")]
        [InlineData("RunWaitingAsync", "wait")]
        [InlineData("RunTidyAsync", "tidy")]
        public void EachCardChip_RunsThroughTheOneCardRunner(string method, string kind)
        {
            var controller = JameelCopilot.Tests.Helpers.RepoFiles.ReadPartialClass("VSTO2", "JameelCopilot", "TaskPane", "InboxCopilot", "InboxCopilotController.cs");

            Assert.Contains("private Task " + method + "() => RunCardAsync(\"" + kind + "\", ", controller);
        }

        [Fact]
        public void ThePane_KnowsNoChipByItsText()
        {
            var controller = JameelCopilot.Tests.Helpers.RepoFiles.ReadWithParts("VSTO2", "JameelCopilot", "TaskPane", "InboxCopilot", "InboxCopilotController.cs");

            Assert.DoesNotContain("userText.StartsWith(", controller);
            Assert.DoesNotContain("[\"label\"] ==", controller);   // no chip found by its label
            Assert.Contains("QuickActionChip.TryGetPromptChip(chipId, out var prompt, out var shown)) _ = StartTurnAsync(prompt, shown, chipId);", controller);
            // A chip's turn is saved as the line the user saw, marked as Jameel Copilot's own words.
            Assert.Contains("chipId != null && i == initialSnapshot.Count) item = StructuredAnswers.ChipLine(shownUserText);", controller);
        }
    }
}
