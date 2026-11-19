using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using JameelCopilot.Services.Tools;
using JameelCopilot.TaskPane.Chat;
using Xunit;

namespace JameelCopilot.Tests.TaskPane.Chat
{
    /// <summary>
    /// The Outlook windows a card's button opens: a meeting request from a
    /// proposal Jameel Copilot kept, and an email Jameel Copilot listed.
    /// </summary>
    public class WindowsBridgeTests
    {
        // Slot 0: Room A busy, Room B free. Slot 1: nothing free but Room A.
        private const string Proposal =
            "{\"result_type\":\"meeting_proposal\",\"subject\":\"Loan sync\",\"attendees\":[\"sara@example.com\"]," +
            "\"agenda\":\"Goal\",\"room\":\"RoomA@example.com\"," +
            "\"slots\":[{\"start\":\"2026-11-18T10:00\",\"end\":\"2026-11-18T10:30\",\"free_rooms\":[{\"email\":\"RoomB@example.com\"}]}," +
            "{\"start\":\"2026-11-18T11:00\",\"end\":\"2026-11-18T11:30\"}]," +
            "\"room_options\":[{\"label\":\"Room A\",\"value\":\"RoomA@example.com\",\"free_slots\":[1]}," +
            "{\"label\":\"Room C\",\"value\":\"RoomC@example.com\",\"free_slots\":[0]}," +
            "{\"label\":\"Room B\",\"value\":\"RoomB@example.com\",\"free_slots\":[0]}]}";

        private readonly Windows _outlook = new Windows();
        private readonly List<string> _scripts = new List<string>();

        private WindowsBridge Bridge()
        {
            var bridge = new WindowsBridge(_outlook, s => { _scripts.Add(s); return Task.CompletedTask; });
            bridge.Offered("call1", ProposeMeetingTool.ToolName, true, Proposal);
            return bridge;
        }

        private static JObject Open(string call, int slot, int roomIndex) =>
            new JObject(new JProperty("call", call), new JProperty("slot", slot), new JProperty("room_index", roomIndex));

        [Theory]
        [InlineData(0, -1, "RoomA@example.com", null)]          // no room picked: the proposal's own
        [InlineData(0, 1, "RoomC@example.com", null)]           // the picked room is free then
        [InlineData(0, 0, "RoomB@example.com", "Room A is not free at that time, so the request uses Room B instead.")]
        [InlineData(1, 1, "Microsoft Teams Meeting", "Room C is not free at that time, so the request is a Teams meeting instead.")]
        [InlineData(1, 0, "RoomA@example.com", null)]
        [InlineData(0, 7, "RoomA@example.com", null)]           // an index the card never showed
        public void AMeeting_OpensWithTheRoomFreeAtThatSlot_AndSaysSoWhenItSwapped(int slot, int roomIndex, string room, string note)
        {
            Assert.True(Bridge().Handle("meeting_open", Open("call1", slot, roomIndex)));

            var opened = Assert.Single(_outlook.Meetings);
            Assert.Equal(room, opened.Proposal.Room);
            Assert.Equal(slot, opened.Slot);
            Assert.Equal("Loan sync", opened.Proposal.Subject);
            Assert.Equal(new[] { "sara@example.com" }, opened.Proposal.Attendees);
            Assert.Equal("Goal", opened.Proposal.Agenda);
            Assert.Equal(2, opened.Proposal.Slots.Count);
            Assert.Equal(3, opened.Proposal.RoomOptions.Count);
            Assert.Equal(note == null ? new string[0] : new[] { "jameelcopilot.appendAuditRow(" + Newtonsoft.Json.JsonConvert.SerializeObject(note) + ");" }, _scripts);
        }

        // A room picked on one click is not kept for the next.
        [Fact]
        public void PickingARoom_LeavesTheKeptProposalAsItWas()
        {
            var bridge = Bridge();

            bridge.Handle("meeting_open", Open("call1", 0, 1));
            bridge.Handle("meeting_open", Open("call1", 0, -1));

            Assert.Equal(new[] { "RoomC@example.com", "RoomA@example.com" }, _outlook.Meetings.Select(m => m.Proposal.Room));
        }

        // The page names the card; only a proposal the host kept opens.
        [Fact]
        public void AMeeting_OpensOnlyFromAKeptProposal()
        {
            var bridge = Bridge();
            bridge.Offered("call2", ProposeMeetingTool.ToolName, false, Proposal);        // a failed call
            bridge.Offered("call3", ProposeRuleTool.ToolName, true, Proposal);            // another tool

            foreach (var call in new[] { "call2", "call3", "nope" })
                Assert.True(bridge.Handle("meeting_open", Open(call, 0, -1)));
            Assert.True(bridge.Handle("meeting_open", new JObject()));

            Assert.Empty(_outlook.Meetings);
            Assert.Equal(4, _scripts.Count);
            Assert.All(_scripts, s => Assert.Equal("jameelcopilot.appendAuditRow(\"The meeting request could not be opened.\");", s));
        }

        [Theory]
        [InlineData(-1)]
        [InlineData(0)]   // a swapped room: no word about the room for a window that did not open
        public void AMeetingOutlookRefuses_SaysSo(int roomIndex)
        {
            _outlook.Result = false;

            Bridge().Handle("meeting_open", Open("call1", 0, roomIndex));

            Assert.Single(_outlook.Meetings);
            Assert.Equal("jameelcopilot.appendAuditRow(\"The meeting request could not be opened.\");", Assert.Single(_scripts));
        }

        [Fact]
        public void AListedEmail_Opens_AndAFailureSaysSo()
        {
            var bridge = Bridge();

            Assert.True(bridge.Handle("open_message", new JObject(new JProperty("id", "m1"))));
            Assert.Empty(_scripts);

            _outlook.Result = false;
            Assert.True(bridge.Handle("open_message", new JObject(new JProperty("id", "m2"))));

            Assert.Equal(new[] { "m1", "m2" }, _outlook.Messages);
            Assert.Equal("jameelcopilot.appendAuditRow(\"That email could not be opened. It may have been moved or deleted.\");", Assert.Single(_scripts));
        }

        // The service keeps proposals from its own thread while the page's clicks read them. A race this
        // narrow does not show in a unit test (a stress test passed without the lock), so the lock is held here.
        [Theory]
        [InlineData("WindowsBridge.cs", "_meetings")]
        [InlineData("RulesBridge.cs", "_proposed")]
        public void TheKeptProposals_AreTouchedOnlyUnderTheirLock(string file, string field)
        {
            var source = System.IO.File.ReadAllText(JameelCopilot.Tests.Helpers.RepoFiles.Find("VSTO2", "JameelCopilot", "TaskPane", "Chat", file));
            var locked = System.Text.RegularExpressions.Regex.Replace(source,
                @"lock \(" + field + @"\)\s*(\{[^{}]*\}|[^;{]*;)", "");
            var outside = System.Text.RegularExpressions.Regex.Matches(locked, field + @"\s*[\.\[]").Count;

            Assert.Equal(2, System.Text.RegularExpressions.Regex.Matches(source, @"lock \(" + field + @"\)").Count);
            Assert.Equal(0, outside);
        }

        [Fact]
        public void OtherMessages_AreNotTheBridges()
        {
            Assert.False(Bridge().Handle("rule_create", new JObject(new JProperty("call", "call1"))));
            Assert.Empty(_outlook.Meetings);
            Assert.Empty(_scripts);
        }

        private sealed class Windows : IWindowSurface
        {
            public bool Result = true;
            public readonly List<(MeetingProposal Proposal, int Slot)> Meetings = new List<(MeetingProposal, int)>();
            public readonly List<string> Messages = new List<string>();

            public bool OpenMeetingRequest(MeetingProposal proposal, int slot) { Meetings.Add((proposal, slot)); return Result; }
            public bool OpenMessage(string messageId) { Messages.Add(messageId); return Result; }
        }
    }
}
