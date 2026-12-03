using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using JameelCopilot.Services.Export;
using JameelCopilot.Services.Tools;
using JameelCopilot.Tests.Helpers;
using Xunit;

namespace JameelCopilot.Tests.Services.Tools
{
    /// <summary>
    /// The calendar (Copilot's scheduling and meeting prep): reading it,
    /// finding common free times, and proposing a meeting the user sends.
    /// </summary>
    public class CalendarToolsTests
    {
        // Sunday 15 Nov 2026 is a working day in sun-thu; Friday 20 and Saturday 21 are not.
        private static readonly DateTime Sunday = new DateTime(2026, 11, 15);

        private static string Grid(params (int fromSlot, int toSlot)[] busy)
        {
            var chars = Enumerable.Repeat('0', 48 * 14).ToArray();
            foreach (var (a, b) in busy) for (var i = a; i < b; i++) chars[i] = '2';
            return new string(chars);
        }

        private static int Slot(int day, int hour, int minute = 0) => day * 48 + hour * 2 + minute / 30;

        [Fact]
        public void Find_GivesTimesEveryoneIsFree_InWorkingHours()
        {
            var me = Grid((Slot(0, 8), Slot(0, 10)));           // busy 08:00-10:00 Sunday
            var sara = Grid((Slot(0, 10), Slot(0, 11)));        // busy 10:00-11:00 Sunday

            var slots = MeetingTimes.Find(new[] { me, sara }, Sunday, Sunday, Sunday.AddDays(1).AddHours(-1), 60,
                new TimeSpan(8, 0, 0), new TimeSpan(17, 0, 0), MeetingTimes.WorkDays("sun-thu"));

            Assert.Equal(new DateTime(2026, 11, 15, 11, 0, 0), slots[0].Item1);
            Assert.Equal(new DateTime(2026, 11, 15, 12, 0, 0), slots[0].Item2);
            Assert.Equal(new DateTime(2026, 11, 15, 12, 0, 0), slots[1].Item1);   // the next one starts when this ends
            Assert.Equal(3, slots.Count);                                        // at most three a day
        }

        [Fact]
        public void Find_SkipsTheWeekend_ThePast_AndUnreadableCalendars()
        {
            var thursdayNoon = new DateTime(2026, 11, 19, 16, 0, 0);   // only 16:00-17:00 left that day
            var slots = MeetingTimes.Find(new[] { Grid(), null }, Sunday, thursdayNoon, new DateTime(2026, 11, 22, 23, 0, 0), 30,
                new TimeSpan(8, 0, 0), new TimeSpan(17, 0, 0), MeetingTimes.WorkDays(null), max: 8);

            Assert.Equal(new DateTime(2026, 11, 19, 16, 0, 0), slots[0].Item1);
            Assert.DoesNotContain(slots, s => s.Item1.DayOfWeek == DayOfWeek.Friday || s.Item1.DayOfWeek == DayOfWeek.Saturday);
            Assert.Contains(slots, s => s.Item1.Date == new DateTime(2026, 11, 22));   // the next Sunday
        }

        // The user's own grid from their calendar folder, when their free/busy cannot be read.
        [Fact]
        public void GridFrom_MarksEachSlotWithTheBusiestItem()
        {
            CalendarEvent Item(DateTime start, DateTime end, string showAs) => new CalendarEvent { Start = start, End = end, ShowAs = showAs };
            var grid = MeetingTimes.GridFrom(new[]
            {
                Item(Sunday.AddHours(9), Sunday.AddHours(10), "busy"),
                Item(Sunday.AddHours(9.5), Sunday.AddHours(11), "tentative"),      // overlaps the busy hour
                Item(Sunday.AddDays(1), Sunday.AddDays(2), "free"),                 // a free all-day item stays free
                Item(Sunday.AddDays(-1).AddHours(23), Sunday.AddHours(1), "out_of_office"),   // began the day before
                Item(Sunday.AddDays(2).AddHours(14).AddMinutes(10), Sunday.AddDays(2).AddHours(14).AddMinutes(40), "elsewhere"),
            }, Sunday, 3);

            Assert.Equal(3 * 48, grid.Length);
            Assert.Equal("33", grid.Substring(Slot(0, 0), 2));
            Assert.Equal('0', grid[Slot(0, 1)]);
            Assert.Equal("2211", grid.Substring(Slot(0, 9), 4));
            Assert.Equal('0', grid[Slot(0, 11)]);
            Assert.Equal(new string('0', 48), grid.Substring(Slot(1, 0), 48));
            Assert.Equal("44", grid.Substring(Slot(2, 14), 2));   // 14:10-14:40 touches two slots
            Assert.Equal(false, MeetingTimes.IsFree(grid, Sunday, Sunday.AddHours(9), Sunday.AddHours(10)));
            Assert.Equal(true, MeetingTimes.IsFree(grid, Sunday, Sunday.AddHours(10), Sunday.AddHours(11), ignoreTentative: true));
        }

        [Fact]
        public void WorkDays_SunToThu_ByDefault_OrMonToFri()
        {
            Assert.Contains(DayOfWeek.Sunday, MeetingTimes.WorkDays("sun-thu"));
            Assert.DoesNotContain(DayOfWeek.Friday, MeetingTimes.WorkDays(""));
            Assert.Contains(DayOfWeek.Friday, MeetingTimes.WorkDays("MON-FRI"));
            Assert.DoesNotContain(DayOfWeek.Sunday, MeetingTimes.WorkDays("mon-fri"));
        }

        private class Calendar : ICalendarSurface, IOutlookSurface
        {
            public IReadOnlyList<CalendarEvent> Events = new CalendarEvent[0];
            public IDictionary<string, string> FreeBusy = new Dictionary<string, string>();
            public DateTime? AskedFrom, AskedTo;
            public IReadOnlyList<CalendarEvent> ListCalendarEvents(DateTime from, DateTime to, int max) { AskedFrom = from; AskedTo = to; return Events; }
            public IDictionary<string, string> GetFreeBusy(IEnumerable<string> people, DateTime day) => FreeBusy;

            public ComposeStateResult GetCurrentComposeState(bool includeFullBody) => null;
            public IReadOnlyList<FolderResult> ListFolders() => null;
            public SearchResult SearchMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken)) => null;
            public MessageDetail ReadMessage(string messageId, bool includeFullBody) => null;
            public IReadOnlyList<MessageDetail> ReadMessages(string[] ids, bool includeBody, int maxItems, CancellationToken ct = default(CancellationToken)) => null;
            public int CountMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken)) => 0;
            public IReadOnlyList<AggregationBucket> AggregateMessages(AggregateMessagesArgs args, CancellationToken ct = default(CancellationToken)) => null;
            public IReadOnlyList<ThreadSummary> ListRecentThreadsWith(string recipientEmail, int maxThreads) => null;
            public FileSavedResult ExportExcel(ExportExcelArgs args, CancellationToken ct = default(CancellationToken)) => null;
            public FileSavedResult ExportPdf(ExportPdfArgs args, CancellationToken ct = default(CancellationToken)) => null;
            public CreatedDraft CreateDraft(CreateDraftArgs args) => null;
            public CurrentSelectionResult GetCurrentSelection(bool includeFullBodies, int maxItems) => null;
            public bool MarkAsRead(string messageId, bool read) => true;
            public bool FlagMessage(string messageId, string flag) => true;
            public bool SetCategory(string messageId, string category) => true;
        }

        [Fact]
        public async Task ListEvents_ReturnsTheCalendar_AndCapsThePeriod()
        {
            var calendar = new Calendar
            {
                Events = new[] { new CalendarEvent { Subject = "Budget review", Start = Sunday.AddHours(10), End = Sunday.AddHours(11), ShowAs = "busy", Attendees = "Sara Example" } },
            };

            var json = JObject.Parse(await new ListCalendarEventsTool().ExecuteAsync(
                "{\"date_from\":\"2026-11-15T00:00\",\"date_to\":\"2027-03-01T00:00\"}", calendar, CancellationToken.None));

            Assert.Equal("Budget review", (string)json["events"][0]["subject"]);
            Assert.Equal("2026-11-15T10:00", (string)json["events"][0]["start"]);
            Assert.Equal(Sunday.AddDays(31), calendar.AskedTo);
        }

        [Fact]
        public async Task CalendarTools_OnASurfaceWithoutACalendar_SayWhy()
        {
            var json = JObject.Parse(await new ListCalendarEventsTool().ExecuteAsync("{}", null, CancellationToken.None));

            Assert.Equal("invalid_arguments", (string)json["error"]["code"]);
        }

        [Fact]
        public async Task FindTimes_NamesCalendarsItCouldNotRead()
        {
            var calendar = new Calendar { FreeBusy = new Dictionary<string, string> { ["me"] = Grid(), ["sara@example.com"] = Grid(), ["ghost@example.com"] = null } };

            var json = JObject.Parse(await new FindMeetingTimesTool().ExecuteAsync(
                "{\"attendees\":[\"sara@example.com\",\"ghost@example.com\"],\"duration_minutes\":30,\"date_from\":\"2030-01-06T08:00\",\"date_to\":\"2030-01-07T17:00\"}",
                calendar, CancellationToken.None));

            Assert.Equal(new[] { "ghost@example.com" }, json["calendars_not_read"].Select(t => (string)t));
            Assert.Equal("local", (string)json["time_zone"]);
            Assert.True(json["slots"] is JArray);
        }

        [Theory]
        [InlineData("{\"duration_minutes\":5}")]
        [InlineData("{\"duration_minutes\":600}")]
        public async Task FindTimes_RefusesAnOddDuration(string args)
        {
            var json = JObject.Parse(await new FindMeetingTimesTool().ExecuteAsync(args, new Calendar(), CancellationToken.None));

            Assert.Equal("invalid_arguments", (string)json["error"]["code"]);
        }

        // The model can only propose; the page shows the times; a click opens Outlook's window.
        [Fact]
        public async Task ProposeMeeting_IsAProposal_CheckedAndCut()
        {
            var args = "{\"subject\":\"Budget\\nreview\",\"attendees\":[\"sara@example.com\",\"\",\"sara@example.com\"],\"agenda\":\"1. Numbers\"," +
                       "\"slots\":[{\"start\":\"2026-11-16T10:00\",\"end\":\"2026-11-16T10:30\"},{\"start\":\"2026-11-16T12:00\",\"end\":\"2026-11-16T11:00\"}," +
                       "{\"start\":\"bad\",\"end\":\"2026-11-16T11:00\"}]}";

            var result = await new ProposeMeetingTool().ExecuteAsync(args, null, CancellationToken.None);
            var json = JObject.Parse(result);

            Assert.Equal("meeting_proposal", (string)json["result_type"]);
            Assert.Equal("Budget review", (string)json["subject"]);
            Assert.Equal(new[] { "sara@example.com" }, json["attendees"].Select(t => (string)t));
            Assert.Single(json["slots"]);
            Assert.Contains("Nothing is sent", (string)json["status"]);

            var kept = MeetingProposal.FromResult(result);
            Assert.Equal(new DateTime(2026, 11, 16, 10, 0, 0), kept.Slots[0].Item1);
            Assert.Null(MeetingProposal.FromResult("{\"result_type\":\"memory_proposal\"}"));
            Assert.Equal("invalid_arguments", (string)JObject.Parse(await new ProposeMeetingTool().ExecuteAsync("{\"subject\":\"x\"}", null, CancellationToken.None))["error"]["code"]);
        }

        [Fact]
        public async Task ProposeMeeting_BuildsRoomDisplay_AndDropdownOptions()
        {
            var surface = new RoomAwareCalendar
            {
                PreferredBuilding = "HO1",
                Rooms = new[]
                {
                    new RoomInfo { Name = "Room Lexus HO2 FF Wing4", Email = "RoomHO2Lexus@example.com", Free = true },
                    new RoomInfo { Name = "Room Crown HO1 FF Wing4", Email = "RoomHO1Crown@example.com", Free = true },
                }
            };
            var args = "{\"subject\":\"Daily Loan Sync\",\"attendees\":[\"sara@example.com\"],\"room\":\"RoomHO1Crown@example.com\"," +
                       "\"slots\":[{\"start\":\"2026-11-18T10:00\",\"end\":\"2026-11-18T10:30\"}]}";

            var result = await new ProposeMeetingTool().ExecuteAsync(args, surface, CancellationToken.None);
            var json = JObject.Parse(result);

            Assert.Equal("Room Crown HO1 FF Wing4", (string)json["room_display"]);
            var opts = (JArray)json["room_options"];
            Assert.NotNull(opts);
            Assert.Equal("Room Crown HO1 FF Wing4", (string)opts[0]["label"]); // HO1 preferred first
            Assert.Contains(opts, o => (string)o["value"] == "Microsoft Teams Meeting");

            var kept = MeetingProposal.FromResult(result);
            Assert.Equal("RoomHO1Crown@example.com", kept.Room);
            Assert.Equal("Room Crown HO1 FF Wing4", kept.RoomOptions[0].Label);
            Assert.True(kept.RoomOptions.Count >= 3);
        }

        [Fact]
        public async Task FindTimes_DefaultsToOneHour_ExcludesBreak_AndSupportsOptionalAttendees()
        {
            // Busy everywhere except 11:30-14:30 on Monday 2030-01-07 (day 0 relative to date_from).
            // With 1h default and 12:30-13:30 break excluded, 12:00-13:00, 12:30-13:30, and 13:00-14:00 MUST NOT appear;
            // only 11:30-12:30 and 13:30-14:30 are valid!
            var busyMorning = (Slot(0, 0), Slot(0, 11, 30));
            var busyAfternoon = (Slot(0, 14, 30), Slot(0, 24));
            var me = Grid(busyMorning, busyAfternoon);
            var req = Grid(busyMorning, busyAfternoon);
            var optBusyAt1130 = Grid(busyMorning, (Slot(0, 11, 30), Slot(0, 12, 30)), busyAfternoon);

            var calendar = new Calendar
            {
                FreeBusy = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    ["me"] = me,
                    ["req@example.com"] = req,
                    ["cc@example.com"] = optBusyAt1130,
                }
            };

            // 1) Without checking optional availability: both 11:30-12:30 and 13:30-14:30 are returned (60 min, break skipped).
            var resSkipOpt = JObject.Parse(await new FindMeetingTimesTool().ExecuteAsync(
                "{\"attendees\":[\"req@example.com\"],\"optional_attendees\":[\"cc@example.com\"],\"check_optional_availability\":false,\"date_from\":\"2030-01-07T09:00\",\"date_to\":\"2030-01-07T17:00\"}",
                calendar, CancellationToken.None));
            Assert.Equal(60, (int)resSkipOpt["duration_minutes"]);
            Assert.Equal("12:30-13:30", (string)resSkipOpt["excluded_break"]);
            var skipSlots = resSkipOpt["slots"].Select(s => (string)s["start"] + "->" + (string)s["end"]).ToArray();
            Assert.Equal(new[] { "2030-01-07T11:30->2030-01-07T12:30", "2030-01-07T13:30->2030-01-07T14:30" }, skipSlots);

            // 2) With check_optional_availability=true: 11:30-12:30 is busy for cc@example.com, so only 13:30-14:30 is returned!
            var resCheckOpt = JObject.Parse(await new FindMeetingTimesTool().ExecuteAsync(
                "{\"attendees\":[\"req@example.com\"],\"optional_attendees\":[\"cc@example.com\"],\"check_optional_availability\":true,\"date_from\":\"2030-01-07T09:00\",\"date_to\":\"2030-01-07T17:00\"}",
                calendar, CancellationToken.None));
            var checkSlots = resCheckOpt["slots"].Select(s => (string)s["start"] + "->" + (string)s["end"]).ToArray();
            Assert.Equal(new[] { "2030-01-07T13:30->2030-01-07T14:30" }, checkSlots);
        }

        [Fact]
        public async Task ProposeMeeting_KeepsOptionalAttendees_SeparateFromRequired()
        {
            var args = "{\"subject\":\"Project Sync\",\"attendees\":[\"req@example.com\"],\"optional_attendees\":[\"cc1@example.com\",\"req@example.com\",\"cc2@example.com\"]," +
                       "\"slots\":[{\"start\":\"2026-11-18T10:00\",\"end\":\"2026-11-18T11:00\"}]}";
            var result = await new ProposeMeetingTool().ExecuteAsync(args, null, CancellationToken.None);
            var kept = MeetingProposal.FromResult(result);

            Assert.Equal(new[] { "req@example.com" }, kept.Attendees);
            Assert.Equal(new[] { "cc1@example.com", "cc2@example.com" }, kept.OptionalAttendees);
        }

        private sealed class RoomAwareCalendar : IOutlookSurface, IPeopleSurface, IOrgSurface
        {
            public string PreferredBuilding;
            public IReadOnlyList<RoomInfo> Rooms = new RoomInfo[0];
            public IReadOnlyList<PersonMatch> ResolvePeople(IReadOnlyList<string> names) => new PersonMatch[0];
            public IReadOnlyList<RoomInfo> FindRooms(DateTime start, DateTime end, string nameContains, int max) => Rooms;
            public OrgContextInfo GetOrgContext() => new OrgContextInfo { PreferredBuilding = PreferredBuilding };
            public ComposeStateResult GetCurrentComposeState(bool includeFullBody) => null;
            public IReadOnlyList<FolderResult> ListFolders() => null;
            public SearchResult SearchMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken)) => null;
            public MessageDetail ReadMessage(string messageId, bool includeFullBody) => null;
            public IReadOnlyList<MessageDetail> ReadMessages(string[] ids, bool includeBody, int maxItems, CancellationToken ct = default(CancellationToken)) => null;
            public int CountMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken)) => 0;
            public IReadOnlyList<AggregationBucket> AggregateMessages(AggregateMessagesArgs args, CancellationToken ct = default(CancellationToken)) => null;
            public IReadOnlyList<ThreadSummary> ListRecentThreadsWith(string recipientEmail, int maxThreads) => null;
            public FileSavedResult ExportExcel(ExportExcelArgs args, CancellationToken ct = default(CancellationToken)) => null;
            public FileSavedResult ExportPdf(ExportPdfArgs args, CancellationToken ct = default(CancellationToken)) => null;
            public CreatedDraft CreateDraft(CreateDraftArgs args) => null;
            public CurrentSelectionResult GetCurrentSelection(bool includeFullBodies, int maxItems) => null;
            public bool MarkAsRead(string messageId, bool read) => true;
            public bool FlagMessage(string messageId, string flag) => true;
            public bool SetCategory(string messageId, string category) => true;
        }

        [Fact]
        public void TheMeetingWindow_OpensOnlyFromTheHostsProposal_AndSendsNothing()
        {
            var surface = File.ReadAllText(RepoFiles.Find("VSTO2", "JameelCopilot", "Services", "Tools", "LiveOutlookSurface.cs"));
            var method = surface.Substring(surface.IndexOf("public bool OpenMeetingRequest(", StringComparison.Ordinal));
            method = method.Substring(0, method.IndexOf("/// <summary>The mailbox owner's name", StringComparison.Ordinal));

            Assert.Contains("meeting.Display(false);", method);
            foreach (var verb in new[] { ".Send(", ".Save(", ".Delete(" }) Assert.DoesNotContain(verb, method);
            var bridge = File.ReadAllText(RepoFiles.Find("VSTO2", "JameelCopilot", "TaskPane", "Chat", "WindowsBridge.cs"));
            Assert.Contains("_meetings.TryGetValue(callId, out var proposal)", bridge);
            Assert.Contains("MeetingProposal.FromResult(resultJson)", bridge);
            foreach (var controller in new[] { "ChatController.cs", "InboxCopilotController.cs" })
            {
                var dir = controller.StartsWith("Chat") ? "Chat" : "InboxCopilot";
                var source = RepoFiles.ReadWithParts("VSTO2", "JameelCopilot", "TaskPane", dir, controller);
                Assert.Contains("_windows.Handle(type, payload)", source);
                Assert.Contains("_windows.Offered(callId, name, ok, resultJson)", source);
                Assert.DoesNotContain("OpenMeetingRequest(", source);   // only the bridge opens it, from a kept proposal
            }
        }

        [Fact]
        public async Task ProposeMeeting_FiltersOutHallucinatedBusySlots_AndUnescapesLiteralNewlinesInAgenda()
        {
            // Thursday 2026-11-19: "me" is busy 11:30-12:00 (slot 23 = '2').
            // Model proposes 10:00-11:00, 11:00-12:00 (conflicts with 11:30-12:00!), and 13:30-14:30.
            var meChars = Enumerable.Repeat('0', 48).ToArray();
            meChars[23] = '2';   // 11:30-12:00 busy ('1:1 Moe AlGhamdi')
            var calendar = new Calendar
            {
                FreeBusy = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    ["me"] = new string(meChars),
                    ["otaibiatm@example.com"] = new string('0', 48),
                }
            };

            var args = "{\"subject\":\"Hosting and Deployment\",\"attendees\":[\"otaibiatm@example.com\"]," +
                       "\"agenda\":\"Goal: Review\\n\\nKey points:\\n- Item 1\"," +
                       "\"slots\":[" +
                       "{\"start\":\"2026-11-19T10:00\",\"end\":\"2026-11-19T11:00\"}," +
                       "{\"start\":\"2026-11-19T11:00\",\"end\":\"2026-11-19T12:00\"}," +
                       "{\"start\":\"2026-11-19T13:30\",\"end\":\"2026-11-19T14:30\"}" +
                       "]}";

            var result = await new ProposeMeetingTool().ExecuteAsync(args, calendar, CancellationToken.None);
            var json = JObject.Parse(result);

            var returnedStarts = json["slots"].Select(s => (string)s["start"]).ToArray();
            Assert.Equal(new[] { "2026-11-19T10:00", "2026-11-19T13:30" }, returnedStarts);
            Assert.DoesNotContain("\\n", (string)json["agenda"]);
            Assert.Contains("Goal: Review\n\nKey points:\n- Item 1", (string)json["agenda"]);
        }

        // -- the period asked for ---------------------------------------------

        // "Today" after working hours, or on the weekend, is the next working day: Friday and Saturday have none.
        [Theory]
        [InlineData(3, 17, 4)]   // Wednesday 17:00 -> Thursday
        [InlineData(4, 17, 7)]   // Thursday 17:00 -> Sunday
        [InlineData(5, 10, 7)]   // Friday -> Sunday
        [InlineData(6, 10, 7)]   // Saturday -> Sunday
        public void Today_AfterHoursOrOnTheWeekend_IsTheNextWorkingDay(int day, int hour, int expectedDay)
        {
            MeetingTimes.ResolvePeriodRange("today", "", Sunday.AddDays(day).AddHours(hour), out var from, out var to);

            Assert.Equal(Sunday.AddDays(expectedDay).AddHours(8), from);
            Assert.Equal(Sunday.AddDays(expectedDay).AddHours(18), to);
        }

        // 16:10 with an hour's meeting: the day ends at 17:00, so nothing fits today.
        [Fact]
        public void Today_WithNoRoomLeftForTheMeeting_IsTheNextWorkingDay()
        {
            MeetingTimes.ResolvePeriodRange("today", "", Sunday.AddHours(16).AddMinutes(10), out var from, out _, 60);

            Assert.Equal(Sunday.AddDays(1).AddHours(8), from);
        }

        [Fact]
        public void Today_InWorkingHours_IsTheRestOfToday()
        {
            var now = Sunday.AddHours(10);

            MeetingTimes.ResolvePeriodRange("today", "", now, out var from, out var to);

            Assert.Equal(now, from);
            Assert.Equal(Sunday.AddHours(18), to);
        }

        private static Calendar EveryoneFree() => new Calendar
        {
            FreeBusy = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { ["me"] = Grid(), ["req@example.com"] = Grid() },
        };

        private static async Task<JObject> FindTimes(IOutlookSurface surface, string extra = "", string to = "2030-01-07T17:00") =>
            JObject.Parse(await new FindMeetingTimesTool().ExecuteAsync(
                "{\"attendees\":[\"req@example.com\"],\"date_from\":\"2030-01-07T09:00\",\"date_to\":\"" + to + "\"" + extra + "}", surface, CancellationToken.None));

        // No time is proposed past the end the user asked for; a date alone means the whole of that day.
        [Fact]
        public async Task FindTimes_ProposesNothingPastTheEndAsked()
        {
            var untilNoon = await FindTimes(EveryoneFree(), to: "2030-01-07T12:00");

            Assert.NotEmpty(untilNoon["slots"]);
            Assert.All(untilNoon["slots"], s => Assert.True(string.CompareOrdinal((string)s["end"], "2030-01-07T12:00") <= 0, (string)s["end"]));

            var wholeNextDay = await FindTimes(EveryoneFree(), to: "2030-01-08");

            Assert.Contains(wholeNextDay["slots"], s => ((string)s["start"]).StartsWith("2030-01-08"));

            // The same day as a date alone is that whole day, not an end before the start.
            Assert.NotEmpty((await FindTimes(EveryoneFree(), to: "2030-01-07"))["slots"]);
        }

        // -- what the times were checked against -------------------------------

        // A time that is free only because a tentative invitation was not counted says so.
        [Fact]
        public async Task FindTimes_SaysWhenItCountedTentativeAsFree()
        {
            var tentative = new Calendar
            {
                FreeBusy = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { ["me"] = Grid(), ["req@example.com"] = new string('1', 48 * 14) },
            };

            var loose = await FindTimes(tentative);
            var strict = await FindTimes(EveryoneFree());

            Assert.NotEmpty(loose["slots"]);
            Assert.True((bool)loose["tentative_ignored"]);
            Assert.Null(strict["tentative_ignored"]);
        }

        // Without the user's own calendar the times are not checked against it: the result says so.
        [Fact]
        public async Task FindTimes_SaysWhenTheUsersOwnCalendarWasNotRead()
        {
            var withoutMine = new Calendar
            {
                FreeBusy = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { ["req@example.com"] = Grid() },
            };

            Assert.True((bool)(await FindTimes(withoutMine))["own_calendar_not_read"]);
            Assert.Null((await FindTimes(EveryoneFree()))["own_calendar_not_read"]);
        }

        private sealed class CalendarWithRooms : Calendar, IPeopleSurface
        {
            public Func<DateTime, IReadOnlyList<RoomInfo>> RoomsAt = _ => new RoomInfo[0];
            public IReadOnlyList<PersonMatch> ResolvePeople(IReadOnlyList<string> names) => new PersonMatch[0];
            public IReadOnlyList<RoomInfo> FindRooms(DateTime start, DateTime end, string nameContains, int max) => RoomsAt(start);
        }

        private static readonly RoomInfo Ho1Room = new RoomInfo { Name = "HO1 Crown", Email = "crown@example.com", Free = true };
        private static readonly RoomInfo Ho2Room = new RoomInfo { Name = "HO2 Falcon", Email = "falcon@example.com", Free = true };
        private static readonly RoomInfo Ho1Busy = new RoomInfo { Name = "HO1 Crown", Email = "crown@example.com", Free = false };
        private static readonly RoomInfo Ho1NotRead = new RoomInfo { Name = "HO1 Crown", Email = "crown@example.com", Free = null };

        private static CalendarWithRooms FreeWithRooms(Func<DateTime, IReadOnlyList<RoomInfo>> roomsAt) => new CalendarWithRooms
        {
            FreeBusy = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { ["me"] = Grid(), ["req@example.com"] = Grid() },
            RoomsAt = roomsAt,
        };

        // No room free in the building asked for: the earliest times still come, with the rooms that are free, and the result says so.
        [Fact]
        public async Task FindTimes_WithNoRoomFreeInTheBuilding_KeepsTheEarliestTimes_AndSaysSo()
        {
            var result = await FindTimes(FreeWithRooms(_ => new[] { Ho2Room, Ho1Busy }), ",\"required_room_building\":\"HO1\"");

            var starts = result["slots"].Select(s => (string)s["start"]).ToList();
            Assert.True(starts.Count >= 3, string.Join(",", starts));
            Assert.Equal("2030-01-07T09:00", starts[0]);
            Assert.Equal("HO1", (string)result["no_free_room_in_building"]);
            Assert.Equal("falcon@example.com", (string)result["slots"][0]["free_rooms"][0]["email"]);
        }

        // A room whose calendar could not be read is not a busy one: the result says the rooms were not read, not that none is free.
        [Fact]
        public async Task FindTimes_WithTheBuildingsRoomsNotRead_SaysThat_NotThatNoneIsFree()
        {
            var result = await FindTimes(FreeWithRooms(_ => new[] { Ho2Room, Ho1NotRead }), ",\"required_room_building\":\"HO1\"");

            Assert.Equal("HO1", (string)result["room_calendars_not_read"]);
            Assert.Null(result["no_free_room_in_building"]);
            Assert.NotEmpty(result["slots"]);
        }

        [Fact]
        public async Task FindTimes_WithARoomFreeInTheBuildingAtSomeTimes_GivesOnlyThose()
        {
            var result = await FindTimes(FreeWithRooms(start => start.Hour == 11 ? new[] { Ho2Room, Ho1Room } : new[] { Ho2Room }), ",\"required_room_building\":\"HO1\"");

            Assert.Equal(new[] { "2030-01-07T11:00" }, result["slots"].Select(s => (string)s["start"]));
            Assert.Equal(new[] { "crown@example.com" }, result["slots"][0]["free_rooms"].Select(r => (string)r["email"]));
            Assert.Null(result["no_free_room_in_building"]);
        }

        // -- a proposal's times are checked, one time too -----------------------

        private static async Task<JObject> Propose(Calendar calendar, params string[] starts) =>
            JObject.Parse(await new ProposeMeetingTool().ExecuteAsync(
                "{\"subject\":\"Sync\",\"attendees\":[\"req@example.com\"],\"agenda\":\"Goal\",\"slots\":["
                + string.Join(",", starts.Select(s => "{\"start\":\"2030-01-07T" + s + "\",\"end\":\"2030-01-07T" + s.Substring(0, 2) + ":59\"}")) + "]}",
                calendar, CancellationToken.None));

        private static Calendar BusyAtTen(string who) => new Calendar
        {
            FreeBusy = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                ["me"] = who == "me" ? Grid((Slot(0, 10), Slot(0, 11))) : Grid(),
                ["req@example.com"] = who == "req" ? Grid((Slot(0, 10), Slot(0, 11))) : Grid(),
            },
        };

        // The only time proposed is busy for someone: it is shown, and the result names who, so the user is told.
        [Theory]
        [InlineData("req", "req@example.com")]
        [InlineData("me", "you")]
        public async Task ProposeMeeting_ChecksASingleTime_AndNamesWhoIsBusy(string busy, string named)
        {
            var result = await Propose(BusyAtTen(busy), "10:00");

            Assert.Equal(new[] { named }, result["slots"][0]["busy_attendees"].Select(b => (string)b));
            Assert.Contains("busy", (string)result["status"]);
        }

        // A calendar that could not be read is not a free one: the proposal names it.
        [Fact]
        public async Task ProposeMeeting_NamesTheCalendarsItCouldNotRead()
        {
            var onlyMine = new Calendar { FreeBusy = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { ["me"] = Grid() } };

            var result = await Propose(onlyMine, "10:00");

            Assert.Equal(new[] { "req@example.com" }, result["calendars_not_read"].Select(c => (string)c));
            Assert.Contains("could not be read", (string)result["status"]);
            Assert.Null((await Propose(BusyAtTen("req"), "11:00"))["calendars_not_read"]);
        }

        // A time free for everyone that runs over the break is still a free time: nobody is called busy.
        [Fact]
        public async Task ProposeMeeting_AFreeTimeOverTheBreak_IsNotNobodyFree()
        {
            var result = await Propose(BusyAtTen("req"), "12:00", "10:00");

            Assert.Equal(new[] { "2030-01-07T12:00" }, result["slots"].Select(s => (string)s["start"]));
            Assert.DoesNotContain("busy", (string)result["status"]);
        }

        [Fact]
        public async Task ProposeMeeting_WithAFreeTime_DropsTheBusyOnes_AndNamesNobody()
        {
            var result = await Propose(BusyAtTen("req"), "10:00", "11:00");

            Assert.Equal(new[] { "2030-01-07T11:00" }, result["slots"].Select(s => (string)s["start"]));
            Assert.Null(result["slots"][0]["busy_attendees"]);
            Assert.DoesNotContain("busy", (string)result["status"]);
            Assert.Equal(new[] { "you", "req@example.com" }, result["calendars_verified"].Select(x => (string)x));
        }

        [Fact]
        public async Task ProposeMeeting_RespectsOwnTentativeMeetingsByDefault_InsteadOfIgnoringThem()
        {
            // Mirrors the real mailbox bug: 11 out of 14 meetings on the user's calendar have BusyStatus=1 ('1' Tentative).
            // By default (ignore_tentative=false), ProposeMeeting MUST NOT treat a '1' slot on "me" as free when a truly free '0' slot exists!
            var myChars = Enumerable.Repeat('0', 48 * 7).ToArray();
            myChars[Slot(0, 9)] = '1';
            myChars[Slot(0, 9, 30)] = '1';   // 09:00-10:00 Tentative ('IT Morning Briefing')
            var cal = new Calendar
            {
                FreeBusy = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                {
                    ["me"] = new string(myChars),
                    ["req@example.com"] = Grid(),
                },
            };

            var result = await Propose(cal, "09:00", "10:00");

            Assert.Equal(new[] { "2030-01-07T10:00" }, result["slots"].Select(s => (string)s["start"]));
            Assert.Null(result["tentative_ignored"]);
        }
    }
}
