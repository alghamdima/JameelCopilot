using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace JameelCopilot.Services.Tools
{
    public sealed class CalendarEvent
    {
        public string Subject { get; set; }
        public DateTime Start { get; set; }
        public DateTime End { get; set; }
        public string Location { get; set; }
        public string Organizer { get; set; }
        public string Attendees { get; set; }
        public bool AllDay { get; set; }
        /// <summary>"free", "tentative", "busy", "out_of_office" or "elsewhere".</summary>
        public string ShowAs { get; set; }
    }

    /// <summary>The calendar, for the surfaces that have one (the tests' fakes need not).</summary>
    public interface ICalendarSurface
    {
        IReadOnlyList<CalendarEvent> ListCalendarEvents(DateTime from, DateTime to, int max);

        /// <summary>
        /// Free/busy of each person from <paramref name="day"/> at midnight, one
        /// character per 30 minutes ('0' free); null for someone whose calendar
        /// cannot be read. The user is under the key "me".
        /// </summary>
        IDictionary<string, string> GetFreeBusy(IEnumerable<string> people, DateTime day);
    }

    /// <summary>Common free times in free/busy strings. Pure, so it is tested alone.</summary>
    internal static class MeetingTimes
    {
        public const int SlotMinutes = 30;

        public static List<Tuple<DateTime, DateTime>> Find(
            IEnumerable<string> freeBusy, DateTime gridStart, DateTime from, DateTime to, int durationMinutes,
            TimeSpan dayStart, TimeSpan dayEnd, ISet<DayOfWeek> workDays, int max = 8, int perDay = 3,
            Func<DateTime, DateTime, bool> skipSlot = null, bool ignoreTentative = false)
        {
            var grids = freeBusy.Where(f => f != null).ToList();
            var need = Math.Max(1, (durationMinutes + SlotMinutes - 1) / SlotMinutes);
            var until = to.TimeOfDay == TimeSpan.Zero ? to.Date.AddDays(1) : to;   // a date alone is the whole of that day
            var found = new List<Tuple<DateTime, DateTime>>();
            for (var day = from.Date; day <= to.Date && found.Count < max; day = day.AddDays(1))
            {
                if (!workDays.Contains(day.DayOfWeek)) continue;
                var today = 0;
                for (var start = day + dayStart; start.AddMinutes(need * SlotMinutes) <= day + dayEnd && found.Count < max && today < perDay;
                     start = start.AddMinutes(SlotMinutes))
                {
                    if (start < from) continue;
                    var end = start.AddMinutes(durationMinutes);
                    if (end > until) break;   // nothing past the end asked for
                    if (skipSlot != null && skipSlot(start, end)) continue;
                    var first = (int)((start - gridStart).TotalMinutes / SlotMinutes);
                    if (first < 0) continue;
                    var free = grids.All(g => first + need <= g.Length && g.Substring(first, need).All(c => IsFreeChar(c, ignoreTentative)));
                    if (!free) continue;
                    found.Add(Tuple.Create(start, end));
                    today++;
                    start = start.AddMinutes(need * SlotMinutes - SlotMinutes);   // the next proposal starts after this one ends
                }
            }
            return found;
        }

        /// <summary>Whether the whole time is free in a free/busy string; null when the string does not cover it.</summary>
        public static bool? IsFree(string freeBusy, DateTime gridStart, DateTime start, DateTime end, bool ignoreTentative = false)
        {
            if (string.IsNullOrEmpty(freeBusy) || end <= start) return null;
            var first = (int)Math.Floor((start - gridStart).TotalMinutes / SlotMinutes);
            var last = (int)Math.Ceiling((end - gridStart).TotalMinutes / SlotMinutes);   // the first slot after the time
            if (first < 0 || last > freeBusy.Length) return null;
            return freeBusy.Substring(first, last - first).All(c => IsFreeChar(c, ignoreTentative));
        }

        internal static bool IsFreeChar(char c, bool ignoreTentative)
        {
            return c == '0' || (ignoreTentative && c == '1');
        }

        /// <summary>
        /// A free/busy string from calendar items, as Recipient.FreeBusy writes it: one character per slot from
        /// <paramref name="day"/> at midnight for <paramref name="days"/> days. Where items overlap the busier one wins.
        /// </summary>
        public static string GridFrom(IEnumerable<CalendarEvent> events, DateTime day, int days)
        {
            var grid = Enumerable.Repeat('0', days * 24 * 60 / SlotMinutes).ToArray();
            foreach (var e in events ?? Enumerable.Empty<CalendarEvent>())
            {
                var mark = e == null ? '0' : FreeBusyChar(e.ShowAs);
                if (mark == '0') continue;
                var first = Math.Max(0, (int)Math.Floor((e.Start - day.Date).TotalMinutes / SlotMinutes));
                var last = Math.Min(grid.Length, (int)Math.Ceiling((e.End - day.Date).TotalMinutes / SlotMinutes));
                for (var i = first; i < last; i++) if (mark > grid[i]) grid[i] = mark;
            }
            return new string(grid);
        }

        private static char FreeBusyChar(string showAs)
        {
            switch (showAs)
            {
                case "tentative": return '1';
                case "busy": return '2';
                case "out_of_office": return '3';
                case "elsewhere": return '4';
                default: return '0';
            }
        }

        /// <summary>Resolves "today", "this_week", "next_week", or an explicit YYYY-MM-DD date into [from, to].</summary>
        public static void ResolvePeriodRange(string period, string customDate, DateTime now, out DateTime from, out DateTime to, int durationMinutes = SlotMinutes)
        {
            var today = now.Date;
            var p = (period ?? "this_week").Trim().ToLowerInvariant();
            if (p == "today")
            {
                // With no time left today for a meeting of this length (the day ends at 17:00), or on a day off,
                // "today" is the next working day (sun-thu).
                var workDays = WorkDays(null);
                var day = today;
                var firstStart = today.AddMinutes(Math.Ceiling(now.TimeOfDay.TotalMinutes / SlotMinutes) * SlotMinutes);
                if (firstStart.AddMinutes(durationMinutes) > today.AddHours(17) || !workDays.Contains(day.DayOfWeek))
                {
                    do { day = day.AddDays(1); } while (!workDays.Contains(day.DayOfWeek));
                    from = day.AddHours(8);
                }
                else
                {
                    from = now;
                }
                to = from.Date.AddHours(18);
                return;
            }
            if (p == "custom" && DateTime.TryParseExact((customDate ?? "").Trim(), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var picked))
            {
                from = picked.Date == today && now.TimeOfDay > new TimeSpan(8, 0, 0) ? now : picked.Date.AddHours(8);
                to = picked.Date.AddHours(18);
                return;
            }
            if (p == "next_week")
            {
                int daysUntilNextSunday = ((int)DayOfWeek.Sunday - (int)today.DayOfWeek + 7) % 7;
                if (daysUntilNextSunday == 0) daysUntilNextSunday = 7;
                var nextSun = today.AddDays(daysUntilNextSunday);
                from = nextSun.AddHours(8);
                to = nextSun.AddDays(4).AddHours(18);   // Sun..Thu of next week
                return;
            }
            // Default: "this_week" (remaining Sun..Thu of current week; if Thu after 16:00 or Fri/Sat, rolls into next week).
            int daysToThursday = (int)DayOfWeek.Thursday - (int)today.DayOfWeek;
            if (daysToThursday < 0 || (daysToThursday == 0 && now.TimeOfDay >= new TimeSpan(16, 0, 0)))
            {
                int daysUntilNextSunday = ((int)DayOfWeek.Sunday - (int)today.DayOfWeek + 7) % 7;
                if (daysUntilNextSunday == 0) daysUntilNextSunday = 7;
                var nextSun = today.AddDays(daysUntilNextSunday);
                from = nextSun.AddHours(8);
                to = nextSun.AddDays(4).AddHours(18);
                return;
            }
            from = now;
            to = today.AddDays(Math.Max(1, daysToThursday)).AddHours(18);
        }

        /// <summary>"sun-thu" (the default) or "mon-fri".</summary>
        public static ISet<DayOfWeek> WorkDays(string spec)
        {
            return string.Equals((spec ?? "").Trim(), "mon-fri", StringComparison.OrdinalIgnoreCase)
                ? new HashSet<DayOfWeek> { DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday }
                : new HashSet<DayOfWeek> { DayOfWeek.Sunday, DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday };
        }
    }

    internal static class CalendarArgs
    {
        public static DateTime? Date(JObject args, string name)
        {
            var token = args?[name];
            if (token == null) return null;
            if (token.Type == JTokenType.Date) return ((DateTime)token);
            return token.Type == JTokenType.String && DateTime.TryParse((string)token, CultureInfo.InvariantCulture,
                DateTimeStyles.AllowWhiteSpaces, out var date) ? date : (DateTime?)null;
        }

        public static TimeSpan Time(JObject args, string name, TimeSpan fallback)
        {
            var token = args?[name];
            return token != null && token.Type == JTokenType.String && TimeSpan.TryParseExact((string)token, @"hh\:mm", CultureInfo.InvariantCulture, out var time)
                ? time : fallback;
        }

        public static string Error(string message) =>
            new JObject(new JProperty("error", new JObject(new JProperty("code", "invalid_arguments"), new JProperty("message", message))))
                .ToString(Formatting.None);

        public static string Local(DateTime time) => time.ToString("yyyy-MM-dd'T'HH:mm", CultureInfo.InvariantCulture);
    }

    /// <summary>Tool: outlook_list_calendar_events. The user's meetings and appointments in a period.</summary>
    public sealed class ListCalendarEventsTool : IOutlookTool
    {
        public const string ToolName = "outlook_list_calendar_events";
        public string Name => ToolName;

        public Task<string> ExecuteAsync(string argsJson, IOutlookSurface surface, CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();
            var calendar = surface as ICalendarSurface;
            if (calendar == null) return Task.FromResult(CalendarArgs.Error("the calendar is not available here"));
            var args = ToolArgs.Parse(argsJson ?? "{}");
            var from = CalendarArgs.Date(args, "date_from") ?? DateTime.Today;
            var to = CalendarArgs.Date(args, "date_to") ?? from.Date.AddDays(1);
            if (to <= from) return Task.FromResult(CalendarArgs.Error("date_to must be after date_from"));
            if ((to - from).TotalDays > 31) to = from.AddDays(31);
            var max = Math.Max(1, Math.Min(50, args["max_results"]?.Type == JTokenType.Integer ? (int)args["max_results"] : 30));

            var events = calendar.ListCalendarEvents(from, to, max) ?? new CalendarEvent[0];
            return Task.FromResult(new JObject(
                new JProperty("events", new JArray(events.Select(e => new JObject(
                    new JProperty("subject", e.Subject ?? ""),
                    new JProperty("start", CalendarArgs.Local(e.Start)),
                    new JProperty("end", CalendarArgs.Local(e.End)),
                    new JProperty("all_day", e.AllDay),
                    new JProperty("location", e.Location ?? ""),
                    new JProperty("organizer", e.Organizer ?? ""),
                    new JProperty("attendees", e.Attendees ?? ""),
                    new JProperty("show_as", e.ShowAs ?? ""))))),
                new JProperty("time_zone", "local")).ToString(Formatting.None));
        }
    }

    /// <summary>Tool: outlook_find_meeting_times. Times the user and the people named are all free.</summary>
    public sealed class FindMeetingTimesTool : IOutlookTool
    {
        public const string ToolName = "outlook_find_meeting_times";
        public static readonly TimeSpan DefaultBreakStart = new TimeSpan(12, 30, 0);
        public static readonly TimeSpan DefaultBreakEnd = new TimeSpan(13, 30, 0);
        public string Name => ToolName;

        public Task<string> ExecuteAsync(string argsJson, IOutlookSurface surface, CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();
            var calendar = surface as ICalendarSurface;
            if (calendar == null) return Task.FromResult(CalendarArgs.Error("the calendar is not available here"));
            var args = ToolArgs.Parse(argsJson ?? "{}");
            var people = (args["attendees"] as JArray ?? new JArray()).Where(t => t.Type == JTokenType.String)
                .Select(t => ((string)t).Trim()).Where(s => s.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase).Take(20).ToList();
            var optionalPeople = (args["optional_attendees"] as JArray ?? new JArray()).Where(t => t.Type == JTokenType.String)
                .Select(t => ((string)t).Trim()).Where(s => s.Length > 0 && !people.Contains(s, StringComparer.OrdinalIgnoreCase))
                .Distinct(StringComparer.OrdinalIgnoreCase).Take(20).ToList();
            var directory = surface as IPeopleSurface;
            if (directory != null)
            {
                var unresolved = people.Concat(optionalPeople).Where(p => !p.Contains("@")).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                if (unresolved.Count > 0)
                {
                    var resolved = directory.ResolvePeople(unresolved) ?? new PersonMatch[0];
                    var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var m in resolved)
                    {
                        if (!string.IsNullOrEmpty(m?.Query) && !string.IsNullOrEmpty(m.Email))
                            map[m.Query] = m.Email;
                    }
                    people = people.Select(p => map.TryGetValue(p, out var em) ? em : p).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                    optionalPeople = optionalPeople.Select(p => map.TryGetValue(p, out var em) ? em : p).Where(s => !people.Contains(s, StringComparer.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                }
            }
            var checkOptional = args["check_optional_availability"]?.Type == JTokenType.Boolean && (bool)args["check_optional_availability"];
            var ignoreTentative = args["ignore_tentative"]?.Type == JTokenType.Boolean && (bool)args["ignore_tentative"];
            var requiredBuilding = StructuredAnswers.Field(args, "required_room_building", 40);
            var duration = args["duration_minutes"]?.Type == JTokenType.Integer ? (int)args["duration_minutes"] : 60;
            if (duration < 15 || duration > 480) return Task.FromResult(CalendarArgs.Error("duration_minutes must be 15 to 480"));
            var now = DateTime.Now;
            var from = CalendarArgs.Date(args, "date_from") ?? now;
            if (from < now) from = now;
            var to = CalendarArgs.Date(args, "date_to") ?? from.Date.AddDays(7);
            if ((to - from).TotalDays > 21) to = from.AddDays(21);
            if ((to.TimeOfDay == TimeSpan.Zero ? to.Date.AddDays(1) : to) <= from) return Task.FromResult(CalendarArgs.Error("date_to must be after date_from"));

            var queriedPeople = checkOptional ? people.Concat(optionalPeople).ToList() : people;
            var freeBusy = calendar.GetFreeBusy(queriedPeople, from.Date) ?? new Dictionary<string, string>();
            var unknown = queriedPeople.Where(p => !freeBusy.TryGetValue(p, out var fb) || fb == null).ToList();
            var dayStart = CalendarArgs.Time(args, "day_start", new TimeSpan(9, 0, 0));
            var dayEnd = CalendarArgs.Time(args, "day_end", new TimeSpan(17, 0, 0));
            var workDays = MeetingTimes.WorkDays((string)args["working_days"]);

            // Check required + me first; if checkOptional is true and everyone fits, prefer slots where optional attendees are also free.
            var requiredGrids = new List<string>();
            if (freeBusy.TryGetValue("me", out var myGrid) && myGrid != null) requiredGrids.Add(myGrid);
            foreach (var p in people)
            {
                if (freeBusy.TryGetValue(p, out var g) && g != null) requiredGrids.Add(g);
            }
            // Fallback for unit-test fakes that key FreeBusy differently.
            if (requiredGrids.Count == 0) requiredGrids = freeBusy.Values.Where(v => v != null).ToList();

            var allGrids = checkOptional ? freeBusy.Values.Where(v => v != null).ToList() : requiredGrids;
            var rawAll = MeetingTimes.Find(allGrids, from.Date, from, to, duration, dayStart, dayEnd, workDays, max: 24, perDay: 8, skipSlot: OverlapsBreak, ignoreTentative: ignoreTentative);
            if (rawAll.Count == 0 && checkOptional && optionalPeople.Count > 0)
            {
                rawAll = MeetingTimes.Find(requiredGrids, from.Date, from, to, duration, dayStart, dayEnd, workDays, max: 24, perDay: 8, skipSlot: OverlapsBreak, ignoreTentative: ignoreTentative);
            }
            if (rawAll.Count == 0)
            {
                rawAll = MeetingTimes.Find(requiredGrids, from.Date, from, to, duration,
                    new TimeSpan(8, 0, 0), new TimeSpan(17, 0, 0), workDays, max: 18, perDay: 6, skipSlot: OverlapsBreak, ignoreTentative: ignoreTentative);
            }
            var tentativeIgnored = false;
            if (rawAll.Count == 0 && !ignoreTentative)
            {
                // Nothing is free for everyone: try again counting tentative ('1') invitations as free, and say so in the result.
                rawAll = MeetingTimes.Find(requiredGrids, from.Date, from, to, duration, dayStart, dayEnd, workDays, max: 18, perDay: 6, skipSlot: OverlapsBreak, ignoreTentative: true);
                if (rawAll.Count > 0) tentativeIgnored = ignoreTentative = true;
            }

            var slots = rawAll
                .GroupBy(s => s.Item1.Date)
                .SelectMany(g => g.OrderBy(s => HasAdjacentBusy(allGrids, from.Date, s.Item1, s.Item2) ? 1 : 0).ThenBy(s => s.Item1).Take(4))
                .Take(12)
                .ToList();

            // Partial-availability fallback when 100% overlap has 0 slots.
            var conflictsBySlot = new Dictionary<int, List<string>>();
            if (slots.Count == 0 && people.Count > 1 && myGrid != null)
            {
                var mySlots = MeetingTimes.Find(new[] { myGrid }, from.Date, from, to, duration, dayStart, dayEnd, workDays, max: 24, perDay: 8, skipSlot: OverlapsBreak, ignoreTentative: ignoreTentative);
                var bestPartial = mySlots
                    .Select(s => new
                    {
                        Slot = s,
                        Busy = people.Where(p => freeBusy.TryGetValue(p, out var pg) && pg != null && MeetingTimes.IsFree(pg, from.Date, s.Item1, s.Item2, ignoreTentative) == false).ToList()
                    })
                    .Where(x => x.Busy.Count < people.Count)
                    .OrderBy(x => x.Busy.Count)
                    .ThenBy(x => x.Slot.Item1)
                    .Take(5)
                    .ToList();
                for (int idx = 0; idx < bestPartial.Count; idx++)
                {
                    slots.Add(bestPartial[idx].Slot);
                    conflictsBySlot[idx] = bestPartial[idx].Busy;
                }
            }

            var slotArray = new JArray();
            var book = surface as IPeopleSurface;
            var prefBuilding = !string.IsNullOrEmpty(requiredBuilding)
                ? requiredBuilding
                : ((surface as IOrgSurface)?.GetOrgContext()?.PreferredBuilding ?? "");
            // The free rooms of each time first (the first five times, or all of them when a building is asked for),
            // then which times to show: those with a room in that building; when none has one, the earliest times
            // as they are, and the result says the building has no free room.
            var buildingAsked = !string.IsNullOrEmpty(requiredBuilding);
            var freeRoomsOf = new Dictionary<int, List<RoomInfo>>();
            var withRoomInBuilding = new List<int>();
            bool buildingRoomBusy = false, buildingRoomNotRead = false;
            for (int i = 0; i < slots.Count && book != null && (i < 5 || buildingAsked); i++)
            {
                List<RoomInfo> Free(IEnumerable<RoomInfo> rooms) => rooms
                    .Where(r => r.Free == true)
                    .OrderBy(r => !string.IsNullOrEmpty(prefBuilding) && (r.Name ?? "").IndexOf(prefBuilding, StringComparison.OrdinalIgnoreCase) >= 0 ? 0 : 1)
                    .ToList();
                if (buildingAsked)
                {
                    // The building's rooms by name, so they are found past the first rooms of a long list.
                    var inBuilding = (book.FindRooms(slots[i].Item1, slots[i].Item2, requiredBuilding, FindRoomsTool.MaxRooms) ?? new RoomInfo[0])
                        .Where(r => (r.Name ?? "").IndexOf(requiredBuilding, StringComparison.OrdinalIgnoreCase) >= 0).ToList();
                    if (inBuilding.Any(r => r.Free == true))
                    {
                        freeRoomsOf[i] = Free(inBuilding);
                        withRoomInBuilding.Add(i);
                        continue;
                    }
                    buildingRoomBusy |= inBuilding.Any(r => r.Free == false);
                    buildingRoomNotRead |= inBuilding.Any(r => r.Free == null);
                }
                var all = book.FindRooms(slots[i].Item1, slots[i].Item2, "", FindRoomsTool.MaxRooms);
                if (all != null) freeRoomsOf[i] = Free(all);
            }
            // "No room free there" is said only when a room of the building was read as busy, never for a calendar that could not be read.
            var noRoomThere = buildingAsked && withRoomInBuilding.Count == 0;
            var noFreeRoomInBuilding = noRoomThere && buildingRoomBusy && !buildingRoomNotRead;
            var roomCalendarsNotRead = noRoomThere && buildingRoomNotRead;
            foreach (var i in withRoomInBuilding.Count > 0 ? withRoomInBuilding : Enumerable.Range(0, slots.Count).ToList())
            {
                var s = slots[i];
                freeRoomsOf.TryGetValue(i, out var verifiedFreeRooms);
                if (slotArray.Count >= 6) break;
                var slotObj = new JObject(
                    new JProperty("start", CalendarArgs.Local(s.Item1)),
                    new JProperty("end", CalendarArgs.Local(s.Item2)));
                if (conflictsBySlot.TryGetValue(i, out var busyList) && busyList.Count > 0)
                {
                    slotObj.Add("busy_attendees", new JArray(busyList.Cast<object>()));
                }
                if (checkOptional && optionalPeople.Count > 0)
                {
                    var optFree = optionalPeople.Where(p => freeBusy.TryGetValue(p, out var og) && og != null && MeetingTimes.IsFree(og, from.Date, s.Item1, s.Item2, ignoreTentative) == true).ToList();
                    var optBusy = optionalPeople.Where(p => freeBusy.TryGetValue(p, out var og) && og != null && MeetingTimes.IsFree(og, from.Date, s.Item1, s.Item2, ignoreTentative) == false).ToList();
                    slotObj.Add("optional_free", new JArray(optFree.Cast<object>()));
                    if (optBusy.Count > 0) slotObj.Add("optional_busy", new JArray(optBusy.Cast<object>()));
                }
                if (verifiedFreeRooms != null)
                {
                    var freeRoomObjs = verifiedFreeRooms
                        .Take(4)
                        .Select(r => new JObject(new JProperty("name", r.Name ?? ""), new JProperty("email", r.Email ?? "")))
                        .ToList();
                    slotObj.Add("free_rooms", new JArray(freeRoomObjs));
                }
                slotArray.Add(slotObj);
            }

            var outObj = new JObject(
                new JProperty("slots", slotArray),
                new JProperty("duration_minutes", duration),
                new JProperty("excluded_break", "12:30-13:30"),
                new JProperty("calendars_not_read", new JArray(unknown.Cast<object>())),
                new JProperty("time_zone", "local"));
            if (!string.IsNullOrEmpty(prefBuilding)) outObj.Add("preferred_building", prefBuilding);
            // What the times were not checked against, for the user to be told.
            if (tentativeIgnored) outObj.Add("tentative_ignored", true);
            if (myGrid == null) outObj.Add("own_calendar_not_read", true);
            if (noFreeRoomInBuilding) outObj.Add("no_free_room_in_building", requiredBuilding);
            if (roomCalendarsNotRead) outObj.Add("room_calendars_not_read", requiredBuilding);
            return Task.FromResult(outObj.ToString(Formatting.None));
        }

        public static bool OverlapsBreak(DateTime start, DateTime end)
        {
            if (end.Date != start.Date) return true;
            return start.TimeOfDay < DefaultBreakEnd && end.TimeOfDay > DefaultBreakStart;
        }

        private static bool HasAdjacentBusy(IReadOnlyList<string> grids, DateTime gridStart, DateTime start, DateTime end)
        {
            if (grids == null || grids.Count == 0) return false;
            var beforeIdx = (int)Math.Floor((start - gridStart).TotalMinutes / MeetingTimes.SlotMinutes) - 1;
            var afterIdx = (int)Math.Ceiling((end - gridStart).TotalMinutes / MeetingTimes.SlotMinutes);
            foreach (var g in grids)
            {
                if (string.IsNullOrEmpty(g)) continue;
                if (beforeIdx >= 0 && beforeIdx < g.Length && g[beforeIdx] != '0') return true;
                if (afterIdx >= 0 && afterIdx < g.Length && g[afterIdx] != '0') return true;
            }
            return false;
        }
    }

    public sealed class MeetingProposal
    {
        public string Subject { get; set; }
        public IReadOnlyList<string> Attendees { get; set; }
        public IReadOnlyList<string> OptionalAttendees { get; set; }
        public IReadOnlyList<Tuple<DateTime, DateTime>> Slots { get; set; }
        public string Agenda { get; set; }

        /// <summary>The meeting room's name or address, from outlook_find_rooms; "" for none.</summary>
        public string Room { get; set; }
        public IReadOnlyList<RoomOption> RoomOptions { get; set; }
        public IReadOnlyList<IReadOnlyList<string>> SlotFreeRoomValues { get; set; }

        public sealed class RoomOption
        {
            public string Label { get; set; }
            public string Value { get; set; }
            public IReadOnlyList<int> FreeSlots { get; set; }
        }

        /// <summary>The same proposal with another room; every other field is kept as it is.</summary>
        public MeetingProposal WithRoom(string room)
        {
            var copy = (MeetingProposal)MemberwiseClone();
            copy.Room = room;
            return copy;
        }

        /// <summary>A proposal from the tool's result, or null when it is not one.</summary>
        public static MeetingProposal FromResult(string resultJson)
        {
            try
            {
                var o = Prefs.StoredJson.Parse(resultJson ?? "");
                if ((string)o?["result_type"] != "meeting_proposal") return null;
                return Read(o);
            }
            catch (JsonException)
            {
                return null;
            }
        }

        internal static MeetingProposal Read(JObject o)
        {
            var slots = new List<Tuple<DateTime, DateTime>>();
            var slotFreeRoomVals = new List<IReadOnlyList<string>>();
            foreach (var s in (o["slots"] as JArray ?? new JArray()).OfType<JObject>())
            {
                var start = CalendarArgs.Date(s, "start");
                var end = CalendarArgs.Date(s, "end");
                if (start.HasValue && end.HasValue && end > start && (end.Value - start.Value).TotalHours <= 8 && slots.Count < 5)
                {
                    slots.Add(Tuple.Create(start.Value, end.Value));
                    var fr = (s["free_rooms"] as JArray ?? new JArray()).OfType<JObject>()
                        .Select(r => StructuredAnswers.Field(r, "email", 200))
                        .Where(v => v.Length > 0)
                        .ToList();
                    slotFreeRoomVals.Add(fr);
                }
            }
            var attendees = (o["attendees"] as JArray ?? new JArray()).Where(t => t.Type == JTokenType.String)
                .Select(t => StructuredAnswers.OneLine((string)t)).Where(s => s.Length > 0 && s.Length <= 200)
                .Distinct(StringComparer.OrdinalIgnoreCase).Take(30).ToList();
            var optionalAttendees = (o["optional_attendees"] as JArray ?? new JArray()).Where(t => t.Type == JTokenType.String)
                .Select(t => StructuredAnswers.OneLine((string)t))
                .Where(s => s.Length > 0 && s.Length <= 200 && !attendees.Contains(s, StringComparer.OrdinalIgnoreCase))
                .Distinct(StringComparer.OrdinalIgnoreCase).Take(30).ToList();
            var subject = StructuredAnswers.Field(o, "subject", 200);
            if (slots.Count == 0 || subject.Length == 0) return null;
            var agendaToken = o["agenda"];
            var agenda = agendaToken != null && agendaToken.Type == JTokenType.String ? (string)agendaToken : "";
            agenda = agenda.Replace("\\r\\n", "\n").Replace("\\n", "\n");
            var options = (o["room_options"] as JArray ?? new JArray()).OfType<JObject>()
                .Select(r => new RoomOption
                {
                    Label = StructuredAnswers.Field(r, "label", 160),
                    Value = StructuredAnswers.Field(r, "value", 200),
                    FreeSlots = (r["free_slots"] as JArray)?.Where(t => t.Type == JTokenType.Integer).Select(t => (int)t).ToList(),
                })
                .Where(r => r.Label.Length > 0 && r.Value.Length > 0)
                .Take(15)
                .ToList();
            return new MeetingProposal
            {
                Subject = subject, Attendees = attendees, OptionalAttendees = optionalAttendees,
                Slots = slots, Agenda = agenda.Length > 2000 ? agenda.Substring(0, 2000) : agenda,
                Room = StructuredAnswers.Field(o, "room", 200),
                RoomOptions = options,
                SlotFreeRoomValues = slotFreeRoomVals,
            };
        }
    }

    /// <summary>
    /// Tool: jc_propose_meeting. Shows the user a meeting to set up. It sends
    /// nothing: the user picks a time and Outlook's own meeting window opens.
    /// </summary>
    public sealed class ProposeMeetingTool : IOutlookTool
    {
        public const string ToolName = "jc_propose_meeting";
        public string Name => ToolName;

        public Task<string> ExecuteAsync(string argsJson, IOutlookSurface surface, CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();
            var rawArgs = ToolArgs.Parse(argsJson ?? "{}");
            var proposal = MeetingProposal.Read(rawArgs);
            if (proposal == null) return Task.FromResult(CalendarArgs.Error("subject and one to five slots (start, end) are required"));
            var ignoreTentative = rawArgs["ignore_tentative"]?.Type == JTokenType.Boolean && (bool)rawArgs["ignore_tentative"];

            var roomDisplay = proposal.Room;
            var roomOptions = new JArray();
            var seenValues = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var book = surface as IPeopleSurface;
            var org = (surface as IOrgSurface)?.GetOrgContext();
            var prefBuilding = org?.PreferredBuilding ?? "";
            var selfEmail = org?.User?.Email ?? "";
            var reqAttendees = proposal.Attendees.Where(a => string.IsNullOrEmpty(selfEmail) || !string.Equals(a, selfEmail, StringComparison.OrdinalIgnoreCase)).ToList();
            var optAttendees = (proposal.OptionalAttendees ?? new string[0]).Where(a => string.IsNullOrEmpty(selfEmail) || !string.Equals(a, selfEmail, StringComparison.OrdinalIgnoreCase)).ToList();
            if (book != null)
            {
                var unresolved = reqAttendees.Concat(optAttendees).Where(p => !p.Contains("@")).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                if (unresolved.Count > 0)
                {
                    var resolved = book.ResolvePeople(unresolved) ?? new PersonMatch[0];
                    var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var m in resolved)
                    {
                        if (!string.IsNullOrEmpty(m?.Query) && !string.IsNullOrEmpty(m.Email))
                            map[m.Query] = m.Email;
                    }
                    reqAttendees = reqAttendees.Select(p => map.TryGetValue(p, out var em) ? em : p).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                    optAttendees = optAttendees.Select(p => map.TryGetValue(p, out var em) ? em : p).Where(s => !reqAttendees.Contains(s, StringComparer.OrdinalIgnoreCase)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                    proposal.Attendees = reqAttendees;
                    proposal.OptionalAttendees = optAttendees;
                }
            }

            // Every proposed time, one time too, is checked against the user's and the required attendees' calendars, so a
            // time the model made up never reaches the card as free. Times free for everyone are kept alone; when none is
            // (a partial overlap from outlook_find_meeting_times), the times stay and name who is busy.
            List<List<string>> busyAt = null;
            var notRead = new List<string>();
            var verifiedPeople = new List<string>();
            var tentativeRelaxed = false;
            var calendar = surface as ICalendarSurface;
            if (calendar != null && proposal.Slots.Count > 0)
            {
                var earliestDay = proposal.Slots.Min(s => s.Item1.Date);
                var fb = calendar.GetFreeBusy(reqAttendees, earliestDay);
                if (fb != null && fb.Count > 0)
                {
                    // A calendar that could not be read is not a free one: the result names it.
                    if (!fb.TryGetValue("me", out var own) || string.IsNullOrEmpty(own)) notRead.Add("you");
                    else verifiedPeople.Add("you");
                    foreach (var p in reqAttendees)
                    {
                        if (!fb.TryGetValue(p, out var grid) || string.IsNullOrEmpty(grid)) notRead.Add(p);
                        else verifiedPeople.Add(p);
                    }
                    List<string> Busy(Tuple<DateTime, DateTime> s, bool allowTentative)
                    {
                        var busy = new List<string>();
                        if (fb.TryGetValue("me", out var mine) && MeetingTimes.IsFree(mine, earliestDay, s.Item1, s.Item2, ignoreTentative: allowTentative) == false) busy.Add("you");
                        busy.AddRange(reqAttendees.Where(p => fb.TryGetValue(p, out var theirs) && MeetingTimes.IsFree(theirs, earliestDay, s.Item1, s.Item2, ignoreTentative: allowTentative) == false));
                        return busy;
                    }
                    var freeSlots = proposal.Slots.Where(s => Busy(s, ignoreTentative).Count == 0).ToList();
                    if (freeSlots.Count == 0 && !ignoreTentative)
                    {
                        var looseSlots = proposal.Slots.Where(s => Busy(s, allowTentative: true).Count == 0).ToList();
                        if (looseSlots.Count > 0)
                        {
                            freeSlots = looseSlots;
                            tentativeRelaxed = true;
                        }
                    }
                    var clearOfBreak = freeSlots.Where(s => !FindMeetingTimesTool.OverlapsBreak(s.Item1, s.Item2)).ToList();
                    if (clearOfBreak.Count > 0) proposal.Slots = clearOfBreak;
                    else if (freeSlots.Count > 0) proposal.Slots = freeSlots;   // free, though over the break
                    else busyAt = proposal.Slots.Select(s => Busy(s, ignoreTentative)).ToList();
                }
            }
            var someoneBusy = busyAt != null && busyAt.Any(b => b.Count > 0);

            var slotRoomsJson = new List<JArray>();
            if (book != null && proposal.Slots.Count > 0)
            {
                var perSlotSets = new List<IReadOnlyList<RoomInfo>>();
                foreach (var s in proposal.Slots)
                {
                    var rs = book.FindRooms(s.Item1, s.Item2, "", FindRoomsTool.MaxRooms) ?? new RoomInfo[0];
                    perSlotSets.Add(rs);
                    var freeInSlot = rs.Where(x => x.Free == true)
                        .OrderBy(x => !string.IsNullOrEmpty(prefBuilding) && (x.Name ?? "").IndexOf(prefBuilding, StringComparison.OrdinalIgnoreCase) >= 0 ? 0 : 1)
                        .Select(x => new JObject(new JProperty("name", x.Name ?? ""), new JProperty("email", !string.IsNullOrEmpty(x.Email) ? x.Email : (x.Name ?? ""))))
                        .ToList();
                    slotRoomsJson.Add(new JArray(freeInSlot));
                }
                if (perSlotSets.Count > 0)
                {
                    var firstRooms = perSlotSets[0];
                    var matched = firstRooms.FirstOrDefault(r =>
                        (r.Free == true) && (string.Equals(r.Email, proposal.Room, StringComparison.OrdinalIgnoreCase)
                        || string.Equals(r.Name, proposal.Room, StringComparison.OrdinalIgnoreCase)));
                    if (matched == null && !string.IsNullOrEmpty(proposal.Room) && proposal.Room.IndexOf("Teams", StringComparison.OrdinalIgnoreCase) < 0)
                    {
                        // If the model proposed a room that is NOT free on the primary slot, replace it with the first verified free room!
                        matched = firstRooms
                            .Where(r => r.Free == true)
                            .OrderBy(r => !string.IsNullOrEmpty(prefBuilding) && (r.Name ?? "").IndexOf(prefBuilding, StringComparison.OrdinalIgnoreCase) >= 0 ? 0 : 1)
                            .FirstOrDefault();
                        if (matched != null)
                        {
                            proposal.Room = !string.IsNullOrEmpty(matched.Email) ? matched.Email : matched.Name;
                        }
                    }
                    if (matched != null && !string.IsNullOrEmpty(matched.Name)) roomDisplay = matched.Name;

                    foreach (var r in firstRooms.OrderBy(x => !string.IsNullOrEmpty(prefBuilding) && (x.Name ?? "").IndexOf(prefBuilding, StringComparison.OrdinalIgnoreCase) >= 0 ? 0 : 1))
                    {
                        var val = !string.IsNullOrEmpty(r.Email) ? r.Email : r.Name;
                        if (string.IsNullOrEmpty(val) || string.IsNullOrEmpty(r.Name)) continue;
                        var freeSlotIndices = new List<int>();
                        for (int si = 0; si < perSlotSets.Count; si++)
                        {
                            if (perSlotSets[si].Any(x => string.Equals(!string.IsNullOrEmpty(x.Email) ? x.Email : x.Name, val, StringComparison.OrdinalIgnoreCase) && x.Free == true))
                            {
                                freeSlotIndices.Add(si);
                            }
                        }
                        if (freeSlotIndices.Count == 0) continue;
                        if (!seenValues.Add(val)) continue;
                        var freeAll = freeSlotIndices.Count == perSlotSets.Count;
                        var label = freeAll || perSlotSets.Count == 1 ? r.Name : (r.Name + " (slots " + string.Join(",", freeSlotIndices.Select(idx => idx + 1)) + ")");
                        roomOptions.Add(new JObject(
                            new JProperty("label", label),
                            new JProperty("value", val),
                            new JProperty("free_slots", new JArray(freeSlotIndices.Cast<object>()))));
                    }
                }
            }
            if (book != null)
            {
                if (seenValues.Add("Microsoft Teams Meeting"))
                {
                    roomOptions.Add(new JObject(new JProperty("label", "Microsoft Teams Meeting"), new JProperty("value", "Microsoft Teams Meeting")));
                }
            }

            var result = new JObject(
                new JProperty("result_type", "meeting_proposal"),
                new JProperty("subject", proposal.Subject),
                new JProperty("attendees", new JArray(reqAttendees.Cast<object>())),
                new JProperty("slots", new JArray(proposal.Slots.Select((s, idx) =>
                {
                    var sj = new JObject(
                        new JProperty("start", CalendarArgs.Local(s.Item1)),
                        new JProperty("end", CalendarArgs.Local(s.Item2)));
                    if (idx < slotRoomsJson.Count && slotRoomsJson[idx].Count > 0)
                    {
                        sj.Add("free_rooms", slotRoomsJson[idx]);
                    }
                    if (busyAt != null && busyAt[idx].Count > 0) sj.Add("busy_attendees", new JArray(busyAt[idx].Cast<object>()));
                    return sj;
                }))),
                new JProperty("agenda", proposal.Agenda),
                new JProperty("room", proposal.Room),
                new JProperty("status", "Shown to the user, who picks a time to open the meeting request. Nothing is sent: say that you proposed it."
                    + (someoneBusy ? " No time is free for everyone: tell the user who is busy at each time (busy_attendees)." : "")
                    + (tentativeRelaxed ? " Only slots overlapping tentative invitations were free (tentative_ignored): tell the user." : "")
                    + (notRead.Count > 0 ? " Some calendars could not be read (calendars_not_read): tell the user these times were not checked against them." : "")));
            if (verifiedPeople.Count > 0) result.Add("calendars_verified", new JArray(verifiedPeople.Cast<object>()));
            if (tentativeRelaxed) result.Add("tentative_ignored", true);
            if (notRead.Count > 0) result.Add("calendars_not_read", new JArray(notRead.Cast<object>()));
            if (optAttendees.Count > 0)
            {
                result.Add("optional_attendees", new JArray(optAttendees.Cast<object>()));
            }
            if (!string.IsNullOrEmpty(roomDisplay) && roomDisplay != proposal.Room)
            {
                result.Add("room_display", roomDisplay);
            }
            if (roomOptions.Count > 0)
            {
                result.Add("room_options", roomOptions);
            }
            return Task.FromResult(result.ToString(Formatting.None));
        }
    }
}
