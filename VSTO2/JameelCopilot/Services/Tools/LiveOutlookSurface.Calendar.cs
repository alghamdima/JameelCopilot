using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace JameelCopilot.Services.Tools
{
    // The calendar: events, free/busy and its cache, and the Teams link of a new meeting.
    public sealed partial class LiveOutlookSurface
    {
        // -- the calendar --------------------------------------------------------

        /// <summary>
        /// The user's meetings and appointments that overlap the period, in order.
        /// Dates go into Outlook only in the invariant form the mail search uses,
        /// with a day's margin that the exact check here then removes; repeating
        /// meetings are expanded from their pattern, day by day, so no locale
        /// date string is needed for them.
        /// </summary>
        public IReadOnlyList<CalendarEvent> ListCalendarEvents(DateTime from, DateTime to, int max) =>
            Run(() =>
            {
                var found = new List<CalendarEvent>();
                var folder = _application.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderCalendar);
                var items = folder.Items;

                var single = items.Restrict("@SQL=\"urn:schemas:calendar:dtstart\" < '" +
                    to.AddDays(1).ToString("M/d/yyyy h:mm:ss tt", CultureInfo.InvariantCulture) + "' AND \"urn:schemas:calendar:dtend\" > '" +
                    from.AddDays(-1).ToString("M/d/yyyy h:mm:ss tt", CultureInfo.InvariantCulture) + "'");
                foreach (var item in single)
                {
                    if (item is Outlook.AppointmentItem a && !a.IsRecurring && a.Start < to && a.End > from) found.Add(ToEvent(a));
                    if (found.Count >= 200) break;
                }

                foreach (var item in items.Restrict("[IsRecurring] = True"))
                {
                    if (!(item is Outlook.AppointmentItem master)) continue;
                    Outlook.RecurrencePattern pattern;
                    try { pattern = master.GetRecurrencePattern(); }
                    catch (COMException) { continue; }
                    if (pattern.PatternEndDate.Date < from.Date.AddDays(-1) || pattern.PatternStartDate.Date > to.Date) continue;
                    var seen = new HashSet<DateTime>();
                    // From the day before: an occurrence that starts the evening before can run into the period.
                    for (var day = from.Date.AddDays(-1); day <= to.Date; day = day.AddDays(1))
                    {
                        try
                        {
                            var occurrence = pattern.GetOccurrence(day + master.Start.TimeOfDay);
                            if (occurrence != null && occurrence.Start < to && occurrence.End > from && seen.Add(occurrence.Start)) found.Add(ToEvent(occurrence));
                        }
                        catch (COMException) { /* no occurrence that day */ }
                    }
                    // An occurrence moved to another time or day is one of the pattern's exceptions; the
                    // pattern's own day and time do not find it. Only exceptions whose original date is
                    // within a month of the period are opened: a long series keeps years of them.
                    try
                    {
                        foreach (Outlook.Exception exception in pattern.Exceptions)
                        {
                            try
                            {
                                if (exception.Deleted) continue;
                                var original = exception.OriginalDate;
                                if (original < from.Date.AddDays(-31) || original > to.Date.AddDays(31)) continue;
                                var moved = exception.AppointmentItem;
                                if (moved != null && moved.Start < to && moved.End > from && seen.Add(moved.Start)) found.Add(ToEvent(moved));
                            }
                            catch (COMException) { /* one damaged exception does not hide the others */ }
                        }
                    }
                    catch (COMException) { /* the collection itself could not be walked: this series' moves are missed */ }
                    if (found.Count >= 200) break;
                }

                return (IReadOnlyList<CalendarEvent>)found.OrderBy(e => e.Start).Take(Math.Max(1, max)).ToList();
            });

        private static CalendarEvent ToEvent(Outlook.AppointmentItem a)
        {
            string showAs;
            switch (a.BusyStatus)
            {
                case Outlook.OlBusyStatus.olFree: showAs = "free"; break;
                case Outlook.OlBusyStatus.olTentative: showAs = "tentative"; break;
                case Outlook.OlBusyStatus.olOutOfOffice: showAs = "out_of_office"; break;
                case Outlook.OlBusyStatus.olWorkingElsewhere: showAs = "elsewhere"; break;
                default: showAs = "busy"; break;
            }
            return new CalendarEvent
            {
                Subject = a.Subject ?? "", Start = a.Start, End = a.End, Location = a.Location ?? "",
                Organizer = a.Organizer ?? "", Attendees = a.RequiredAttendees ?? "", AllDay = a.AllDayEvent, ShowAs = showAs,
            };
        }

        /// <summary>Free/busy from the day's midnight in 30-minute steps; "me" is the user. Null for a calendar that cannot be read.</summary>
        public IDictionary<string, string> GetFreeBusy(IEnumerable<string> people, DateTime day)
        {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var nowUtc = DateTime.UtcNow;
            var dayBase = day.Date;
            result["me"] = GetCachedOrFetchFreeBusy("__me__", dayBase, nowUtc,
                () => Run(() => OwnRecipientFreeBusy(dayBase)) ?? OwnCalendarGrid(dayBase));
            foreach (var person in people ?? new string[0])
            {
                var who = (person ?? "").Trim();
                if (who.Length == 0) continue;
                result[who] = GetCachedOrFetchFreeBusy(who, dayBase, nowUtc, () => Run(() =>
                {
                    try
                    {
                        var recipient = _application.Session.CreateRecipient(who);
                        return recipient.Resolve() ? FreeBusyOf(recipient, dayBase) : null;
                    }
                    catch (COMException) { return null; }
                }));
            }
            return result;
        }

        private const int OwnGridDays = 31;   // what Recipient.FreeBusy covers: a shorter grid would show later days as not free

        // The user's own free/busy can fail where their calendar folder reads (a company PC, 2026-11-21): the grid then
        // comes from the folder. A full list (the limit reached) may miss items, so it counts as not read, never as free.
        private string OwnCalendarGrid(DateTime day)
        {
            try
            {
                var events = ListCalendarEvents(day, day.AddDays(OwnGridDays), 200);
                var full = events.Count >= 200;
                JameelCopilot.Diagnostics.TraceLog.Write("Own free/busy from the calendar folder: " + events.Count + " items" + (full ? ", too many to trust" : ""), "LiveOutlookSurface");
                return full ? null : MeetingTimes.GridFrom(events, day, OwnGridDays);
            }
            catch (COMException ex)
            {
                JameelCopilot.Diagnostics.TraceLog.Write("Own calendar folder unavailable: " + JameelCopilot.Diagnostics.TraceLog.Code(ex), "LiveOutlookSurface");
                return null;
            }
        }

        private string OwnRecipientFreeBusy(DateTime day)
        {
            var direct = FreeBusyOf(_application.Session.CurrentUser, day);
            if (!string.IsNullOrEmpty(direct)) return direct;
            Outlook.Recipient meRecipient = null;
            try
            {
                var smtp = TryGetSmtp(_application.Session.CurrentUser?.AddressEntry);
                if (string.IsNullOrEmpty(smtp)) return null;
                meRecipient = _application.Session.CreateRecipient(smtp);
                return meRecipient.Resolve() ? FreeBusyOf(meRecipient, day) : null;
            }
            catch (COMException) { return null; }
            finally
            {
                if (meRecipient != null && Marshal.IsComObject(meRecipient))
                {
                    try { Marshal.ReleaseComObject(meRecipient); } catch { }
                }
            }
        }

        private static string FreeBusyOf(Outlook.Recipient recipient, DateTime day)
        {
            try { return recipient?.FreeBusy(day.Date, MeetingTimes.SlotMinutes, true); }
            catch (COMException) { return null; }
        }

        private static string GetCachedOrFetchFreeBusy(string key, DateTime dayBase, DateTime nowUtc, Func<string> fetch)
        {
            var cacheKey = key + "|" + dayBase.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
            lock (_cacheSync)
            {
                if (_freeBusyCache.TryGetValue(cacheKey, out var hit) && (nowUtc - hit.Item1).TotalMinutes < 3)
                    return hit.Item2;
                foreach (var kvp in _freeBusyCache)
                {
                    if (!kvp.Key.StartsWith(key + "|", StringComparison.OrdinalIgnoreCase)) continue;
                    if ((nowUtc - kvp.Value.Item1).TotalMinutes >= 3 || string.IsNullOrEmpty(kvp.Value.Item2)) continue;
                    var datePart = kvp.Key.Substring(key.Length + 1);
                    if (DateTime.TryParseExact(datePart, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var cachedBase))
                    {
                        var spanDays = (int)(dayBase.Date - cachedBase.Date).TotalDays;
                        if (spanDays >= 0 && (spanDays + 1) * 48 <= kvp.Value.Item2.Length)
                        {
                            return kvp.Value.Item2.Substring(spanDays * 48);
                        }
                    }
                }
            }
            var grid = fetch();
            if (grid != null)
            {
                lock (_cacheSync) { _freeBusyCache[cacheKey] = Tuple.Create(nowUtc, grid); }
            }
            return grid;
        }

        // True when Outlook took the Teams provider; it then adds the join link itself.
        private static bool TrySetOnlineMeetingProvider(Outlook.AppointmentItem meeting)
        {
            try
            {
                // olOnlineMeetingProviderTeams = 5 in Outlook 16+ IDispatch (triggers Teams EMO when enabled).
                meeting.GetType().InvokeMember(
                    "OnlineMeetingProvider",
                    BindingFlags.SetProperty,
                    null,
                    meeting,
                    new object[] { 5 });
                return true;
            }
            catch { return false; /* Older Outlook builds have no such property; the Teams button does it. */ }
        }

        internal enum TeamsStep { Wait, Click, Stop }

        internal const int TeamsTickMs = 500;
        internal const int TeamsMaxTicks = 24;            // 12 seconds, then the user adds Teams by hand if it is missing
        // 6 seconds for Outlook's own link before a press: a cold Teams add-in can take a few seconds,
        // and a press while it adds the link takes the link off. Not knowable from here; checked by hand.
        internal const int TeamsProviderWaitTicks = 12;
        private const int TeamsMaxTries = 2;

        /// <summary>
        /// What the Teams-link timer does on a tick. Pressing the Teams button while Outlook adds the
        /// link itself takes the link off again, so a press waits when Outlook took the provider, and
        /// a press that ran is waited for, never repeated.
        /// </summary>
        internal static TeamsStep NextTeamsStep(int tick, bool hasLink, bool providerSet, int tries, bool clickRunning, bool clicked)
        {
            if (hasLink || tick >= TeamsMaxTicks) return TeamsStep.Stop;
            if (clickRunning || clicked) return TeamsStep.Wait;
            if (tries >= TeamsMaxTries) return TeamsStep.Stop;
            if (providerSet && tick < TeamsProviderWaitTicks) return TeamsStep.Wait;
            return TeamsStep.Click;
        }

        private void ScheduleTeamsLinkGeneration(Outlook.AppointmentItem meeting, bool providerSet)
        {
            var timer = new System.Windows.Forms.Timer { Interval = TeamsTickMs };
            var tick = 0;
            var tries = 0;
            System.Threading.Tasks.Task<bool> click = null;
            timer.Tick += (s, e) =>
            {
                tick++;
                var step = TeamsStep.Stop;
                try
                {
                    var hasLink = (meeting.Body ?? "").IndexOf("teams.microsoft.com", StringComparison.OrdinalIgnoreCase) >= 0;
                    var running = click != null && !click.IsCompleted;
                    var clicked = click != null && click.Status == System.Threading.Tasks.TaskStatus.RanToCompletion && click.Result;
                    step = NextTeamsStep(tick, hasLink, providerSet, tries, running, clicked);
                    if (step == TeamsStep.Click)
                    {
                        string caption = null;
                        try { caption = meeting.GetInspector?.Caption; } catch (COMException) { }
                        tries++;
                        click = TryInvokeTeamsRibbonButtonAsync(caption);
                    }
                }
                catch (Exception) { step = TeamsStep.Stop; }   // the meeting window was closed
                if (step == TeamsStep.Stop)
                {
                    timer.Stop();
                    timer.Dispose();
                }
            };
            timer.Start();
        }

        // Presses the Teams button of this meeting's own window, found by its caption, off the UI thread
        // (UI Automation on Outlook's own windows would block it). Answers whether a button was pressed.
        private static Task<bool> TryInvokeTeamsRibbonButtonAsync(string caption)
        {
            if (string.IsNullOrEmpty(caption)) return Task.FromResult(false);
            return Task.Run(() =>
            {
                try
                {
                    var root = System.Windows.Automation.AutomationElement.RootElement;
                    if (root == null) return false;
                    var windows = root.FindAll(
                        System.Windows.Automation.TreeScope.Children,
                        new System.Windows.Automation.PropertyCondition(
                            System.Windows.Automation.AutomationElement.ControlTypeProperty,
                            System.Windows.Automation.ControlType.Window));
                    int currentPid = System.Diagnostics.Process.GetCurrentProcess().Id;
                    foreach (System.Windows.Automation.AutomationElement win in windows)
                    {
                        int pid = 0;
                        try { pid = win.Current.ProcessId; } catch { continue; }
                        if (pid != currentPid) continue;
                        string winName = "";
                        try { winName = win.Current.Name ?? ""; } catch { }
                        if (winName.IndexOf(caption, StringComparison.OrdinalIgnoreCase) < 0) continue;   // only this meeting's window

                        var btns = win.FindAll(
                            System.Windows.Automation.TreeScope.Descendants,
                            new System.Windows.Automation.PropertyCondition(
                                System.Windows.Automation.AutomationElement.ControlTypeProperty,
                                System.Windows.Automation.ControlType.Button));
                        foreach (System.Windows.Automation.AutomationElement btn in btns)
                        {
                            string bName = "", autoId = "";
                            try { bName = btn.Current.Name ?? ""; } catch { }
                            try { autoId = btn.Current.AutomationId ?? ""; } catch { }
                            var isTeamsBtn = autoId.IndexOf("Appointment_NewMeeting", StringComparison.OrdinalIgnoreCase) >= 0
                                || autoId.IndexOf("Appointment_ScheduleMeeting", StringComparison.OrdinalIgnoreCase) >= 0
                                || bName.Equals("Teams Meeting", StringComparison.OrdinalIgnoreCase)
                                || bName.Equals("Schedule a meeting", StringComparison.OrdinalIgnoreCase)
                                || (bName.IndexOf("Teams", StringComparison.OrdinalIgnoreCase) >= 0
                                    && bName.IndexOf("Join", StringComparison.OrdinalIgnoreCase) < 0
                                    && bName.IndexOf("Don't", StringComparison.OrdinalIgnoreCase) < 0
                                    && bName.IndexOf("Remove", StringComparison.OrdinalIgnoreCase) < 0
                                    && bName.IndexOf("Options", StringComparison.OrdinalIgnoreCase) < 0);
                            if (!isTeamsBtn) continue;
                            if (btn.TryGetCurrentPattern(System.Windows.Automation.InvokePattern.Pattern, out var pat)
                                && pat is System.Windows.Automation.InvokePattern inv)
                            {
                                inv.Invoke();
                                return true;
                            }
                        }
                    }
                }
                catch { }
                return false;
            });
        }
    }
}
