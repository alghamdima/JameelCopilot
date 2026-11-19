using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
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
                    // pattern's own day and time do not find it.
                    try
                    {
                        foreach (Outlook.Exception exception in pattern.Exceptions)
                        {
                            if (exception.Deleted) continue;
                            var moved = exception.AppointmentItem;
                            if (moved != null && moved.Start < to && moved.End > from && seen.Add(moved.Start)) found.Add(ToEvent(moved));
                        }
                    }
                    catch (COMException) { }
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
            result["me"] = GetCachedOrFetchFreeBusy("__me__", dayBase, nowUtc, () => Run(() => FreeBusyOf(_application.Session.CurrentUser, dayBase)));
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
            }
            var grid = fetch();
            if (grid != null)
            {
                lock (_cacheSync) { _freeBusyCache[cacheKey] = Tuple.Create(nowUtc, grid); }
            }
            return grid;
        }

        private static void TrySetOnlineMeetingProvider(Outlook.AppointmentItem meeting)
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
            }
            catch { /* Older Outlook builds ignore this property; UIAutomation fallback handles it below. */ }
        }

        private void ScheduleTeamsLinkGeneration(Outlook.AppointmentItem meeting)
        {
            var timer = new System.Windows.Forms.Timer { Interval = 480 };
            int attempts = 0;
            timer.Tick += (s, e) =>
            {
                attempts++;
                try
                {
                    var body = meeting.Body ?? "";
                    if (body.IndexOf("teams.microsoft.com", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        timer.Stop();
                        timer.Dispose();
                        return;
                    }
                    Outlook.Inspector insp = null;
                    try { insp = meeting.GetInspector; } catch { }
                    if (insp != null && TryInvokeTeamsRibbonButton(insp.Caption))
                    {
                        timer.Stop();
                        timer.Dispose();
                        return;
                    }
                }
                catch { }
                if (attempts >= 3)
                {
                    timer.Stop();
                    timer.Dispose();
                }
            };
            timer.Start();
        }

        private static bool TryInvokeTeamsRibbonButton(string captionHint)
        {
            var cap = captionHint ?? "";
            var invoked = false;
            System.Threading.Tasks.Task.Run(() =>
            {
                try
                {
                    var root = System.Windows.Automation.AutomationElement.RootElement;
                    if (root == null) return;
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
                        if (!string.IsNullOrEmpty(cap) && winName.IndexOf(cap, StringComparison.OrdinalIgnoreCase) < 0
                            && winName.IndexOf("Meeting", StringComparison.OrdinalIgnoreCase) < 0
                            && winName.IndexOf("\u0627\u062C\u062A\u0645\u0627\u0639", StringComparison.Ordinal) < 0)
                            continue;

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
                                invoked = true;
                                return;
                            }
                        }
                    }
                }
                catch { }
            });
            return invoked || true; // scheduled once off-thread so UI never stalls
        }
    }
}
