using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using JameelCopilot.Diagnostics;
using JameelCopilot.Services;
using JameelCopilot.Services.Tools;

namespace JameelCopilot.TaskPane.InboxCopilot
{
    // The meeting setup card (Schedule a meeting, + New meeting) and the search it starts.
    public sealed partial class InboxCopilotController
    {
        private async Task ShowScheduleSetupCardAsync()
        {
            if (_isDisposed || !_isReady || _surface == null || _turn.InFlight) return;
            try
            {
                string ownerName = "", ownerEmail = "";
                MessageDetail selMsg = null;
                OrgContextInfo org = null;
                await Task.Run(() =>
                {
                    _surface.GetOwner(out ownerName, out ownerEmail);
                    if (!_mailboxOnlyMode)
                    {
                        selMsg = _surface.GetCurrentSelection(includeFullBodies: false, maxItems: 1)?.Messages?.FirstOrDefault();
                    }
                    org = (_surface as IOrgSurface)?.GetOrgContext();
                });

                bool IsSelf(string raw)
                {
                    var s = (raw ?? "").Trim();
                    if (s.Length == 0) return true;
                    if (!string.IsNullOrEmpty(ownerEmail) && s.IndexOf(ownerEmail, StringComparison.OrdinalIgnoreCase) >= 0) return true;
                    if (!string.IsNullOrEmpty(ownerName) && string.Equals(s, ownerName, StringComparison.OrdinalIgnoreCase)) return true;
                    return false;
                }

                var req = new List<string>();
                var opt = new List<string>();
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                if (selMsg != null)
                {
                    if (!IsSelf(selMsg.From) && seen.Add(selMsg.From.Trim())) req.Add(selMsg.From.Trim());
                    foreach (var t in selMsg.To ?? new string[0])
                    {
                        if (!IsSelf(t) && seen.Add(t.Trim())) req.Add(t.Trim());
                    }
                    foreach (var c in selMsg.Cc ?? new string[0])
                    {
                        if (!IsSelf(c) && seen.Add(c.Trim())) opt.Add(c.Trim());
                    }
                }

                var rawSubj = (selMsg?.Subject ?? "").Trim();
                while (rawSubj.StartsWith("RE:", StringComparison.OrdinalIgnoreCase)
                    || rawSubj.StartsWith("FW:", StringComparison.OrdinalIgnoreCase)
                    || rawSubj.StartsWith("FWD:", StringComparison.OrdinalIgnoreCase)
                    || rawSubj.StartsWith("\u0631\u062F:", StringComparison.Ordinal))
                {
                    int colon = rawSubj.IndexOf(':');
                    rawSubj = colon >= 0 ? rawSubj.Substring(colon + 1).TrimStart() : rawSubj;
                }

                var prefBld = !string.IsNullOrEmpty(org?.PreferredBuilding) ? org.PreferredBuilding : "HO1";
                var cardData = new JObject(
                    new JProperty("subject", rawSubj.Length > 0 ? rawSubj : "Project Sync"),
                    new JProperty("required", new JArray(req.Cast<object>())),
                    new JProperty("optional", new JArray(opt.Cast<object>())),
                    new JProperty("preferred_building", prefBld),
                    new JProperty("period", "this_week"),
                    new JProperty("duration", 60),
                    new JProperty("location", prefBld),
                    new JProperty("message_id", selMsg?.Id ?? ""));
                await RunScript("jameelcopilot.showScheduleSetup(" + cardData.ToString(Newtonsoft.Json.Formatting.None) + ");");
            }
            catch (Exception ex)
            {
                TraceLog.Write("ShowScheduleSetupCardAsync error: " + ex.GetType().Name, "InboxCopilot");
            }
        }

        private async Task RunScheduleSearchFromCardAsync(JObject payload)
        {
            if (_isDisposed || !_isReady || _surface == null || _turn.InFlight || payload == null) return;
            var subject = StructuredAnswers.OneLine((string)payload["subject"] ?? "Meeting");
            var req = (payload["required"] as JArray ?? new JArray()).Where(t => t.Type == JTokenType.String).Select(t => ((string)t).Trim()).Where(s => s.Length > 0).ToList();
            var opt = (payload["optional"] as JArray ?? new JArray()).Where(t => t.Type == JTokenType.String).Select(t => ((string)t).Trim()).Where(s => s.Length > 0).ToList();
            if (req.Count == 0 && opt.Count == 0)
            {
                await RunScript("jameelcopilot.appendAuditRow('Add at least one attendee to check calendar availability.');");
                return;
            }
            var period = (string)payload["period"] ?? "this_week";
            var customDate = (string)payload["custom_date"] ?? "";
            var duration = payload["duration"]?.Type == JTokenType.Integer ? (int)payload["duration"] : 60;
            var location = (string)payload["location"] ?? "HO1";
            var checkOpt = payload["check_optional"]?.Type == JTokenType.Boolean && (bool)payload["check_optional"];
            var ignoreTent = payload["ignore_tentative"] == null || (payload["ignore_tentative"].Type == JTokenType.Boolean && (bool)payload["ignore_tentative"]);

            MeetingTimes.ResolvePeriodRange(period, customDate, DateTime.Now, out var fromDt, out var toDt);
            var dateFromIso = CalendarArgs.Local(fromDt);
            var dateToIso = CalendarArgs.Local(toDt);
            var bldParam = (location == "HO1" || location == "HO2") ? (", required_room_building=\"" + location + "\"") : "";
            var optText = opt.Count > 0
                ? (" Optional (CC): " + string.Join(", ", opt) + " (check_optional_availability=" + (checkOpt ? "true" : "false") + ").")
                : " No optional attendees.";
            var prompt = "Schedule meeting \"" + subject + "\" for " + duration + " minutes between " + dateFromIso + " and " + dateToIso + ". " +
                         "Required attendees: " + string.Join(", ", req) + "." + optText + " " +
                         "Location preference: " + (location == "Teams" ? "Microsoft Teams Meeting" : ("verified free room in " + location)) + ". " +
                         "All scheduling options are already confirmed by the user - do NOT ask any follow-up questions: " +
                         "immediately call outlook_resolve_people, then call outlook_find_meeting_times with duration_minutes=" + duration +
                         ", date_from=\"" + dateFromIso + "\", date_to=\"" + dateToIso + "\", check_optional_availability=" + (checkOpt ? "true" : "false") +
                         ", ignore_tentative=" + (ignoreTent ? "true" : "false") + bldParam +
                         ", and then call jc_propose_meeting with only verified free rooms for the chosen slots (or \"Microsoft Teams Meeting\") and a structured agenda (Goal / Key points / Decisions needed).";
            var periodLabel = period == "today" ? "Today" : period == "next_week" ? "Next week" : period == "custom" ? customDate : "This week";
            var displaySummary = "Schedule \"" + subject + "\" (" + duration + " min, " + periodLabel + ", " + (location == "Teams" ? "Microsoft Teams" : (location + " Room")) + ")";
            await StartTurnAsync(prompt, displaySummary);
        }
    }
}
