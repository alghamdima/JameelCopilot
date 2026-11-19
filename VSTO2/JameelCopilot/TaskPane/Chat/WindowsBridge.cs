using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using JameelCopilot.Diagnostics;
using JameelCopilot.Services.Tools;

namespace JameelCopilot.TaskPane.Chat
{
    /// <summary>
    /// The Outlook windows a pane's cards open. A meeting request opens only
    /// from a proposal Jameel Copilot kept, never from what the page sends; an
    /// email opens only by an id Jameel Copilot gave out.
    /// </summary>
    internal sealed class WindowsBridge
    {
        private readonly IWindowSurface _surface;
        private readonly Func<string, Task> _runScript;
        private readonly Dictionary<string, MeetingProposal> _meetings = new Dictionary<string, MeetingProposal>(StringComparer.Ordinal);

        public WindowsBridge(IWindowSurface surface, Func<string, Task> runScript)
        {
            _surface = surface;
            _runScript = runScript ?? throw new ArgumentNullException(nameof(runScript));
        }

        /// <summary>A tool finished: when it proposed a meeting, keep it for its card.</summary>
        public void Offered(string callId, string toolName, bool ok, string resultJson)
        {
            if (!ok || callId == null || toolName != ProposeMeetingTool.ToolName) return;
            var proposal = MeetingProposal.FromResult(resultJson);
            if (proposal == null) return;
            lock (_meetings) _meetings[callId] = proposal;   // the service's thread; the page's message reads it
        }

        /// <summary>True when the message was a card button's that opens a window.</summary>
        public bool Handle(string type, JObject payload)
        {
            switch (type)
            {
                case "meeting_open":
                    OpenMeeting((string)payload?["call"],
                        payload?["slot"]?.Type == JTokenType.Integer ? (int)payload["slot"] : -1,
                        payload?["room_index"]?.Type == JTokenType.Integer ? (int)payload["room_index"] : -1);
                    return true;
                case "open_message":
                    OpenMessage((string)payload?["id"]);
                    return true;
                default:
                    return false;
            }
        }

        private void OpenMeeting(string callId, int slot, int roomIndex)
        {
            var opened = false;
            try
            {
                MeetingProposal chosen = null;
                lock (_meetings)
                {
                    if (callId != null && _meetings.TryGetValue(callId, out var proposal)) chosen = WithRoomFor(proposal, slot, roomIndex);
                }
                if (chosen != null && _surface != null)
                {
                    opened = _surface.OpenMeetingRequest(chosen, slot);
                }
            }
            catch (Exception ex)
            {
                TraceLog.Write("OpenMeeting failed: " + ex.GetType().Name, "Jameel Copilot");
            }
            if (!opened)
            {
                _ = _runScript("jameelcopilot.appendAuditRow(" + JsonConvert.SerializeObject("The meeting request could not be opened.") + ");");
            }
        }

        // The room picked on the card; one busy at that slot gives way to a room free then, else to Teams.
        private static MeetingProposal WithRoomFor(MeetingProposal proposal, int slot, int roomIndex)
        {
            var chosenRoom = proposal.Room;
            if (roomIndex >= 0 && proposal.RoomOptions != null && roomIndex < proposal.RoomOptions.Count)
            {
                var opt = proposal.RoomOptions[roomIndex];
                chosenRoom = opt.Value;
                if (opt.FreeSlots != null && opt.FreeSlots.Count > 0 && !opt.FreeSlots.Contains(slot))
                {
                    var slotFree = (proposal.SlotFreeRoomValues != null && slot >= 0 && slot < proposal.SlotFreeRoomValues.Count)
                        ? proposal.SlotFreeRoomValues[slot]?.FirstOrDefault()
                        : null;
                    chosenRoom = !string.IsNullOrEmpty(slotFree) ? slotFree : "Microsoft Teams Meeting";
                }
            }
            return proposal.WithRoom(chosenRoom);
        }

        private void OpenMessage(string id)
        {
            var opened = false;
            try
            {
                opened = _surface != null && _surface.OpenMessage(id);
            }
            catch (Exception ex)
            {
                TraceLog.Write("OpenMessage failed: " + ex.GetType().Name, "Jameel Copilot");
            }
            if (!opened)
            {
                _ = _runScript("jameelcopilot.appendAuditRow(" + JsonConvert.SerializeObject("That email could not be opened. It may have been moved or deleted.") + ");");
            }
        }
    }
}
