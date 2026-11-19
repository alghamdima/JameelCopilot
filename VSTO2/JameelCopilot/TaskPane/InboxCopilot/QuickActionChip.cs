using System.Collections.Generic;
using System.Linq;
using Newtonsoft.Json.Linq;

namespace JameelCopilot.TaskPane.InboxCopilot
{
    /// <summary>
    /// A chip above the Inbox pane's input: a ready-made request.
    /// </summary>
    public sealed class QuickActionChip
    {
        /// <summary>The chip that writes a reply to the selected email as a draft card.</summary>
        public const string ReplyChipId = "reply";

        /// <summary>The chip that ranks the recent unread mail.</summary>
        public const string PrioritizeChipId = "prioritize";

        /// <summary>The chip that proposes marking read and flagging, for the user to apply.</summary>
        public const string TidyChipId = "tidy";

        /// <summary>The chip that shows the day: to-dos, topics and today's meetings.</summary>
        public const string DayChipId = "day";

        /// <summary>The chip that lists what the selected email asks of the user, each with "Add to tasks".</summary>
        public const string TodosChipId = "todos";

        /// <summary>The chip that lists sent emails nobody answered.</summary>
        public const string WaitingChipId = "waiting";

        public string Label { get; set; }

        /// <summary>What is sent as the user's message, or put in the input.</summary>
        public string Prompt { get; set; }

        /// <summary>
        /// "send" sends the prompt; "fill" puts it in the input because it has
        /// a [placeholder] only the user can complete; "action" is run by the
        /// pane itself (<see cref="Id"/>).
        /// </summary>
        public string Mode { get; set; } = "send";

        public string Id { get; set; }
        public bool Primary { get; set; }

        /// <summary>The chip that opens the meeting setup card for the selected email (or a new meeting).</summary>
        public const string ScheduleChipId = "schedule_setup";

        // Chips the pane runs as a chat turn with a prompt of its own. They are known by id, never by
        // text, so a typed message that begins like one is the user's own question.
        public const string SummarizeChipId = "summarize";
        public const string TranslateChipId = "translate";
        public const string AttachmentChipId = "summarize_attachment";
        public const string PrepMeetingChipId = "prep_meeting";

        // The prompt each sends, and the line the chat shows for it.
        private static readonly Dictionary<string, (string Prompt, string Shown)> PromptChips = new Dictionary<string, (string, string)>
        {
            [SummarizeChipId] = ("Summarize the selected message and the rest of its conversation thread.", "Summarize this email."),
            [TranslateChipId] = ("Translate the main message body of the selected email (ignore classification footers and signatures): into English if the main body is written in Arabic, into Arabic if the main body is written in any other language. Give the translation only, and keep names, numbers and dates as they are.", "Translate the selected email."),
            [AttachmentChipId] = ("Summarize the attached file(s) on the selected email concisely, highlighting key figures, decisions, and action items.", "Summarize the attachment(s)."),
            [PrepMeetingChipId] = ("Find my next upcoming meeting in my calendar today or tomorrow. Run at most 2 targeted searches in my recent mail of the last 30 days using distinctive subject words or the organizer's name, read the top 3 to 5 most relevant messages, and immediately brief me: what it is about, what was agreed, what is still open, and what I should prepare.", "Prepare for my next meeting."),
        };

        /// <summary>The prompt and the shown line of a chip the pane runs as a chat turn.</summary>
        internal static bool TryGetPromptChip(string id, out string prompt, out string shown)
        {
            prompt = shown = null;
            if (id == null || !PromptChips.TryGetValue(id, out var chip)) return false;
            prompt = chip.Prompt;
            shown = chip.Shown;
            return true;
        }

        /// <summary>The "Summarize attachment" chip, added when the selected email has attachments.</summary>
        internal static JObject AttachmentChip() =>
            ChipJson(new QuickActionChip { Label = "Summarize attachment", Mode = "action", Id = AttachmentChipId });

        /// <summary>
        /// The chips for what is selected, in groups: the selected email (or
        /// emails), the mailbox, and the reports that used to have a pane of
        /// their own.
        /// </summary>
        public static IReadOnlyList<QuickActionGroup> Groups(int selectionCount)
        {
            var groups = new List<QuickActionGroup>();
            if (selectionCount == 1)
            {
                groups.Add(new QuickActionGroup("This email",
                    new QuickActionChip { Label = "Draft a reply", Mode = "action", Id = ReplyChipId, Primary = true },
                    new QuickActionChip { Label = "Summarize", Mode = "action", Id = SummarizeChipId },
                    new QuickActionChip { Label = "Action items", Mode = "action", Id = TodosChipId },
                    new QuickActionChip { Label = "Translate", Mode = "action", Id = TranslateChipId },
                    new QuickActionChip { Label = "Schedule a meeting", Mode = "action", Id = ScheduleChipId }));
            }
            else if (selectionCount >= 2)
            {
                groups.Add(new QuickActionGroup("Selected emails",
                    Send("Summarize all", "Summarize all the selected messages."),
                    Send("Triage", "Triage the selected messages: which need action, which can be archived, which can be marked read?")));
            }

            groups.Add(new QuickActionGroup("My mailbox",
                new QuickActionChip { Label = "Start my day", Mode = "action", Id = DayChipId, Primary = selectionCount == 0 },
                new QuickActionChip { Label = "Prioritize my inbox", Mode = "action", Id = PrioritizeChipId },
                new QuickActionChip { Label = "Waiting for a reply", Mode = "action", Id = WaitingChipId },
                new QuickActionChip { Label = "Tidy my inbox", Mode = "action", Id = TidyChipId },
                Send("Unread", "Summarize all my unread messages. Group by sender or topic. Be concise."),
                Send("Today", "Show me everything I received today, grouped by sender. Highlight anything that looks urgent."),
                Send("Today's agenda", "List my meetings today in order from my calendar: time, subject, who, where. Point out clashes and gaps longer than an hour."),
                new QuickActionChip { Label = "Prepare for my next meeting", Mode = "action", Id = PrepMeetingChipId }));

            groups.Add(new QuickActionGroup("Reports",
                Report("Week digest", "Summarize what came into my Inbox over the past 7 days. Group by sender or topic. Highlight urgent items and emails I'm directly addressed in."),
                Report("My to-dos", "Find action items I need to do based on emails from the past 7 days. Read the relevant messages, extract TODOs/deadlines/asks. Group by who's waiting on what."),
                Report("With a person", "Summarize my recent email conversations with [name or email]. Show the chronological flow and key decisions/topics."),
                Report("Project status", "Summarize the status of [topic/project name]. Find relevant emails, read the most recent ones, and give me: latest update, open questions, action items, key participants."),
                Report("Email stats", "Give me email statistics for the past 30 days: top 10 senders, busiest days, breakdown by folder."),
                Report("While I was out", "I was out from [start date] to [end date]. Show me what's important from that timeframe: urgent items, direct asks, replies needed. De-prioritize newsletters and automated mail.")));
            return groups;
        }

        /// <summary>The groups as the page takes them.</summary>
        public static JArray ToJson(IEnumerable<QuickActionGroup> groups)
        {
            return new JArray(groups.Select(g => new JObject(
                new JProperty("title", g.Title),
                new JProperty("chips", new JArray(g.Chips.Select(ChipJson))))));
        }

        private static JObject ChipJson(QuickActionChip c)
        {
            var chip = new JObject(new JProperty("label", c.Label), new JProperty("mode", c.Mode));
            if (c.Prompt != null) chip.Add("prompt", c.Prompt);
            if (c.Id != null) chip.Add("id", c.Id);
            if (c.Primary) chip.Add("primary", true);
            return chip;
        }

        private static QuickActionChip Send(string label, string prompt)
        {
            return new QuickActionChip { Label = label, Prompt = prompt };
        }

        // A report whose text still has a [placeholder] waits in the input for the user.
        private static QuickActionChip Report(string label, string prompt)
        {
            return new QuickActionChip { Label = label, Prompt = prompt, Mode = prompt.Contains("[") ? "fill" : "send" };
        }
    }

    public sealed class QuickActionGroup
    {
        public QuickActionGroup(string title, params QuickActionChip[] chips)
        {
            Title = title;
            Chips = chips;
        }

        public string Title { get; }
        public IReadOnlyList<QuickActionChip> Chips { get; }
    }
}
