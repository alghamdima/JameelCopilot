using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace JameelCopilot.Services.Tools
{
    /// <summary>
    /// Production <see cref="IOutlookSurface"/> implementation. Wraps Outlook
    /// OOM with explicit STA marshalling via <see cref="OutlookThreadMarshaller"/>.
    /// Every public method blocks the calling thread (which is typically the
    /// chat-service task thread) while the OOM call runs on the Outlook UI
    /// thread. Each method catches <see cref="COMException"/> and returns
    /// graceful defaults (null/empty) so the tool layer can surface a
    /// structured <c>{"error":...}</c> back to the model.
    /// </summary>
    public sealed partial class LiveOutlookSurface : IOutlookSurface, ICalendarSurface, IPeopleSurface, IRuleSurface, IOrgSurface, IWindowSurface, IStyleSurface
    {
        private static OrgContextInfo _processCachedOrg;
        private static bool _processOrgLoaded;
        private static DateTime _processOrgRetryUtc;
        private static List<Tuple<string, string>> _processRoomIdentities;
        private static readonly object _cacheSync = new object();
        private static readonly Dictionary<string, PersonMatch> _personCache =
            new Dictionary<string, PersonMatch>(StringComparer.OrdinalIgnoreCase);
        private static readonly Dictionary<string, Tuple<DateTime, string>> _freeBusyCache =
            new Dictionary<string, Tuple<DateTime, string>>(StringComparer.OrdinalIgnoreCase);
        private static readonly Dictionary<string, Tuple<DateTime, string>> _roomGridCache =
            new Dictionary<string, Tuple<DateTime, string>>(StringComparer.OrdinalIgnoreCase);
        private List<Outlook.MAPIFolder> _cachedAllMailFolders;
        private DateTime _cachedAllMailFoldersUtc;
        private OrgContextInfo _cachedOrg;
        private List<Tuple<string, string>> _cachedRoomIdentities;
        private readonly Outlook.Application _application;
        private readonly OutlookThreadMarshaller _marshaller;
        private readonly IdResolver _ids;
        private readonly Outlook.Inspector _composeInspector;
        private readonly Outlook.Explorer _explorer;
        private readonly IOutlookAdvancedSearchRunner _runner;
        private readonly IFolderClassifier _classifier;
        private static readonly TimeSpan _searchTimeout = TimeSpan.FromSeconds(30);
        // 32 KB hard cap on body bytes (in characters; close enough for ASCII).
        private const int MaxBodyChars = 32 * 1024;
        private const int MaxFolderDepth = 6;
        private const int SnippetChars = 160;

        /// <summary>
        /// The runner is required and shared
        /// process-wide so all AdvancedSearch invocations go through one
        /// serialiser and one event subscription.
        /// </summary>
        public LiveOutlookSurface(
            Outlook.Application application,
            OutlookThreadMarshaller marshaller,
            IdResolver ids,
            Outlook.Inspector composeInspector,
            Outlook.Explorer explorer,
            IOutlookAdvancedSearchRunner runner,
            IFolderClassifier classifier = null)
        {
            _application = application ?? throw new ArgumentNullException(nameof(application));
            _marshaller = marshaller ?? throw new ArgumentNullException(nameof(marshaller));
            _ids = ids ?? throw new ArgumentNullException(nameof(ids));
            _composeInspector = composeInspector;
            _explorer = explorer;
            _runner = runner ?? throw new ArgumentNullException(nameof(runner));
            _classifier = classifier ?? new FolderClassifier();
        }

        public ComposeStateResult GetCurrentComposeState(bool includeFullBody) =>
            Run(() =>
            {
                if (_composeInspector == null) return EmptyCompose();
                var item = _composeInspector.CurrentItem as Outlook.MailItem;
                if (item == null) return EmptyCompose();

                var parts = ComposeDocument.Read(_composeInspector, item);
                int limit = includeFullBody ? MaxBodyChars : 1000;
                var body = parts.Own;
                var quoted = parts.Quoted;
                bool truncated = body.Length > limit || quoted.Length > limit;
                if (body.Length > limit) body = body.Substring(0, limit);
                if (quoted.Length > limit) quoted = quoted.Substring(0, limit);

                var attachments = new List<AttachmentSummary>();
                try
                {
                    foreach (Outlook.Attachment att in item.Attachments)
                    {
                        attachments.Add(new AttachmentSummary
                        {
                            Filename = att.FileName,
                            SizeBytes = att.Size,
                        });
                    }
                }
                catch (COMException) { /* ignore */ }

                InReplyTo reply = null;
                if (includeFullBody)
                {
                    try
                    {
                        var conv = item.GetConversation();
                        if (conv != null)
                        {
                            var msgs = new List<ThreadMessage>();
                            var table = conv.GetTable();
                            while (!table.EndOfTable)
                            {
                                var row = table.GetNextRow();
                                var entry = row["EntryID"]?.ToString();
                                if (string.IsNullOrEmpty(entry)) continue;
                                var threadItem = _application.Session.GetItemFromID(entry) as Outlook.MailItem;
                                if (threadItem == null) continue;
                                msgs.Add(new ThreadMessage
                                {
                                    From = threadItem.SenderName ?? threadItem.SenderEmailAddress ?? "",
                                    ReceivedAt = ToOffset(threadItem.ReceivedTime),
                                    Snippet = SnippetOf(threadItem.Body),
                                });
                                if (msgs.Count >= 5) break;
                            }
                            reply = new InReplyTo
                            {
                                ThreadTopic = item.ConversationTopic ?? "",
                                LastNMessages = msgs,
                            };
                        }
                    }
                    catch (COMException) { /* ignore */ }
                    catch (Exception) { /* defensive */ }
                }

                Outlook.AddressEntry sender = null;
                try { sender = _application.Session.CurrentUser?.AddressEntry; } catch (COMException) { }

                return new ComposeStateResult
                {
                    Subject = item.Subject ?? "",
                    ToRecipients = SplitAddresses(item.To),
                    CcRecipients = SplitAddresses(item.CC),
                    BccRecipients = SplitAddresses(item.BCC),
                    SenderName = sender?.Name ?? _application.Session.CurrentUser?.Name ?? "",
                    SenderEmail = TryGetSmtp(sender) ?? "",
                    BodyPlaintext = body,
                    BodyTruncated = truncated,
                    QuotedPlaintext = quoted,
                    Attachments = attachments,
                    InReplyTo = reply,
                };
            }) ?? EmptyCompose();

        /// <summary>
        /// Opens an email Jameel Copilot found or read, in its own Outlook window. Only an
        /// id Jameel Copilot itself gave out this session resolves, so the page cannot open
        /// anything Jameel Copilot did not list. False when it is gone or cannot be opened.
        /// </summary>
        public bool OpenMessage(string messageId) =>
            Run(() =>
            {
                if (string.IsNullOrEmpty(messageId)) return false;
                try
                {
                    var item = _application.Session.GetItemFromID(_ids.Resolve(messageId));
                    if (item is Outlook.MailItem mail) mail.Display(false);
                    else ((dynamic)item).Display(false);   // a meeting request or a report in the same folder
                    return true;
                }
                catch (KeyNotFoundException) { return false; }
                catch (COMException) { return false; }
                catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return false; }
            });

        /// <summary>
        /// Opens Outlook's own meeting window, filled in, for the user to send or
        /// close. Nothing is sent or saved. Not a model tool: only a button the
        /// user presses calls it.
        /// </summary>
        public bool OpenMeetingRequest(MeetingProposal proposal, int slot) =>
            Run(() =>
            {
                if (proposal == null || slot < 0 || slot >= proposal.Slots.Count) return false;
                var meeting = (Outlook.AppointmentItem)_application.CreateItem(Outlook.OlItemType.olAppointmentItem);
                meeting.MeetingStatus = Outlook.OlMeetingStatus.olMeeting;
                meeting.Subject = proposal.Subject;
                meeting.Start = proposal.Slots[slot].Item1;
                meeting.End = proposal.Slots[slot].Item2;
                meeting.Body = proposal.Agenda ?? "";   // a new meeting with no text: nothing of the user's is replaced
                foreach (var person in proposal.Attendees ?? new string[0])
                {
                    var reqRec = meeting.Recipients.Add(person);
                    reqRec.Type = (int)Outlook.OlMeetingRecipientType.olRequired;
                }
                foreach (var optPerson in proposal.OptionalAttendees ?? new string[0])
                {
                    var optRec = meeting.Recipients.Add(optPerson);
                    optRec.Type = (int)Outlook.OlMeetingRecipientType.olOptional;
                }
                Outlook.Recipient room = null;
                var wantsTeams = string.IsNullOrEmpty(proposal.Room) || IsOnlineLocation(proposal.Room);
                if (!wantsTeams)
                {
                    room = meeting.Recipients.Add(proposal.Room);
                    room.Type = (int)Outlook.OlMeetingRecipientType.olResource;
                    meeting.Location = proposal.Room;
                }
                else
                {
                    meeting.Location = "Microsoft Teams Meeting";
                }
                try
                {
                    meeting.Recipients.ResolveAll();
                    if (room != null && room.Resolved) meeting.Location = room.Name;
                }
                catch (COMException) { /* Outlook shows what it could not resolve */ }
                var providerSet = wantsTeams && TrySetOnlineMeetingProvider(meeting);
                meeting.Display(false);
                if (wantsTeams) ScheduleTeamsLinkGeneration(meeting, providerSet);
                return true;
            });

        /// <summary>The mailbox owner's name and address: who Jameel Copilot writes as.</summary>
        public void GetOwner(out string name, out string email)
        {
            var owner = Run(() =>
            {
                Outlook.AddressEntry entry = null;
                try { entry = _application.Session.CurrentUser?.AddressEntry; } catch (COMException) { }
                return new[] { entry?.Name ?? "", TryGetSmtp(entry) ?? "" };
            });
            name = owner[0];
            email = owner[1];
        }

        /// <summary>
        /// Opens Outlook's own reply window for a message, with the text above
        /// the signature. Nothing is sent or saved: the user reads it and
        /// decides. Not a model tool: only a button the user presses calls it.
        /// </summary>
        public bool OpenReplyWithText(string messageId, bool replyAll, string text) =>
            Run(() =>
            {
                var original = _application.Session.GetItemFromID(_ids.Resolve(messageId)) as Outlook.MailItem;
                if (original == null) return false;
                var reply = replyAll ? original.ReplyAll() : original.Reply();
                var inspector = reply.GetInspector;
                reply.Display(false);
                return ComposeDocument.InsertAtTop(inspector, text);
            });

        public IReadOnlyList<FolderResult> ListFolders() =>
            Run(() =>
            {
                var results = new List<FolderResult>();
                try
                {
                    foreach (Outlook.Store store in _application.Session.Stores)
                    {
                        WalkFolders(store.GetRootFolder(), null, results, depth: 0);
                        if (results.Count >= SearchFallbackBudget.MaxListFolders) break;
                    }
                }
                catch (COMException) { }
                return (IReadOnlyList<FolderResult>)results;
            }) ?? (IReadOnlyList<FolderResult>)new List<FolderResult>();

        public CreatedDraft CreateDraft(CreateDraftArgs args) =>
            Run(() =>
            {
                try
                {
                    Outlook.MailItem draft = null;
                    if (!string.IsNullOrEmpty(args.InReplyToMessageId))
                    {
                        var entryId = _ids.Resolve(args.InReplyToMessageId);
                        var original = _application.Session.GetItemFromID(entryId) as Outlook.MailItem;
                        draft = original?.Reply();
                    }
                    var isReply = draft != null;
                    if (draft == null) draft = (Outlook.MailItem)_application.CreateItem(Outlook.OlItemType.olMailItem);

                    draft.Subject = args.Subject ?? "";
                    var text = args.BodyPlaintext ?? "";
                    // A reply holds the quoted thread: the text goes above it. Not an open window, so no editor.
                    // Rich text is made HTML first: Outlook converts its formatting, which assigning Body would drop.
                    if (isReply && draft.BodyFormat == Outlook.OlBodyFormat.olFormatRichText) draft.BodyFormat = Outlook.OlBodyFormat.olFormatHTML;
                    if (!isReply) draft.Body = text;
                    else if (draft.BodyFormat == Outlook.OlBodyFormat.olFormatHTML) draft.HTMLBody = ComposeDocument.InsertAtTopOfHtml(draft.HTMLBody, text);
                    else draft.Body = text + "\r\n\r\n" + (draft.Body ?? "");   // plain text has no formatting to lose
                    if (args.To != null && args.To.Count > 0)
                        draft.To = string.Join("; ", args.To);
                    if (args.Cc != null && args.Cc.Count > 0)
                        draft.CC = string.Join("; ", args.Cc);
                    draft.Save();
                    return new CreatedDraft
                    {
                        DraftId = _ids.Shorten(draft.EntryID),
                        Location = "Drafts",
                    };
                }
                catch (COMException ex)
                {
                    throw new InvalidOperationException("CreateDraft failed: " + ex.Message, ex);
                }
            });

        public bool MarkAsRead(string messageId, bool read) =>
            Run(() =>
            {
                try
                {
                    var entryId = _ids.Resolve(messageId);
                    if (_application.Session.GetItemFromID(entryId) is Outlook.MailItem item)
                    {
                        item.UnRead = !read;
                        item.Save();
                        return true;
                    }
                }
                catch (COMException) { }
                catch (KeyNotFoundException) { }
                return false;   // not one Jameel Copilot listed, not an email, or Outlook refused
            });

        public bool FlagMessage(string messageId, string flag) =>
            Run(() =>
            {
                try
                {
                    var entryId = _ids.Resolve(messageId);
                    if (_application.Session.GetItemFromID(entryId) is Outlook.MailItem item)
                    {
                        // FlagStatus property numeric values:
                        //   olNoFlag = 0, olFlagComplete = 1, olFlagMarked = 2.
                        // "todo" => olFlagMarked, "complete" => olFlagComplete, "none" => olNoFlag.
                        switch (flag)
                        {
                            case "todo": item.FlagStatus = Outlook.OlFlagStatus.olFlagMarked; break;
                            case "complete": item.FlagStatus = Outlook.OlFlagStatus.olFlagComplete; break;
                            default: item.FlagStatus = Outlook.OlFlagStatus.olNoFlag; break;
                        }
                        item.Save();
                        return true;
                    }
                }
                catch (COMException) { }
                catch (KeyNotFoundException) { }
                return false;   // not one Jameel Copilot listed, not an email, or Outlook refused
            });

        public bool SetCategory(string messageId, string category) =>
            Run(() =>
            {
                try
                {
                    var entryId = _ids.Resolve(messageId);
                    if (_application.Session.GetItemFromID(entryId) is Outlook.MailItem item)
                    {
                        item.Categories = category ?? "";
                        item.Save();
                        return true;
                    }
                }
                catch (COMException) { }
                catch (KeyNotFoundException) { }
                return false;   // not one Jameel Copilot listed, not an email, or Outlook refused
            });

        // -- waiting for a reply, tasks, rules ----------------------------------

        /// <summary>
        /// Emails the user sent in the period that have no reply in their
        /// conversation, newest first. A store that keeps no conversations
        /// gives none: without them nothing can be said.
        /// </summary>
        public IReadOnlyList<MessageSummary> ListAwaitingReply(DateTime from, DateTime to, int max) =>
            Run(() =>
            {
                var found = new List<MessageSummary>();
                var folder = _application.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderSentMail);
                // The date goes in the invariant form with a day's margin; the exact check is below.
                var items = folder.Items.Restrict("@SQL=\"urn:schemas:httpmail:date\" >= '" +
                    from.AddDays(-1).ToString("M/d/yyyy h:mm:ss tt", CultureInfo.InvariantCulture) + "'");
                items.Sort("[SentOn]", true);
                var looked = 0;
                foreach (var item in items)
                {
                    if (found.Count >= max) break;
                    if (!(item is Outlook.MailItem mail)) continue;
                    try
                    {
                        var sent = mail.SentOn;
                        if (sent > to) continue;                    // too recent to count as unanswered
                        if (sent < from || ++looked > 120) break;   // newest first: the rest is older
                        var conversation = mail.GetConversation();
                        if (conversation == null || conversation.GetChildren(mail).Count > 0) continue;   // answered, or followed up already
                        var text = StructuredAnswers.OneLine(mail.Body);
                        found.Add(new MessageSummary
                        {
                            Id = _ids.Shorten(mail.EntryID),
                            Subject = mail.Subject ?? "",
                            From = mail.SenderName ?? "",
                            To = SplitAddresses(mail.To ?? ""),
                            ReceivedAt = ToOffset(sent),
                            Snippet = text.Length > 400 ? text.Substring(0, 400) : text,
                            HasAttachments = mail.Attachments.Count > 0,
                        });
                    }
                    catch (COMException) { /* an item that cannot be read is left out */ }
                }
                return (IReadOnlyList<MessageSummary>)found;
            });

        /// <summary>
        /// Adds a task to the user's Outlook tasks. Not a model tool: only the
        /// "Add to tasks" button of a to-do the user reads calls it.
        /// </summary>
        public bool AddTask(string subject, DateTime? due, string note) =>
            Run(() =>
            {
                if (string.IsNullOrWhiteSpace(subject)) return false;
                try
                {
                    var task = (Outlook.TaskItem)_application.CreateItem(Outlook.OlItemType.olTaskItem);
                    task.Subject = subject;
                    if (due.HasValue) task.DueDate = due.Value.Date;
                    task.Body = note ?? "";
                    task.Save();
                    return true;
                }
                catch (COMException) { return false; }
            });

        public string RuleFolderName(string folderId) =>
            Run(() =>
            {
                var name = SafeFolderName(RuleFolder(folderId));
                return name.Length > 0 ? name : null;
            });

        /// <summary>
        /// Samples the user's own text from recent sent emails (excluding quoted
        /// replies and trailing signatures) so "Learn my style" in Memory can
        /// propose a concise personal writing-style note.
        /// </summary>
        public IReadOnlyList<string> SampleSentEmails(int max) =>
            Run(() =>
            {
                var samples = new List<string>();
                var clamp = Math.Max(1, Math.Min(max, 20));
                try
                {
                    var folder = _application.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderSentMail);
                    var items = folder.Items;
                    items.Sort("[SentOn]", true);
                    int looked = 0;
                    foreach (var item in items)
                    {
                        if (samples.Count >= clamp || ++looked > 45) break;
                        if (!(item is Outlook.MailItem mail)) continue;
                        try
                        {
                            var own = ComposeBody.FromPlainText(mail.Body ?? "").Own?.Trim() ?? "";
                            if (own.Length < 20) continue;
                            if (own.Length > 600) own = own.Substring(0, 600);
                            samples.Add(own);
                            if ((samples.Count % 4) == 0) YieldUi(CancellationToken.None);
                        }
                        catch (COMException) { }
                    }
                }
                catch (COMException) { }
                return (IReadOnlyList<string>)samples;
            });

        // A folder a rule may file mail in: one Jameel Copilot listed, and neither Deleted Items nor Junk.
        private Outlook.MAPIFolder RuleFolder(string folderId)
        {
            if (string.IsNullOrEmpty(folderId)) return null;
            var folder = ResolveFolder(folderId);
            if (folder == null) return null;
            try
            {
                foreach (var kind in new[] { Outlook.OlDefaultFolders.olFolderDeletedItems, Outlook.OlDefaultFolders.olFolderJunk })
                {
                    if (_application.Session.CompareEntryIDs(_application.Session.GetDefaultFolder(kind).EntryID, folder.EntryID)) return null;
                }
            }
            catch (COMException) { return null; }
            return folder;
        }

        /// <summary>
        /// Creates the rule for incoming mail. Senders Outlook knows become the
        /// rule's "from" people; with one it does not know, all of them are
        /// matched as words in the sender's address instead, because a rule's
        /// conditions must all hold.
        /// </summary>
        public bool CreateRule(RuleProposal proposal) =>
            Run(() =>
            {
                if (proposal == null) return false;
                try
                {
                    var rules = _application.Session.DefaultStore.GetRules();
                    var rule = rules.Create(proposal.Name, Outlook.OlRuleType.olRuleReceive);

                    var from = proposal.From ?? new string[0];
                    if (from.Count > 0)
                    {
                        // Checked before anything goes into the rule: an unresolved name must not stay in it.
                        var allKnown = from.All(who =>
                        {
                            try { return _application.Session.CreateRecipient(who).Resolve(); }
                            catch (COMException) { return false; }
                        });
                        if (allKnown)
                        {
                            var people = rule.Conditions.From;
                            foreach (var who in from) people.Recipients.Add(who);
                            people.Recipients.ResolveAll();
                            people.Enabled = true;
                        }
                        else
                        {
                            rule.Conditions.SenderAddress.Address = from.Cast<object>().ToArray();
                            rule.Conditions.SenderAddress.Enabled = true;
                        }
                    }
                    if (proposal.SubjectContains != null && proposal.SubjectContains.Count > 0)
                    {
                        rule.Conditions.Subject.Text = proposal.SubjectContains.Cast<object>().ToArray();
                        rule.Conditions.Subject.Enabled = true;
                    }
                    if (!string.IsNullOrEmpty(proposal.FolderId))
                    {
                        var folder = RuleFolder(proposal.FolderId);
                        if (folder == null) return false;
                        rule.Actions.MoveToFolder.Folder = folder;
                        rule.Actions.MoveToFolder.Enabled = true;
                    }
                    if (!string.IsNullOrEmpty(proposal.Category))
                    {
                        rule.Actions.AssignToCategory.Categories = new object[] { proposal.Category };
                        rule.Actions.AssignToCategory.Enabled = true;
                    }
                    rules.Save(false);
                    return true;
                }
                catch (COMException) { return false; }
            });

        private T Run<T>(Func<T> fn) => _marshaller.RunAsync(fn, CancellationToken.None).GetAwaiter().GetResult();

        private void Run(Action fn) => _marshaller.RunAsync(fn, CancellationToken.None).GetAwaiter().GetResult();

        private static ComposeStateResult EmptyCompose() => new ComposeStateResult
        {
            Subject = "",
            ToRecipients = new string[0],
            CcRecipients = new string[0],
            BccRecipients = new string[0],
            SenderName = "",
            SenderEmail = "",
            BodyPlaintext = "",
            BodyTruncated = false,
            QuotedPlaintext = "",
            Attachments = new AttachmentSummary[0],
        };

        private static IReadOnlyList<string> SplitAddresses(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return new string[0];
            return raw.Split(';')
                .Select(s => s.Trim())
                .Where(s => s.Length > 0)
                .ToList();
        }

        private static DateTimeOffset ToOffset(DateTime dt)
        {
            try
            {
                if (dt.Kind == DateTimeKind.Utc) return new DateTimeOffset(dt, TimeSpan.Zero);
                if (dt.Kind == DateTimeKind.Local) return new DateTimeOffset(dt);
                return new DateTimeOffset(DateTime.SpecifyKind(dt, DateTimeKind.Local));
            }
            catch { return DateTimeOffset.MinValue; }
        }

        private static string SnippetOf(string body)
        {
            if (string.IsNullOrEmpty(body)) return "";
            var collapsed = body.Replace("\r\n", " ").Replace('\n', ' ').Trim();
            return collapsed.Length <= SnippetChars
                ? collapsed
                : collapsed.Substring(0, SnippetChars) + "...";
        }

        private static string TryGetSmtp(Outlook.AddressEntry entry)
        {
            if (entry == null) return null;
            try { return entry.GetExchangeUser()?.PrimarySmtpAddress ?? CleanAddress(entry.Address); }
            catch (COMException) { return null; }
        }

        internal static string CleanAddress(string address)
        {
            var a = (address ?? "").Trim();
            if (a.Length == 0 || a.StartsWith("/O=", StringComparison.OrdinalIgnoreCase) || a.StartsWith("/o=", StringComparison.Ordinal))
                return null;
            return a;
        }

        internal static string FormatSender(string senderName, string senderAddress)
        {
            var name = (senderName ?? "").Trim();
            var smtp = CleanAddress(senderAddress);
            if (string.IsNullOrEmpty(smtp) || string.Equals(name, smtp, StringComparison.OrdinalIgnoreCase))
                return name.Length > 0 ? name : (senderAddress ?? "");
            return name.Length > 0 ? (name + " <" + smtp + ">") : smtp;
        }

        private static string Escape(string s) => (s ?? "").Replace("'", "''");

        private static void TryDeleteTempFile(string path)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch { }
        }

        internal static bool IsOnlineLocation(string room)
        {
            var r = (room ?? "").Trim();
            return r.IndexOf("Teams", StringComparison.OrdinalIgnoreCase) >= 0
                || string.Equals(r, "Online", StringComparison.OrdinalIgnoreCase);
        }

        // Pumps Outlook's UI message queue briefly so the user's clicks,
        // hover, scroll and ribbon stay responsive while we hold the UI
        // thread to enumerate Outlook COM collections. We're already
        // executing on the Outlook UI thread (called from inside
        // marshaller.RunAsync); DoEvents is safe here because our caller
        // does only read-only enumeration. Cancellation is checked twice
        // so a user Stop click that fires during the pump still aborts.
        // Cancellation check only. This does NOT pump the UI queue: it runs
        // inside a marshaller.RunAsync unit, i.e. ON the UI thread, where
        // pumping is unsafe (see below). Releasing the UI thread is instead
        // done by the CALLER awaiting marshaller.YieldAsync between units.
        private static void YieldUi(CancellationToken ct)
        {
            if (ct.IsCancellationRequested) ct.ThrowIfCancellationRequested();
            // Never call Application.DoEvents() on Outlook's STA UI thread: reentrant Win32/MAPI
            // message pumping inside Outlook COM calls triggers white-screen repaint storms and
            // leaves a plain SynchronizationContext behind, which breaks the marshaller. Instead,
            // keep each marshaller.RunAsync work unit small, and yield between units from the
            // worker thread with marshaller.YieldAsync: Outlook's own native message loop then
            // pumps cleanly between dispatches.
        }

        private static string SafeFolderName(Outlook.MAPIFolder folder)
        {
            try { return folder?.Name ?? ""; }
            catch (COMException) { return ""; }
        }

        private Outlook.MAPIFolder ResolveFolder(string folderId)
        {
            if (string.IsNullOrEmpty(folderId) || string.Equals(folderId, "inbox", StringComparison.OrdinalIgnoreCase))
            {
                try { return _application.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox); }
                catch (COMException) { return null; }
            }
            if (string.Equals(folderId, "sent", StringComparison.OrdinalIgnoreCase)
                || string.Equals(folderId, "sent_items", StringComparison.OrdinalIgnoreCase)
                || string.Equals(folderId, "sent items", StringComparison.OrdinalIgnoreCase))
            {
                try { return _application.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderSentMail); }
                catch (COMException) { return null; }
            }
            if (string.Equals(folderId, "drafts", StringComparison.OrdinalIgnoreCase))
            {
                try { return _application.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderDrafts); }
                catch (COMException) { return null; }
            }
            try
            {
                var entryId = _ids.Resolve(folderId);
                return _application.Session.GetFolderFromID(entryId) as Outlook.MAPIFolder;
            }
            catch (COMException) { return null; }
            catch (KeyNotFoundException) { return null; }
        }

        private void WalkFolders(Outlook.MAPIFolder folder, string parentId, List<FolderResult> results, int depth)
        {
            if (folder == null) return;
            if (depth > MaxFolderDepth) return;
            if (results.Count >= SearchFallbackBudget.MaxListFolders) return;

            string id;
            try { id = _ids.Shorten(folder.EntryID); }
            catch (COMException) { return; }

            int count = 0;
            try { count = folder.Items.Count; } catch (COMException) { }

            results.Add(new FolderResult
            {
                Id = id,
                Name = folder.Name ?? "",
                ParentId = parentId,
                ItemCount = count,
            });

            try
            {
                foreach (Outlook.MAPIFolder child in folder.Folders)
                {
                    WalkFolders(child, id, results, depth + 1);
                    if (results.Count >= SearchFallbackBudget.MaxListFolders) break;
                }
            }
            catch (COMException) { }
        }
    }
}
