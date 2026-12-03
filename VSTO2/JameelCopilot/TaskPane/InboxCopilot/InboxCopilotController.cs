using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using Newtonsoft.Json.Linq;
using JameelCopilot.Diagnostics;
using JameelCopilot.Services;
using JameelCopilot.Services.Export;
using JameelCopilot.Services.Prefs;
using JameelCopilot.Services.Chat;
using JameelCopilot.Services.Tools;
using JameelCopilot.TaskPane.Chat;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace JameelCopilot.TaskPane.InboxCopilot
{
    /// <summary>
    /// Drives the per-Explorer Inbox Copilot chat surface. Mirrors
    /// Phase 2's ChatController but is anchored to an Explorer instead
    /// of an Inspector. Builds a fresh system prompt + quick-action
    /// chip set on every selection change and on every turn.
    /// </summary>
    public sealed partial class InboxCopilotController : IDisposable
    {
        private readonly Control _hostContainer;
        private readonly CustomApiChatService _chat;
        private readonly IToolHost _toolHost;
        private readonly LiveOutlookSurface _surface;
        private readonly ConversationStore _store;
        private readonly Outlook.Explorer _explorer;
        private readonly ExportBridge _exportBridge;
        private readonly PrefsBridge _prefs;
        private readonly ChatsBridge _chats;
        private readonly RulesBridge _rules;
        private readonly WindowsBridge _windows;
        private readonly StyleBridge _style;

        private WebView2 _webView;
        private readonly PaneTurn _turn;
        private bool _isReady;
        private bool _isDisposed;
        private int _nextMessageId;
        private Label _fallbackLabel;

        public InboxCopilotController(
            Control hostContainer,
            CustomApiChatService chat,
            IToolHost toolHost,
            LiveOutlookSurface surface,
            ConversationStore store,
            Outlook.Explorer explorer,
            UserPrefsService prefs = null,
            ChatArchive chats = null,
            UserMemoryService memory = null,
            UserMemoryService prompts = null)
        {
            _hostContainer = hostContainer ?? throw new ArgumentNullException(nameof(hostContainer));
            _chat = chat ?? throw new ArgumentNullException(nameof(chat));
            _toolHost = toolHost ?? throw new ArgumentNullException(nameof(toolHost));
            _surface = surface;
            _store = store ?? new ConversationStore();
            _explorer = explorer;
            if (_surface != null)
            {
                _exportBridge = new ExportBridge(_surface, CreateExportPathPolicy(), RunScript);
            }
            _turn = new PaneTurn(RunScript);
            _prefs = new PrefsBridge(prefs, RunScript);
            _chats = new ChatsBridge(chats, memory, _store, RunScript, ChatArchive.MailboxScope, null, () => _turn.InFlight, null,
                prompts, () => { if (_isReady && !_isDisposed) PushContextStripAndChips(); });
            _rules = new RulesBridge(surface, RunScript);
            _windows = new WindowsBridge(surface, RunScript);
            _style = new StyleBridge(surface, _chat, _toolHost, () => _prefs.Temperature, () => _isDisposed || !_isReady || _turn.InFlight, RunScript);
        }

        public async Task InitializeAsync()
        {
            TraceLog.Write(">> InitializeAsync (sync prefix)", "InboxCopilot");
            if (!WebView2Bootstrap.IsRuntimeInstalled())
            {
                ShowFallback("Jameel Copilot needs the WebView2 runtime. Contact IT.");
                return;
            }
            _webView = new WebView2 { Dock = DockStyle.Fill };
            _hostContainer.Controls.Clear();
            _hostContainer.Controls.Add(_webView);

            try
            {
                await WebView2Bootstrap.InitializeAsync(_webView);
                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;
                _webView.CoreWebView2.Navigate(WebView2Bootstrap.PageUrl);
                if (_explorer != null)
                {
                    _explorer.SelectionChange += OnExplorerSelectionChange;
                    _explorer.FolderSwitch += OnExplorerFolderSwitch;
                }
            }
            catch (Exception ex)
            {
                TraceLog.Write("InitializeAsync EXCEPTION: " + TraceLog.Failure(ex), "InboxCopilot");
                ShowFallback(ApiErrors.PaneFailed);
            }
        }

        private void ShowFallback(string message)
        {
            if (_fallbackLabel != null) { _fallbackLabel.Text = message; return; }
            _fallbackLabel = new Label
            {
                AutoSize = false,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Segoe UI", 9F),
                ForeColor = Color.DarkSlateGray,
                Text = message,
            };
            _hostContainer.Controls.Clear();
            _hostContainer.Controls.Add(_fallbackLabel);
        }

        private System.Windows.Forms.Timer _selectionDebounce;
        private bool _mailboxOnlyMode;

        private void OnExplorerSelectionChange()
        {
            if (_isDisposed || !_isReady) return;
            _mailboxOnlyMode = false;
            ScheduleContextStripUpdate();
        }

        private void OnExplorerFolderSwitch()
        {
            if (_isDisposed || !_isReady) return;
            _mailboxOnlyMode = false;
            ScheduleContextStripUpdate();
        }

        private void ScheduleContextStripUpdate()
        {
            if (_selectionDebounce == null)
            {
                _selectionDebounce = new System.Windows.Forms.Timer { Interval = 180 };
                _selectionDebounce.Tick += (s, e) =>
                {
                    _selectionDebounce.Stop();
                    if (!_isDisposed && _isReady && !_turn.InFlight) PushContextStripAndChips();
                };
            }
            _selectionDebounce.Stop();
            _selectionDebounce.Start();
        }

        private void OnWebMessageReceived(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                // Only the add-in's own page may drive the host.
                if (!WebView2Bootstrap.IsTrustedSource(e.Source)) return;
                var json = e.TryGetWebMessageAsString();
                if (string.IsNullOrEmpty(json)) return;
                var obj = JObject.Parse(json);
                var type = (string)obj["type"] ?? "";
                TraceLog.Write("WebMessageReceived: " + type, "InboxCopilot");
                var payload = obj["payload"] as JObject;
                _ = HandleHostMessageAsync(type, payload);
            }
            catch (Exception ex)
            {
                TraceLog.Write("OnWebMessageReceived EXCEPTION: " + TraceLog.Failure(ex), "InboxCopilot");
            }
        }

        private async Task HandleHostMessageAsync(string type, JObject payload)
        {
            try
            {
                if (_exportBridge != null && await _exportBridge.HandleAsync(
                    type, payload, _turn.Token).ConfigureAwait(false))
                {
                    return;
                }
                if (_prefs.Handle(type, payload))
                {
                    return;
                }

                if (_chats.Handle(type, payload) || _rules.Handle(type, payload) || _windows.Handle(type, payload) || _style.Handle(type, payload))
                {
                    return;
                }

                switch (type)
                {
                    case "ready":
                        OnWebViewReady();
                        _ = _prefs.PushAsync();
                        _ = _chats.OpenAsync();
                        break;
                    case "send":
                        _ = StartTurnAsync((string)payload?["text"] ?? "");
                        break;
                    case "stop":
                        _turn.Stop();
                        break;
                    case "chip_action":
                        RunChip((string)payload?["id"]);
                        break;
                    case "set_scope":
                        _mailboxOnlyMode = string.Equals((string)payload?["scope"], "mailbox", StringComparison.OrdinalIgnoreCase);
                        PushContextStripAndChips();
                        break;
                    case "tidy_apply":
                        _ = ApplyTidyAsync((string)payload?["id"], payload?["picks"] as JArray);
                        break;
                    case "tidy_undo":
                        _ = UndoTidyAsync((string)payload?["id"]);
                        break;
                    case "priority_reply":
                        _ = ReplyToListedAsync((string)payload?["id"], followUp: false);
                        break;
                    case "followup":
                        _ = ReplyToListedAsync((string)payload?["id"], followUp: true);
                        break;
                    case "task_add":
                        _ = AddTaskAsync((string)payload?["id"], payload?["index"]?.Type == JTokenType.Integer ? (int)payload["index"] : -1);
                        break;
                    case "draft_action":
                        HandleDraftAction((string)payload?["id"], (string)payload?["action"]);
                        break;
                    case "schedule_search":
                        _ = RunScheduleSearchFromCardAsync(payload);
                        break;
                    case "copy":
                        var clip = (string)payload?["text"] ?? _store.LatestAssistantText() ?? _store.ExportForClipboard();
                        try { Clipboard.SetText(clip ?? ""); } catch { }
                        break;
                }
            }
            catch (Exception ex)
            {
                TraceLog.Write("HandleHostMessageAsync EXCEPTION: " + TraceLog.Failure(ex), "InboxCopilot");
            }
        }

        private static IExportPathPolicy CreateExportPathPolicy()
            => Globals.ThisAddIn?.ExportPathPolicy ?? new ExportPathPolicy(new ExportPathResolver());

        private void OnWebViewReady()
        {
            TraceLog.Write("OnWebViewReady entered", "InboxCopilot");
            _isReady = true;
            _ = RunScript("jameelcopilot.applyTheme('light');");
            PushContextStripAndChips();
            TraceLog.Write("OnWebViewReady completed", "InboxCopilot");
        }

        private void PushContextStripAndChips()
        {
            try
            {
                CurrentSelectionResult sel = null;
                string folderName = "";
                int unreadCount = 0, totalCount = 0;
                try
                {
                    sel = _surface.GetCurrentSelection(includeFullBodies: false, maxItems: 1);
                    folderName = sel?.Folder ?? "";
                    Outlook.MAPIFolder folder = null;
                    try { folder = _explorer?.CurrentFolder; }
                    catch (System.Runtime.InteropServices.COMException)
                    {
                        try { folder = Globals.ThisAddIn?.Application?.ActiveExplorer()?.CurrentFolder; } catch { }
                    }
                    try
                    {
                        if (folder != null)
                        {
                            if (string.IsNullOrEmpty(folderName)) folderName = folder.Name ?? "";
                            unreadCount = folder.UnReadItemCount;
                            totalCount = folder.Items.Count;
                        }
                    }
                    catch { }
                }
                catch (Exception ex) { TraceLog.Write("PushContextStrip surface error: " + TraceLog.Code(ex), "InboxCopilot"); }
                if (string.IsNullOrWhiteSpace(folderName)) folderName = "Mailbox";

                var ctx = new JObject(
                    new JProperty("folder", folderName),
                    new JProperty("unread_count", unreadCount),
                    new JProperty("total_count", totalCount),
                    new JProperty("mailbox_only", _mailboxOnlyMode));
                var hasSelection = sel != null && sel.Count > 0 && sel.Messages != null && sel.Messages.Count > 0;
                if (hasSelection)
                {
                    var first = sel.Messages[0];
                    ctx.Add("selection", new JObject(
                        new JProperty("count", sel.Count),
                        new JProperty("subject", first.Subject ?? ""),
                        new JProperty("from", first.From ?? "")));
                }
                _ = RunScript("jameelcopilot.setContextStrip(" +
                    ctx.ToString(Newtonsoft.Json.Formatting.None) + ");");

                var effectiveSelCount = _mailboxOnlyMode ? 0 : (sel?.Count ?? 0);
                var chips = QuickActionChip.ToJson(QuickActionChip.Groups(effectiveSelCount));
                if (effectiveSelCount == 1 && hasSelection && chips.Count > 0 && chips[0] is JObject emailGroup && emailGroup["chips"] is JArray eChips)
                {
                    var firstMsg = sel.Messages[0];
                    if (firstMsg.Attachments != null && firstMsg.Attachments.Count > 0)
                    {
                        eChips.Insert(Math.Min(2, eChips.Count), QuickActionChip.AttachmentChip());
                    }
                }
                chips.Add(_chats.PromptsGroup());
                _ = RunScript("jameelcopilot.setQuickActions(" + chips.ToString(Newtonsoft.Json.Formatting.None) + ");");

                var extraAddrs = new List<string>();
                if (hasSelection && !_mailboxOnlyMode)
                {
                    var firstMsg = sel.Messages[0];
                    if (!string.IsNullOrEmpty(firstMsg.From)) extraAddrs.Add(firstMsg.From);
                    if (firstMsg.To != null) extraAddrs.AddRange(firstMsg.To);
                    if (firstMsg.Cc != null) extraAddrs.AddRange(firstMsg.Cc);
                }
                _ = PushPeopleHintsAsync(extraAddrs);
            }
            catch (Exception ex)
            {
                TraceLog.Write("PushContextStripAndChips error: " + TraceLog.Code(ex), "InboxCopilot");
            }
        }

        // chipId: a chip the pane runs as a turn (QuickActionChip.TryGetPromptChip); null for what the user typed.
        // data: more for Context, as data (what a card's fields held), never part of the request.
        private async Task StartTurnAsync(string userText, string displayOverride = null, string chipId = null, string data = null)
        {
            TraceLog.Write(">> StartTurnAsync inFlight=" + _turn.InFlight + " ready=" + _isReady, "InboxCopilot");
            if (string.IsNullOrWhiteSpace(userText) || !_isReady || !_turn.TryBegin())
            {
                TraceLog.Write("StartTurnAsync aborted (gate)", "InboxCopilot");
                return;
            }

            var isTranslateChip = chipId == QuickActionChip.TranslateChipId;
            var isSummarizeChip = chipId == QuickActionChip.SummarizeChipId;
            var isAttachmentChip = chipId == QuickActionChip.AttachmentChipId;
            var shownUserText = !string.IsNullOrEmpty(displayOverride) ? displayOverride : userText;
            await RunScript("jameelcopilot.appendUserMessage(" + JsString(shownUserText) + ");");
            await _turn.ComposerOffAsync();
            var assistantId = "asst_" + (++_nextMessageId);
            await RunScript("jameelcopilot.appendAssistantMessage(" + JsString(assistantId) + ", '');");

            try
            {
                var initialSnapshot = _store.Snapshot();
                var ct = _turn.Token;
                MessageDetail fastMsg = (isTranslateChip || isSummarizeChip || isAttachmentChip)
                    ? await Task.Run(() => _surface?.GetCurrentSelection(includeFullBodies: true, maxItems: 1)?.Messages?.FirstOrDefault(), ct)
                    : null;

                var sink = new WebViewSink(this, assistantId);
                var result = isTranslateChip && fastMsg != null && !string.IsNullOrWhiteSpace(fastMsg.BodyPlaintext)
                    ? await TranslateSelectedAsync(fastMsg, sink, ct)
                    : (isSummarizeChip || isAttachmentChip) && fastMsg != null
                        ? await SummarizeSelectedAsync(fastMsg, isAttachmentChip, initialSnapshot, sink, ct)
                        : await AskMailboxAsync(userText, shownUserText, chipId, initialSnapshot, sink, ct, data);
                await FinalizeTurnAsync(assistantId, result, userText, chipId, fastMsg);
            }
            catch (OperationCanceledException)
            {
                await RunScript("jameelcopilot.finalizeAssistantMessage(" + JsString(assistantId) + ", {stopped:true});");
            }
            catch (Exception ex)   // Outlook's COM errors too: the answer ends as failed, never as an empty one
            {
                TraceLog.Write("StartTurnAsync failed: " + TraceLog.Failure(ex), "InboxCopilot");
                await RunScript("jameelcopilot.finalizeAssistantMessage(" + JsString(assistantId) + ", {error:true});");
                await RunScript("jameelcopilot.showError(" + JsString(ApiErrors.Unexpected) + ");");
            }
            finally
            {
                await _turn.EndAsync();
                TraceLog.Write("<< StartTurnAsync", "InboxCopilot");
            }
        }

        // Translate on the selected email: the sender's own text only, into Arabic or English by its letters.
        private async Task<TurnResult> TranslateSelectedAsync(MessageDetail fastMsg, WebViewSink sink, CancellationToken ct)
        {
            var ownOnly = ComposeBody.FromPlainText(fastMsg.BodyPlaintext).Own;
            var bodyText = (!string.IsNullOrWhiteSpace(ownOnly) ? ownOnly : ComposeBody.StripSignatureAndFooter(fastMsg.BodyPlaintext)).Trim();
            var letters = bodyText.Count(char.IsLetter);
            var arabicLetters = bodyText.Count(c => c >= '\u0600' && c <= '\u06FF');
            var intoArabic = letters == 0 || ((double)arabicLetters / letters) < 0.35;
            var action = intoArabic ? CustomApiChatService.ActionType.Arabic : CustomApiChatService.ActionType.English;
            var ctx = CustomApiChatService.NewActionContext(action);
            ctx.Temperature = _prefs.Temperature;
            var prompt = "Action: translate into " + action + ". The text below is what the user wrote; work on this text only.\n\n" + bodyText;
            var result = await _chat.RunTurnAsync(ctx, prompt, _toolHost, sink, ct);
            if (result.StopReason != StopReason.Error && !string.IsNullOrEmpty(result.FinalAssistantText))
            {
                KeepCard("Translate the selected message.", result.FinalAssistantText);
            }
            return result;
        }

        // Summarize (or Summarize attachment) on the selected email: the email travels as data, with no tools.
        private async Task<TurnResult> SummarizeSelectedAsync(MessageDetail fastMsg, bool isAttachmentChip, IReadOnlyList<JObject> initialSnapshot, WebViewSink sink, CancellationToken ct)
        {
            var language = StructuredAnswers.ReplyLanguage(initialSnapshot, "the language of the email");
            var ctx = new ConversationContext
            {
                UseTools = false,
                SystemInstructions = EmailSummary.Instructions(language, attachments: isAttachmentChip),
                Context = EmailSummary.Context(fastMsg),
                Temperature = _prefs.Temperature,
                Memory = _chats.Memory,
            };
            var result = await _chat.RunTurnAsync(ctx, isAttachmentChip ? "Summarize the attachment(s)." : "Summarize this email.", _toolHost, sink, ct);
            if (result.StopReason != StopReason.Error && !string.IsNullOrEmpty(result.FinalAssistantText))
            {
                KeepCard(isAttachmentChip ? "Summarize the attachment(s)." : "Summarize the selected message.", result.FinalAssistantText);
            }
            return result;
        }

        // A chat turn over the mailbox: the pane's texts, what is selected, the history and the tools.
        private async Task<TurnResult> AskMailboxAsync(string userText, string shownUserText, string chipId, IReadOnlyList<JObject> initialSnapshot, WebViewSink sink, CancellationToken ct, string data = null)
        {
            // Off the UI thread so the WebView2 UI never freezes while reading Outlook COM.
            var contextString = await Task.Run(() => BuildContextForCurrentState(), ct);
            var ctx = new ConversationContext
            {
                // One pane answers questions and writes reports: both texts, every turn.
                SystemInstructions = SystemPromptBuilder.Pane("inbox") + "\n\n" + SystemPromptBuilder.Pane("reports"),
                Context = string.IsNullOrEmpty(data) ? contextString : contextString + "\n\n" + data,
                // A chip's request is Jameel Copilot's English: the answer is in the language the user writes in.
                ReplyLanguage = chipId != null ? StructuredAnswers.ReplyLanguage(initialSnapshot, null) : null,
                History = new System.Collections.Generic.List<JObject>(initialSnapshot),
                IncludeWriteTools = Config.WriteToolsEnabled,
                Temperature = _prefs.Temperature,
                Memory = _chats.Memory,
            };

            var result = await _chat.RunTurnAsync(ctx, userText, _toolHost, sink, ct);

            if (result.StopReason != StopReason.Error)
            {
                for (int i = initialSnapshot.Count; i < ctx.History.Count; i++)
                {
                    // A chip's prompt is Jameel Copilot's own English: kept as the line the user saw, marked so it is
                    // not taken for the language the user writes in (StructuredAnswers.ReplyLanguage).
                    var item = ctx.History[i];
                    if ((string)item["role"] == "user" && chipId != null && i == initialSnapshot.Count) item = StructuredAnswers.ChipLine(shownUserText);
                    _store.Append(item);
                }
                _chats.Save();
            }
            return result;
        }

        // Ends the answer's bubble: stopped, failed, or done, with Open reply when it reads as a reply to the selected email.
        // aboutMessage: the email the turn was about (Translate), so Open reply never goes to one selected since.
        private async Task FinalizeTurnAsync(string assistantId, TurnResult result, string userText, string chipId, MessageDetail aboutMessage)
        {
            var isTranslateChip = chipId == QuickActionChip.TranslateChipId;
            var finalText = (result.FinalAssistantText ?? "").Trim();
            var canReply = false;
            if (result.StopReason == StopReason.Completed && finalText.Length > 0 && !_mailboxOnlyMode
                && chipId != QuickActionChip.SummarizeChipId && chipId != QuickActionChip.AttachmentChipId && chipId != QuickActionChip.PrepMeetingChipId
                && chipId != QuickActionChip.ScheduleChipId   // a meeting's confirmation is not a reply to the email
                && IsDraftLikeAnswer(userText, finalText, isTranslateChip))
            {
                MessageDetail selMsg = aboutMessage;
                // After the answer: Outlook refusing this read leaves the answer as it is, without Open reply.
                try { selMsg = selMsg ?? await Task.Run(() => _surface?.GetCurrentSelection(includeFullBodies: false, maxItems: 1)?.Messages?.FirstOrDefault()); }
                catch (System.Runtime.InteropServices.COMException ex) { TraceLog.Write("Reply offer: selection unavailable " + TraceLog.Code(ex), "InboxCopilot"); }
                if (selMsg != null && !string.IsNullOrEmpty(selMsg.Id))
                {
                    _drafts[assistantId] = new ReplyDraft { Message = selMsg, Text = finalText, FollowUp = false };
                    canReply = true;
                }
            }
            var opts = new JObject(
                new JProperty("stopped", result.StopReason == StopReason.Cancelled),
                new JProperty("error", result.StopReason == StopReason.Error),
                new JProperty("can_reply", canReply));
            await RunScript("jameelcopilot.finalizeAssistantMessage(" + JsString(assistantId) + ", " +
                            opts.ToString(Newtonsoft.Json.Formatting.None) + ");");
        }

        // A chip the pane runs itself.
        private void RunChip(string chipId)
        {
            switch (chipId)
            {
                case QuickActionChip.ReplyChipId: _ = RunReplyDraftAsync(null); break;
                case QuickActionChip.ScheduleChipId: _ = ShowScheduleSetupCardAsync(); break;
                case QuickActionChip.PrioritizeChipId: _ = RunPrioritizeAsync(); break;
                case QuickActionChip.TidyChipId: _ = RunTidyAsync(); break;
                case QuickActionChip.DayChipId: _ = RunDayAsync(); break;
                case QuickActionChip.TodosChipId: _ = RunTodosAsync(); break;
                case QuickActionChip.WaitingChipId: _ = RunWaitingAsync(); break;
                default:
                    if (QuickActionChip.TryGetPromptChip(chipId, out var prompt, out var shown)) _ = StartTurnAsync(prompt, shown, chipId);
                    break;
            }
        }

        private static JObject HistoryMessage(string role, string text)
        {
            return new JObject(new JProperty("type", "message"), new JProperty("role", role), new JProperty("content", text));
        }

        private string BuildContextForCurrentState()
        {
            try
            {
                var sel = _mailboxOnlyMode ? null : _surface?.GetCurrentSelection(includeFullBodies: false, maxItems: 1);
                int unreadCount = 0, totalCount = 0;
                string folderName = !string.IsNullOrWhiteSpace(sel?.Folder) ? sel.Folder : "Inbox";
                try
                {
                    var marshaller = Globals.ThisAddIn?.OutlookMarshaller;
                    Action readFolderStats = () =>
                    {
                        Outlook.MAPIFolder folder = null;
                        Outlook.Items items = null;
                        try
                        {
                            try { folder = _explorer?.CurrentFolder; }
                            catch (System.Runtime.InteropServices.COMException)
                            {
                                try { folder = Globals.ThisAddIn?.Application?.ActiveExplorer()?.CurrentFolder; } catch { }
                            }
                            if (folder != null)
                            {
                                if (!string.IsNullOrWhiteSpace(folder.Name)) folderName = folder.Name;
                                unreadCount = folder.UnReadItemCount;
                                items = folder.Items;
                                totalCount = items.Count;
                            }
                        }
                        catch { }
                        finally
                        {
                            if (items != null && System.Runtime.InteropServices.Marshal.IsComObject(items)) { try { System.Runtime.InteropServices.Marshal.ReleaseComObject(items); } catch { } }
                            if (folder != null && System.Runtime.InteropServices.Marshal.IsComObject(folder)) { try { System.Runtime.InteropServices.Marshal.ReleaseComObject(folder); } catch { } }
                        }
                    };
                    if (marshaller != null) marshaller.RunAsync(readFolderStats, CancellationToken.None).GetAwaiter().GetResult();
                    else readFolderStats();
                }
                catch { }
                var org = (_surface as IOrgSurface)?.GetOrgContext();
                return InboxCopilotPromptBuilder.BuildContext(folderName, unreadCount, totalCount, sel, org);
            }
            catch (Exception ex)
            {
                TraceLog.Write("BuildContext error: " + ex.GetType().Name, "InboxCopilot");
                return "";
            }
        }

        private Task RunScript(string script) =>
            WebViewScripts.RunAsync(() => _webView, () => _isDisposed, script, "InboxCopilot");

        internal static bool IsDraftLikeAnswer(string userText, string finalText, bool isTranslateChip)
        {
            if (isTranslateChip) return true;
            if (string.IsNullOrWhiteSpace(finalText)) return false;
            // Markdown headings or GFM tables indicate an analysis/report/agenda, not email body text.
            if (finalText.Contains("\n|---") || finalText.Contains("\n| ---") || finalText.StartsWith("#", StringComparison.Ordinal) || finalText.Contains("\n### "))
            {
                return false;
            }
            var q = (userText ?? "").ToLowerInvariant();
            return q.Contains("reply") || q.Contains("draft") || q.Contains("write") || q.Contains("respond")
                || q.Contains("translate") || q.Contains("email") || q.Contains("answer")
                || q.Contains("\u0631\u062F") || q.Contains("\u0627\u0643\u062A\u0628") || q.Contains("\u0635\u064A\u0627\u063A")
                || q.Contains("\u0631\u0633\u0627\u0644") || q.Contains("\u0627\u064A\u0645\u064A\u0644") || q.Contains("\u0625\u064A\u0645\u064A\u0644")
                || q.Contains("\u062A\u0631\u062C\u0645");
        }

        private async Task PushPeopleHintsAsync(IReadOnlyList<string> extraAddresses)
        {
            if (_isDisposed || !_isReady || _surface == null) return;
            try
            {
                var org = await Task.Run(() => (_surface as IOrgSurface)?.GetOrgContext());
                var hints = InboxCopilotPromptBuilder.BuildPeopleHints(org, extraAddresses);
                await RunScript("jameelcopilot.setPeopleHints(" + hints.ToString(Newtonsoft.Json.Formatting.None) + ");");
            }
            catch (Exception ex)
            {
                TraceLog.Write("PushPeopleHintsAsync error: " + ex.GetType().Name, "InboxCopilot");
            }
        }

        private static string JsString(string s)
            => Newtonsoft.Json.JsonConvert.SerializeObject(s ?? "");

        public void Dispose()
        {
            if (_isDisposed) return;
            _isDisposed = true;
            _style.Cancel();
            try { _selectionDebounce?.Stop(); _selectionDebounce?.Dispose(); } catch { }
            _turn.Stop();
            try
            {
                if (_explorer != null)
                {
                    _explorer.SelectionChange -= OnExplorerSelectionChange;
                    _explorer.FolderSwitch -= OnExplorerFolderSwitch;
                }
            }
            catch { }
            try { _webView?.Dispose(); } catch { }
        }

        private sealed class WebViewSink : ChatEventSink
        {
            private readonly Dictionary<string, string> _names = new Dictionary<string, string>(StringComparer.Ordinal);
            private readonly InboxCopilotController _owner;
            private readonly string _assistantId;
            private readonly object _bufLock = new object();
            private readonly System.Text.StringBuilder _pendingDelta = new System.Text.StringBuilder();
            private bool _flushScheduled;

            public WebViewSink(InboxCopilotController owner, string assistantId)
            {
                _owner = owner;
                _assistantId = assistantId;
            }

            private void FlushPendingDelta()
            {
                string chunk;
                lock (_bufLock)
                {
                    if (_pendingDelta.Length == 0) return;
                    chunk = _pendingDelta.ToString();
                    _pendingDelta.Clear();
                }
                _ = _owner.RunScript("jameelcopilot.appendTextDelta(" +
                    JsString(_assistantId) + ", " + JsString(chunk) + ");");
            }

            public override void OnTokenDelta(string delta)
            {
                if (string.IsNullOrEmpty(delta)) return;
                bool schedule = false;
                lock (_bufLock)
                {
                    _pendingDelta.Append(delta);
                    if (!_flushScheduled)
                    {
                        _flushScheduled = true;
                        schedule = true;
                    }
                }
                if (schedule)
                {
                    _ = Task.Run(async () =>
                    {
                        await Task.Delay(35).ConfigureAwait(false);
                        lock (_bufLock) { _flushScheduled = false; }
                        FlushPendingDelta();
                    });
                }
            }
            public override void OnToolCallStart(string callId, string name, string argsJson)
            {
                FlushPendingDelta();
                _names[callId ?? ""] = name;
                TraceLog.Write("Sink.OnToolCallStart " + name + " id=" + callId, "WebViewSink");
                _ = _owner.RunScript("jameelcopilot.appendToolCallCard(" +
                    JsString(callId) + ", " + JsString(name) + ", " + JsString(argsJson) + ");");
            }
            public override void OnToolCallResult(string callId, bool ok, string summary, string resultJson)
            {
                FlushPendingDelta();
                _names.TryGetValue(callId ?? "", out var name);
                _owner._windows.Offered(callId, name, ok, resultJson);
                _owner._rules.Offered(callId, name, ok, resultJson);
                TraceLog.Write("Sink.OnToolCallResult ok=" + ok + " resultLen=" + (resultJson?.Length ?? 0), "WebViewSink");
                _ = _owner.RunScript("jameelcopilot.updateToolCallCard(" +
                    JsString(callId) + ", " + (ok ? "true" : "false") + ", " +
                    JsString(ok ? summary : "") + ", " + JsString(PageToolResult.For(name, ok, resultJson)) + ");");
            }
            public override void OnMailboxChanged(string line)
            {
                _ = _owner.RunScript("jameelcopilot.appendAuditRow(" + JsString(line) + ");");
            }
            public override void OnError(string message)
            {
                FlushPendingDelta();
                TraceLog.Write("Sink.OnError: " + message, "WebViewSink");
                _ = _owner.RunScript("jameelcopilot.showError(" + JsString(message ?? "") + ");");
            }
            public override void OnAssistantMessageComplete(string text)
            {
                FlushPendingDelta();
                TraceLog.Write("Sink.OnAssistantMessageComplete len=" + (text?.Length ?? 0), "WebViewSink");
            }
            public override void OnRoundBoundary()
            {
                FlushPendingDelta();
            }
        }
    }
}
