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
using Outlook = Microsoft.Office.Interop.Outlook;

namespace JameelCopilot.TaskPane.Chat
{
    /// <summary>
    /// Owns the Chat tab's WebView2 lifecycle and the JS&#x2194;C# bridge that
    /// wires user input into <see cref="CustomApiChatService.RunTurnAsync"/>.
    /// It also writes and edits the email itself (chips and the Draft
    /// button), showing each result as a draft card.
    /// Per-Inspector instance, constructed by <see cref="AITaskPane"/> after
    /// <see cref="AITaskPane.Bind"/> hands it the tool host + surface.
    /// </summary>
    public sealed partial class ChatController : IDisposable
    {
        private readonly Control _hostContainer;
        private readonly CustomApiChatService _chat;
        private readonly IToolHost _toolHost;
        private readonly LiveOutlookSurface _surface;
        private readonly ConversationStore _store;
        private readonly ExportBridge _exportBridge;
        private readonly PrefsBridge _prefs;
        private readonly ChatsBridge _chats;
        private readonly RulesBridge _rules;
        private readonly WindowsBridge _windows;
        private readonly StyleBridge _style;
        private readonly Outlook.Inspector _inspector;

        private WebView2 _webView;
        private CancellationTokenSource _activeCts;
        private bool _isReady;
        private bool _isDisposed;
        private bool _turnInFlight;
        private int _nextMessageId;
        private Label _fallbackLabel;

        public ChatController(
            Control hostContainer,
            CustomApiChatService chat,
            IToolHost toolHost,
            LiveOutlookSurface surface,
            ConversationStore store,
            UserPrefsService prefs = null,
            ChatArchive chats = null,
            UserMemoryService memory = null,
            string scope = null,
            string title = null,
            Outlook.Inspector inspector = null,
            UserMemoryService prompts = null)
        {
            _hostContainer = hostContainer ?? throw new ArgumentNullException(nameof(hostContainer));
            _chat = chat ?? throw new ArgumentNullException(nameof(chat));
            _toolHost = toolHost ?? throw new ArgumentNullException(nameof(toolHost));
            _surface = surface;
            _store = store ?? new ConversationStore();
            if (_surface != null)
            {
                _exportBridge = new ExportBridge(_surface, CreateExportPathPolicy(), RunScript);
            }
            _prefs = new PrefsBridge(prefs, RunScript);
            _chats = new ChatsBridge(chats, memory, _store, RunScript, scope, title, () => _turnInFlight, null,
                prompts, () => { if (_isReady && !_isDisposed) PushContextStripFromSurface(); });
            _rules = new RulesBridge(surface, RunScript);
            _windows = new WindowsBridge(surface, RunScript);
            _style = new StyleBridge(surface, _chat, _toolHost, () => _prefs.Temperature, () => _isDisposed || !_isReady || _turnInFlight, RunScript);
            _inspector = inspector;
        }

        /// <summary>
        /// Initialize the WebView2, extract WebUI resources, wire bridge.
        /// Awaited by <see cref="AITaskPane.Bind"/>. On failure, leaves a
        /// friendly fallback label on the tab.
        /// </summary>
        public async Task InitializeAsync()
        {
            TraceLog.Write(">> InitializeAsync (sync prefix)", "ChatController");
            if (!WebView2Bootstrap.IsRuntimeInstalled())
            {
                TraceLog.Write("WebView2 runtime NOT installed; showing fallback", "ChatController");
                ShowFallback("Jameel Copilot needs the WebView2 runtime. Contact IT.");
                return;
            }
            TraceLog.Write("WebView2 runtime detected; constructing WebView2 control", "ChatController");

            _webView = new WebView2 { Dock = DockStyle.Fill };
            TraceLog.Write("WebView2 control constructed", "ChatController");
            _hostContainer.Controls.Clear();
            _hostContainer.Controls.Add(_webView);
            TraceLog.Write("WebView2 control added to host container; about to await Bootstrap.InitializeAsync", "ChatController");

            try
            {
                await WebView2Bootstrap.InitializeAsync(_webView);
                TraceLog.Write("Bootstrap.InitializeAsync awaited OK", "ChatController");
                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;
                TraceLog.Write("WebMessageReceived subscribed; navigating", "ChatController");
                _webView.CoreWebView2.Navigate(WebView2Bootstrap.PageUrl);
                TraceLog.Write("Navigate called", "ChatController");
            }
            catch (Exception ex)
            {
                TraceLog.Write("InitializeAsync EXCEPTION: " + TraceLog.Failure(ex), "ChatController");
                System.Diagnostics.Debug.WriteLine("ChatController.InitializeAsync: " + ex);
                ShowFallback(ApiErrors.PaneFailed);
            }
        }

        private void ShowFallback(string message)
        {
            if (_fallbackLabel != null)
            {
                _fallbackLabel.Text = message;
                return;
            }
            _fallbackLabel = new Label
            {
                AutoSize = false,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Segoe UI", 9F),
                ForeColor = Color.DarkSlateGray,
                Text = message
            };
            _hostContainer.Controls.Clear();
            _hostContainer.Controls.Add(_fallbackLabel);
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
                TraceLog.Write("WebMessageReceived: " + type, "ChatController");
                var payload = obj["payload"] as JObject;
                _ = HandleHostMessageAsync(type, payload);
            }
            catch (Exception ex)
            {
                TraceLog.Write("OnWebMessageReceived EXCEPTION: " + TraceLog.Failure(ex), "ChatController");
                System.Diagnostics.Debug.WriteLine("ChatController bridge parse error: " + ex);
            }
        }

        private async Task HandleHostMessageAsync(string type, JObject payload)
        {
            try
            {
                if (_exportBridge != null && await _exportBridge.HandleAsync(
                    type, payload, _activeCts?.Token ?? CancellationToken.None).ConfigureAwait(false))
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
                        try { _activeCts?.Cancel(); } catch { }
                        break;
                    case "chip_action":
                        if ((string)payload?["id"] == ComposeChips.ReviewChipId) _ = RunReviewAsync();
                        else if (ComposeChips.TryParse((string)payload?["id"], out var chipAction)) _ = RunDraftAsync(chipAction, "");
                        break;
                    case "review_apply":
                        ApplyReview((string)payload?["id"], payload?["picks"] as JArray);
                        break;
                    case "draft":
                        _ = RunDraftAsync(CustomApiChatService.ActionType.Draft, (string)payload?["text"] ?? "");
                        break;
                    case "draft_action":
                        HandleDraftAction((string)payload?["id"], (string)payload?["action"]);
                        break;
                    case "insert_text":
                        InsertAnswer((string)payload?["text"]);
                        break;
                    case "schedule_search":
                        _ = StartTurnAsync("Schedule meeting \"" + ((string)payload?["subject"] ?? "Meeting") + "\" for " + ((string)payload?["duration"] ?? "60") + " minutes.");
                        break;
                    case "copy":
                        var clip = (string)payload?["text"] ?? _store.LatestAssistantText() ?? _store.ExportForClipboard();
                        try { Clipboard.SetText(clip ?? ""); } catch { /* clipboard occasionally throws on Outlook */ }
                        break;
                }
            }
            catch (Exception ex)
            {
                TraceLog.Write("HandleHostMessageAsync EXCEPTION: " + TraceLog.Failure(ex), "ChatController");
            }
        }

        private static IExportPathPolicy CreateExportPathPolicy()
            => Globals.ThisAddIn?.ExportPathPolicy ?? new ExportPathPolicy(new ExportPathResolver());

        private void OnWebViewReady()
        {
            TraceLog.Write("OnWebViewReady entered", "ChatController");
            _isReady = true;
            _ = RunScript("jameelcopilot.applyTheme('light');");
            _ = RunScript("jameelcopilot.setComposeMode(true);");
            PushContextStripFromSurface();
            TraceLog.Write("OnWebViewReady completed", "ChatController");
        }

        private void PushContextStripFromSurface()
        {
            if (_surface == null) { TraceLog.Write("PushContextStrip: _surface is null", "ChatController"); return; }
            try
            {
                TraceLog.Write(">> PushContextStrip calling GetCurrentComposeState", "ChatController");
                var state = _surface.GetCurrentComposeState(includeFullBody: false);
                TraceLog.Write("<< PushContextStrip GetCurrentComposeState returned", "ChatController");
                var isReply = !string.IsNullOrWhiteSpace(state?.QuotedPlaintext);
                var ctx = new JObject(
                    new JProperty("subject", state?.Subject ?? ""),
                    new JProperty("recipients", new JArray((state?.ToRecipients ?? new string[0]).Take(3))),
                    new JProperty("thread", isReply ? "Jameel Copilot writes as you and leaves your signature alone." : ""));
                _ = RunScript("jameelcopilot.setContextStrip(" + ctx.ToString(Newtonsoft.Json.Formatting.None) + ");");
                var chips = ComposeChips.Groups(isReply);
                chips.Add(_chats.PromptsGroup());
                _ = RunScript("jameelcopilot.setQuickActions(" + chips.ToString(Newtonsoft.Json.Formatting.None) + ");");

                var extraAddrs = new List<string>();
                if (state?.ToRecipients != null) extraAddrs.AddRange(state.ToRecipients);
                if (state?.CcRecipients != null) extraAddrs.AddRange(state.CcRecipients);
                _ = PushPeopleHintsAsync(extraAddrs);
            }
            catch (Exception ex)
            {
                TraceLog.Write("PushContextStrip EXCEPTION: " + TraceLog.Failure(ex), "ChatController");
                System.Diagnostics.Debug.WriteLine("PushContextStrip error: " + ex);
            }
        }

        private async Task StartTurnAsync(string userText)
        {
            TraceLog.Write(">> StartTurnAsync inFlight=" + _turnInFlight + " ready=" + _isReady, "ChatController");
            if (_turnInFlight || string.IsNullOrWhiteSpace(userText) || !_isReady)
            {
                TraceLog.Write("StartTurnAsync aborted (gate)", "ChatController");
                return;
            }
            _turnInFlight = true;
            _activeCts = new CancellationTokenSource();

            await RunScript("jameelcopilot.appendUserMessage(" + JsString(userText) + ");");
            await RunScript("jameelcopilot.setComposerEnabled(false, true);");
            var assistantId = "asst_" + (++_nextMessageId);
            await RunScript("jameelcopilot.appendAssistantMessage(" + JsString(assistantId) + ", '');");

            try
            {
                // RunTurnAsync mutates context.History in place (adds the user
                // message, then assistant/function-call/output items). We start
                // with a snapshot of the existing store, let the turn evolve it,
                // and then sync the diff back into the store at the end.
                var initialSnapshot = _store.Snapshot();
                var composeContext = await Task.Run(() => BuildComposeContext(), _activeCts.Token);
                var memoryBlock = _chats.Memory;
                var ctx = new ConversationContext
                {
                    SystemInstructions = SystemPromptBuilder.Pane("compose"),
                    Context = composeContext,
                    History = new System.Collections.Generic.List<JObject>(initialSnapshot),
                    IncludeWriteTools = Config.WriteToolsEnabled,
                    Temperature = _prefs.Temperature,
                    Memory = memoryBlock,
                };

                var sink = new WebViewSink(this, assistantId);
                var result = await _chat.RunTurnAsync(ctx, userText, _toolHost, sink, _activeCts.Token);

                // Sync newly-appended items (user msg + assistant + tool round-
                // trips) back into the store so the next turn starts from the
                // updated history. Skip on Error so a failed turn does not
                // pollute the conversation history.
                if (result.StopReason != StopReason.Error)
                {
                    for (int i = initialSnapshot.Count; i < ctx.History.Count; i++)
                    {
                        _store.Append(ctx.History[i]);
                    }
                    _chats.Save();
                }

                var opts = new JObject(
                    new JProperty("stopped", result.StopReason == StopReason.Cancelled),
                    new JProperty("error", result.StopReason == StopReason.Error));
                await RunScript("jameelcopilot.finalizeAssistantMessage(" + JsString(assistantId) + ", " +
                                opts.ToString(Newtonsoft.Json.Formatting.None) + ");");
            }
            catch (OperationCanceledException)
            {
                await RunScript("jameelcopilot.finalizeAssistantMessage(" + JsString(assistantId) +
                                ", {stopped:true});");
            }
            catch (Exception ex)
            {
                TraceLog.Write("StartTurnAsync failed: " + TraceLog.Failure(ex), "ChatController");
                await RunScript("jameelcopilot.finalizeAssistantMessage(" + JsString(assistantId) + ", {error:true});");
                await RunScript("jameelcopilot.showError(" + JsString(ApiErrors.Unexpected) + ");");
            }
            finally
            {
                _turnInFlight = false;
                _activeCts?.Dispose();
                _activeCts = null;
                await RunScript("jameelcopilot.setComposerEnabled(true, false);");
                TraceLog.Write("<< StartTurnAsync", "ChatController");
            }
        }

        private static JObject HistoryMessage(string role, string text)
        {
            return new JObject(new JProperty("type", "message"), new JProperty("role", role), new JProperty("content", text));
        }

        // What the compose window holds right now. It goes to the model as context (data).
        private string BuildComposeContext()
        {
            try
            {
                var state = _surface?.GetCurrentComposeState(includeFullBody: false);
                var composeCtx = ComposePrompt.Context(state, includeDraft: true);
                var orgBlock = InboxCopilot.InboxCopilotPromptBuilder.FormatOrgContext((_surface as IOrgSurface)?.GetOrgContext());
                return string.IsNullOrEmpty(orgBlock) ? composeCtx : (orgBlock + "\n\n" + composeCtx).Trim();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("BuildComposeContext error: " + ex);
                return "";
            }
        }

        private Task RunScript(string script) =>
            WebViewScripts.RunAsync(() => _webView, () => _isDisposed, script, "ChatController");

        private async Task PushPeopleHintsAsync(IReadOnlyList<string> extraAddresses)
        {
            if (_isDisposed || !_isReady || _surface == null) return;
            try
            {
                var org = await Task.Run(() => (_surface as IOrgSurface)?.GetOrgContext());
                var hints = InboxCopilot.InboxCopilotPromptBuilder.BuildPeopleHints(org, extraAddresses);
                await RunScript("jameelcopilot.setPeopleHints(" + hints.ToString(Newtonsoft.Json.Formatting.None) + ");");
            }
            catch (Exception ex)
            {
                TraceLog.Write("PushPeopleHintsAsync error: " + ex.GetType().Name, "ChatController");
            }
        }

        // JSON-encode a string for safe inlining inside an ExecuteScriptAsync
        // call. Newtonsoft handles quote / backslash / control characters.
        private static string JsString(string s)
        {
            return Newtonsoft.Json.JsonConvert.SerializeObject(s ?? "");
        }

        public void Dispose()
        {
            if (_isDisposed) return;
            _isDisposed = true;
            _style.Cancel();
            try { _activeCts?.Cancel(); } catch { }
            try { _webView?.Dispose(); } catch { }
        }

        /// <summary>
        /// Streams ChatEventSink callbacks back into the WebView2 surface via
        /// ExecuteScriptAsync. Fire-and-forget; failures are swallowed and
        /// logged because the chat loop should not stall on UI hiccups.
        /// </summary>
        private sealed class WebViewSink : ChatEventSink
        {
            private readonly Dictionary<string, string> _names = new Dictionary<string, string>(StringComparer.Ordinal);
            private readonly ChatController _owner;
            private readonly string _assistantId;
            public WebViewSink(ChatController owner, string assistantId)
            {
                _owner = owner;
                _assistantId = assistantId;
            }
            public override void OnTokenDelta(string delta)
            {
                TraceLog.Write("Sink.OnTokenDelta len=" + (delta?.Length ?? 0), "WebViewSink");
                _ = _owner.RunScript(
                    "jameelcopilot.appendTextDelta(" +
                    JsString(_assistantId) + ", " + JsString(delta) + ");");
            }
            public override void OnToolCallStart(string callId, string name, string argsJson)
            {
                _names[callId ?? ""] = name;
                TraceLog.Write("Sink.OnToolCallStart " + name + " id=" + callId, "WebViewSink");
                _ = _owner.RunScript(
                    "jameelcopilot.appendToolCallCard(" +
                    JsString(callId) + ", " + JsString(name) + ", " + JsString(argsJson) + ");");
            }
            public override void OnToolCallResult(string callId, bool ok, string summary, string resultJson)
            {
                _names.TryGetValue(callId ?? "", out var name);
                _owner._windows.Offered(callId, name, ok, resultJson);
                _owner._rules.Offered(callId, name, ok, resultJson);
                TraceLog.Write("Sink.OnToolCallResult ok=" + ok + " id=" + callId, "WebViewSink");
                _ = _owner.RunScript(
                    "jameelcopilot.updateToolCallCard(" +
                    JsString(callId) + ", " + (ok ? "true" : "false") + ", " +
                    JsString(summary) + ", " + JsString(PageToolResult.For(name, ok, resultJson)) + ");");
            }
            public override void OnMailboxChanged(string line)
            {
                _ = _owner.RunScript("jameelcopilot.appendAuditRow(" + JsString(line) + ");");
            }
            public override void OnError(string message)
            {
                TraceLog.Write("Sink.OnError: " + message, "WebViewSink");
                _ = _owner.RunScript("jameelcopilot.showError(" + JsString(message ?? "") + ");");
            }
            public override void OnAssistantMessageComplete(string text)
            {
                TraceLog.Write("Sink.OnAssistantMessageComplete len=" + (text?.Length ?? 0), "WebViewSink");
            }
            public override void OnRoundBoundary()
            {
                TraceLog.Write("Sink.OnRoundBoundary", "WebViewSink");
            }
        }
    }
}
