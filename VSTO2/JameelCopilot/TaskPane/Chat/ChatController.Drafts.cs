using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using JameelCopilot.Diagnostics;
using JameelCopilot.Services;
using JameelCopilot.Services.Chat;
using JameelCopilot.Services.Tools;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace JameelCopilot.TaskPane.Chat
{
    // The chips' drafts (Formal, Shorten, Draft...), their card's buttons, Insert into email,
    // and the one way the pane changes the email (ChangeEmail, on the UI thread).
    public sealed partial class ChatController
    {
        private readonly Dictionary<string, Draft> _drafts = new Dictionary<string, Draft>(StringComparer.Ordinal);

        // -- writing the email ---------------------------------------------

        // A draft the page shows as a card. Its text is kept here: what goes
        // into the email is what Jameel Copilot wrote, not what the page sends back.
        private sealed class Draft
        {
            public CustomApiChatService.ActionType Action;
            public string Instructions;
            public string Text;
            public ComposeSelection Selection;   // set when the draft is for the selected text only
        }

        // -- the selection --------------------------------------------------

        private T OnUi<T>(Func<T> read, T failed)
        {
            try
            {
                return _hostContainer.InvokeRequired ? (T)_hostContainer.Invoke(read) : read();
            }
            catch (Exception ex)
            {
                TraceLog.Write("OnUi failed: " + ex.GetType().Name, "ChatController");
                return failed;
            }
        }

        /// <summary>
        /// Runs one writing action (a chip, or Draft with typed instructions)
        /// and shows the result as a draft card. Nothing reaches the email
        /// until the user presses one of the card's buttons.
        /// </summary>
        private async Task RunDraftAsync(CustomApiChatService.ActionType action, string instructions, ComposeSelection selection = null)
        {
            if (_turnInFlight || !_isReady) return;

            // What the user typed, apart from their signature and the message being replied to.
            var compose = await Task.Run(() => _surface?.GetCurrentComposeState(includeFullBody: true));

            // An edit with text selected in the user's own part works on that text only.
            var isEdit = action != CustomApiChatService.ActionType.Draft && action != CustomApiChatService.ActionType.Custom
                && !string.IsNullOrWhiteSpace(compose?.BodyPlaintext);
            if (isEdit && selection == null && _inspector != null)
            {
                selection = OnUi(() => ComposeDocument.ReadSelection(_inspector), null);
            }
            if (!isEdit) selection = null;
            if (selection != null) compose = ComposePrompt.WithOwnText(compose, selection.Text);
            var problem = ComposePrompt.Problem(action, compose);
            if (problem != null)
            {
                await RunScript("jameelcopilot.appendAuditRow(" + JsString(problem) + ");");
                return;
            }

            _turnInFlight = true;
            _activeCts = new CancellationTokenSource();
            var writesReply = ComposePrompt.WritesReply(action, compose);
            var hasOwnText = !string.IsNullOrWhiteSpace(compose?.BodyPlaintext);
            var id = "draft_" + (++_nextMessageId);
            await RunScript("jameelcopilot.setComposerEnabled(false, true);");
            var title = ComposeChips.DraftTitle(action, writesReply) + (selection != null ? " (selected text)" : "");
            await RunScript("jameelcopilot.beginDraft(" + JsString(id) + ", " + JsString(title) + ");");

            try
            {
                var ctx = CustomApiChatService.NewActionContext(action);
                ctx.SystemInstructions = ComposePrompt.Instructions(action, compose);
                ctx.Context = ComposePrompt.Context(compose, includeDraft: false);
                ctx.Temperature = _prefs.Temperature;
                ctx.Memory = _chats.Memory;
                var userMessage = ComposePrompt.UserMessage(action, compose, instructions ?? "");

                var result = await _chat.RunTurnAsync(ctx, userMessage, _toolHost, new WebViewSink(this, id), _activeCts.Token);
                var text = (result.FinalAssistantText ?? "").Trim();

                if (result.StopReason != StopReason.Completed || text.Length == 0)
                {
                    await RunScript(ComposeChips.FinalizeScript(id, ComposeChips.DiscardOnly(),
                        result.StopReason == StopReason.Cancelled ? "stopped" : "not finished", null, result.StopReason == StopReason.Error));
                    return;
                }

                _drafts[id] = new Draft { Action = action, Instructions = instructions, Text = text, Selection = selection };
                // The chat keeps what was asked and what Jameel Copilot wrote, so "make it shorter" has something to work on.
                var asked = ComposeChips.Asked(action, writesReply, instructions);
                // A chip pressed with nothing typed says it in Jameel Copilot's words: a chip line.
                _store.Append(action != CustomApiChatService.ActionType.Draft && string.IsNullOrWhiteSpace(instructions)
                    ? StructuredAnswers.ChipLine(asked)
                    : HistoryMessage("user", asked));
                _store.Append(HistoryMessage("assistant", text));
                _chats.Save();
                await RunScript(ComposeChips.FinalizeScript(id,
                    selection != null ? ComposeChips.SelectionButtons() : ComposeChips.DraftButtons(hasOwnText), "not in the email yet",
                    writesReply ? ComposePrompt.WroteReply : null, false));
            }
            catch (OperationCanceledException)
            {
                await RunScript(ComposeChips.FinalizeScript(id, ComposeChips.DiscardOnly(), "stopped", null, false));
            }
            catch (Exception ex)
            {
                TraceLog.Write("RunDraftAsync failed: " + ex.GetType().Name, "ChatController");
                await RunScript(ComposeChips.FinalizeScript(id, ComposeChips.DiscardOnly(), "not finished", null, true));
            }
            finally
            {
                _turnInFlight = false;
                _activeCts?.Dispose();
                _activeCts = null;
                await RunScript("jameelcopilot.setComposerEnabled(true, false);");
            }
        }

        // A button on a draft card.
        private void HandleDraftAction(string id, string what)
        {
            if (id == null || !_drafts.TryGetValue(id, out var draft)) return;
            switch (what)
            {
                case "insert":
                    MarkDraft(id, ChangeEmail(inspector => ComposeDocument.InsertAtTop(inspector, draft.Text)), "in the email");
                    break;
                case "replace":
                    MarkDraft(id, ChangeEmail(inspector => ComposeDocument.ReplaceOwnText(inspector, draft.Text)), "replaced your text");
                    break;
                case "replace_selection":
                    var replaced = ChangeEmail(inspector => ComposeDocument.ReplaceSelection(inspector, draft.Selection, draft.Text));
                    _ = RunScript(ComposeChips.MarkScript(id, replaced, "replaced the selected text",
                        "the selected text changed since; select it again and press the chip"));
                    break;
                case "regenerate":
                    _ = RunDraftAsync(draft.Action, draft.Instructions, draft.Selection);
                    break;
                case "discard":
                    _drafts.Remove(id);
                    break;
            }
        }

        private void MarkDraft(string id, bool done, string where)
        {
            _ = RunScript(ComposeChips.MarkScript(id, done, where, "could not reach the email; copy the text instead"));
        }

        // An answer in the chat that the user wants in the email as it is.
        private void InsertAnswer(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return;
            var done = ChangeEmail(inspector => ComposeDocument.InsertAtTop(inspector, text));
            _ = RunScript("jameelcopilot.appendAuditRow(" +
                          JsString(done ? "Inserted at the top of the email." : "Could not reach the email. Copy the text instead.") + ");");
        }

        // Text goes into the email through its editor, on the UI thread, so the
        // signature and the quoted message stay exactly as they are.
        private bool ChangeEmail(Func<Outlook.Inspector, bool> change)
        {
            try
            {
                if (_inspector == null) return false;
                return _hostContainer.InvokeRequired
                    ? (bool)_hostContainer.Invoke(new Func<bool>(() => change(_inspector)))
                    : change(_inspector);
            }
            catch (Exception ex)
            {
                // A window that was closed, or an editor that is not there.
                TraceLog.Write("ChangeEmail failed: " + ex.GetType().Name, "ChatController");
                return false;
            }
        }
    }
}
