using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using JameelCopilot.Diagnostics;
using JameelCopilot.Services;
using JameelCopilot.Services.Chat;
using JameelCopilot.Services.Tools;
using JameelCopilot.TaskPane.Chat;

namespace JameelCopilot.TaskPane.InboxCopilot
{
    // Reply drafts: Draft a reply on the selected email, Reply or Follow up on a listed one,
    // the draft card, and what its buttons do (open Outlook's reply window, copy).
    public sealed partial class InboxCopilotController
    {
        private readonly Dictionary<string, ReplyDraft> _drafts = new Dictionary<string, ReplyDraft>(StringComparer.Ordinal);

        // "Reply" on a ranked row: the same reply card as Draft a reply, for that email.
        private async Task ReplyToListedAsync(string messageId, bool followUp)
        {
            if (_turnInFlight || string.IsNullOrEmpty(messageId)) return;
            MessageDetail message = null;
            try
            {
                message = await Task.Run(() => _surface?.ReadMessage(messageId, includeFullBody: true));
            }
            catch (Exception ex)
            {
                TraceLog.Write("ReplyToListedAsync read failed: " + ex.GetType().Name, "InboxCopilot");
            }
            if (message == null)
            {
                await RunScript("jameelcopilot.appendAuditRow(" + JsString("That email could not be read. It may have been moved or deleted.") + ");");
                return;
            }
            await RunReplyDraftAsync(message, followUp);
        }

        // -- Draft a reply ---------------------------------------------------

        // A reply Jameel Copilot wrote for a message, shown as a card. The text and the
        // message it answers are kept here, not taken back from the page.
        private sealed class ReplyDraft
        {
            public MessageDetail Message;
            public string Text;
            public bool FollowUp;   // to the user's own sent email, which nobody answered
            public string Intent;
        }

        /// <summary>
        /// Writes the user's reply to a message (the selected one, or the one
        /// a card was written for) and shows it as a draft card. Nothing is
        /// created in Outlook until the user presses Open reply.
        /// </summary>
        private async Task RunReplyDraftAsync(MessageDetail message, bool followUp = false, string replyIntent = null)
        {
            if (_turnInFlight || !_isReady || _surface == null) return;
            if (message == null)
            {
                message = await Task.Run(() => _surface.GetCurrentSelection(includeFullBodies: true, maxItems: 1)?.Messages?.FirstOrDefault());
            }
            if (message == null)
            {
                await RunScript("jameelcopilot.appendAuditRow(" + JsString("Select one email first, then press Draft a reply.") + ");");
                return;
            }

            _turnInFlight = true;
            _activeCts = new CancellationTokenSource();
            var id = "draft_" + (++_nextMessageId);
            var draftTitle = followUp ? "Follow-up draft"
                : replyIntent == "approve" ? "Approval reply draft"
                : replyIntent == "clarify" ? "Clarification reply draft"
                : replyIntent == "decline" ? "Polite decline draft"
                : "Reply draft";
            await RunScript("jameelcopilot.setComposerEnabled(false, true);");
            await RunScript("jameelcopilot.beginDraft(" + JsString(id) + ", " + JsString(draftTitle) + ");");

            try
            {
                // The same one-shot writing as in a reply window with nothing typed: no tools.
                const CustomApiChatService.ActionType action = CustomApiChatService.ActionType.Revise;
                string ownerName = "", ownerEmail = "";
                await Task.Run(() => _surface.GetOwner(out ownerName, out ownerEmail), _activeCts.Token);
                var compose = followUp ? ComposePrompt.FollowUpTo(message, ownerName, ownerEmail) : ComposePrompt.ReplyTo(message, ownerName, ownerEmail);
                var ctx = CustomApiChatService.NewActionContext(action);
                ctx.SystemInstructions = followUp ? ComposePrompt.FollowUpInstructions : ComposePrompt.Instructions(action, compose, replyIntent);
                ctx.Context = ComposePrompt.Context(compose, includeDraft: false, ownEarlier: followUp);
                ctx.Temperature = _prefs.Temperature;
                ctx.Memory = _chats.Memory;
                var userMessage = followUp ? ComposePrompt.FollowUpRequest : ComposePrompt.UserMessage(action, compose, "");

                var result = await _chat.RunTurnAsync(ctx, userMessage, _toolHost, new WebViewSink(this, id), _activeCts.Token);
                var text = (result.FinalAssistantText ?? "").Trim();
                if (result.StopReason != StopReason.Completed || text.Length == 0)
                {
                    await RunScript(ComposeChips.FinalizeScript(id, ComposeChips.DiscardOnly(),
                        result.StopReason == StopReason.Cancelled ? "stopped" : "not finished", null, result.StopReason == StopReason.Error));
                    return;
                }

                _drafts[id] = new ReplyDraft { Message = message, Text = text, FollowUp = followUp, Intent = replyIntent };
                KeepCard(followUp ? "Draft a follow-up to my unanswered email." : "Draft a reply to the selected email.", text);
                await RunScript(ComposeChips.FinalizeScript(id, followUp ? ComposeChips.FollowUpButtons() : ComposeChips.ReplyWindowButtons(), "not in an email yet",
                    "Text in [brackets] is for you to fill in. No signature is written: Outlook adds yours.", false));
            }
            catch (OperationCanceledException)
            {
                await RunScript(ComposeChips.FinalizeScript(id, ComposeChips.DiscardOnly(), "stopped", null, false));
            }
            catch (Exception ex)
            {
                TraceLog.Write("RunReplyDraftAsync failed: " + ex.GetType().Name, "InboxCopilot");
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


        // A button on a reply draft card.
        private void HandleDraftAction(string id, string what)
        {
            if (id == null || !_drafts.TryGetValue(id, out var draft)) return;
            switch (what)
            {
                case "reply":
                case "reply_all":
                    var opened = false;
                    try
                    {
                        // Opens Outlook's own reply window with the text in it. The user sends it, or does not.
                        opened = _surface.OpenReplyWithText(draft.Message.Id, what == "reply_all", draft.Text);
                    }
                    catch (Exception ex)
                    {
                        TraceLog.Write("OpenReplyWithText failed: " + ex.GetType().Name, "InboxCopilot");
                    }
                    _ = RunScript(ComposeChips.MarkScript(id, opened, "opened in a reply window", "could not open the reply; copy the text instead"));
                    break;
                case "regenerate":
                    _ = RunReplyDraftAsync(draft.Message, draft.FollowUp, draft.Intent);
                    break;
                case "discard":
                    _drafts.Remove(id);
                    break;
            }
        }
    }
}
