using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using JameelCopilot.Diagnostics;
using JameelCopilot.Services;
using JameelCopilot.Services.Chat;

namespace JameelCopilot.TaskPane.Chat
{
    // Review on a draft the user wrote: the points, and Apply selected as a draft card.
    public sealed partial class ChatController
    {
        // -- Review (coaching) -------------------------------------------------

        // Structured answers are JSON for Jameel Copilot's screen: nothing of them streams to the page.

        // The points of each review card, kept here: Apply uses these, never text from the page.
        private readonly Dictionary<string, List<CoachPoint>> _reviews = new Dictionary<string, List<CoachPoint>>(StringComparer.Ordinal);

        /// <summary>Reviews the user's draft and shows the points as a card the user picks from.</summary>
        private async Task RunReviewAsync()
        {
            if (_turn.InFlight || !_isReady) return;
            var compose = await Task.Run(() => _surface?.GetCurrentComposeState(includeFullBody: true));
            if (string.IsNullOrWhiteSpace(compose?.BodyPlaintext))
            {
                await RunScript("jameelcopilot.appendAuditRow(" + JsString("Write your email first, then press Review.") + ");");
                return;
            }

            if (!_turn.TryBegin()) return;   // a second click while Outlook was read
            var id = "review_" + (++_nextMessageId);
            await _turn.ComposerOffAsync();
            await RunScript("jameelcopilot.appendAssistantMessage(" + JsString(id) + ", " + JsString("Reviewing your draft...") + ");");
            try
            {
                var language = StructuredAnswers.ReplyLanguage(_store.Snapshot(), "the language the draft is written in");
                var ctx = StructuredAnswers.NewContext(DraftCoaching.Instructions(language),
                    ComposePrompt.Context(compose, includeDraft: true), _chats.Memory);
                var result = await _chat.RunTurnAsync(ctx, "Review my draft.", _toolHost, new ChatEventSink(), _turn.Token);
                var answer = StructuredAnswers.ParseObject(result.FinalAssistantText);
                if (result.StopReason != StopReason.Completed || answer == null)
                {
                    var why = result.StopReason == StopReason.Cancelled ? "Stopped."
                        : result.StopReason == StopReason.Error ? (result.ErrorMessage ?? ApiErrors.ErrorInAnswer)
                        : "Jameel Copilot could not review the draft this time. Try again.";
                    await RunScript("jameelcopilot.replaceAssistantText(" + JsString(id) + ", " + JsString(why) + ");");
                    await RunScript("jameelcopilot.finalizeAssistantMessage(" + JsString(id) + ", {error:true});");
                    return;
                }

                var summary = DraftCoaching.Summary(answer);
                var points = DraftCoaching.Parse(answer);
                _reviews[id] = points;
                await RunScript("jameelcopilot.showReview(" + JsString(id) + ", " + JsString(summary) + ", " +
                                DraftCoaching.ToJson(points).ToString(Newtonsoft.Json.Formatting.None) + ");");
                _store.Append(StructuredAnswers.ChipLine("Review my draft."));
                _store.Append(HistoryMessage("assistant", DraftCoaching.AsText(summary, points)));
                _chats.Save();
            }
            catch (OperationCanceledException)
            {
                await RunScript("jameelcopilot.replaceAssistantText(" + JsString(id) + ", " + JsString("Stopped.") + ");");
                await RunScript("jameelcopilot.finalizeAssistantMessage(" + JsString(id) + ", {stopped:true});");
            }
            catch (Exception ex)
            {
                TraceLog.Write("RunReviewAsync failed: " + ex.GetType().Name, "ChatController");
                await RunScript("jameelcopilot.replaceAssistantText(" + JsString(id) + ", " + JsString("Jameel Copilot could not review the draft this time. Try again.") + ");");
                await RunScript("jameelcopilot.finalizeAssistantMessage(" + JsString(id) + ", {error:true});");
            }
            finally
            {
                await _turn.EndAsync();
            }
        }

        // "Apply selected" on a review card: a draft card with those changes only.
        private void ApplyReview(string reviewId, JArray picks)
        {
            if (reviewId == null || !_reviews.TryGetValue(reviewId, out var points)) return;
            var wanted = new HashSet<string>((picks ?? new JArray()).Where(t => t.Type == JTokenType.String).Select(t => (string)t), StringComparer.Ordinal);
            var chosen = points.Where(p => wanted.Contains(p.Id)).ToList();
            if (chosen.Count == 0) return;
            _ = RunDraftAsync(CustomApiChatService.ActionType.Custom, DraftCoaching.ApplyInstructions(chosen));
        }
    }
}
