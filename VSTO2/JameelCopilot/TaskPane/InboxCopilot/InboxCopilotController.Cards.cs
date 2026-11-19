using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using JameelCopilot.Diagnostics;
using JameelCopilot.Services;
using JameelCopilot.Services.Chat;
using JameelCopilot.Services.Tools;

namespace JameelCopilot.TaskPane.InboxCopilot
{
    // The chips whose answer is a card (Prioritize, Start my day, Action items, Waiting for a reply,
    // Tidy), the runner they share, and what the cards' buttons act on (Add to tasks, Apply, Undo).
    public sealed partial class InboxCopilotController
    {
        // -- Prioritize my inbox ----------------------------------------------

        // Structured answers are JSON for Jameel Copilot's screen: nothing of them streams to the page.

        /// <summary>
        /// Ranks the recent unread mail (high / medium / low, with a reason)
        /// and shows it as a card whose rows open the email.
        /// </summary>
        /// <summary>"Prioritize my inbox": the recent unread mail ranked under "Needs you", "Can wait" and "For information".</summary>
        private Task RunPrioritizeAsync() => RunCardAsync("prio", "Prioritize my inbox.", "Reading your recent unread mail...", PrioritizeFailed, async (id, ct) =>
        {
            var now = DateTimeOffset.Now;
            // Off the UI thread, as the tools run: a search can wait for an Outlook event on the UI thread.
            var candidates = await Task.Run(() =>
            {
                var unread = _surface.SearchMessages(InboxPriorities.UnreadArgs(now), ct)?.Messages;
                var recent = (unread?.Count ?? 0) >= 10 ? null : _surface.SearchMessages(InboxPriorities.RecentArgs(now), ct)?.Messages;
                return InboxPriorities.Candidates(unread, recent);
            }, ct);
            if (candidates.Count == 0) throw new CardProblem("Nothing unread in the last 7 days.", isError: false);

            var answer = await AskForCardAsync(InboxPriorities.Instructions(StructuredAnswers.ReplyLanguage(_store.Snapshot())),
                StructuredAnswers.MessageList(candidates), "Sort these emails.", PrioritizeFailed, ct);
            var items = InboxPriorities.Parse(answer, candidates);
            await RunScript("jameelcopilot.showPriorities(" + JsString(id) + ", " +
                            InboxPriorities.ToJson(items).ToString(Newtonsoft.Json.Formatting.None) + ");");
            KeepCard("Prioritize my inbox.", InboxPriorities.AsText(items));
        });

        // -- Cards from a chip: Prioritize, Start my day, Action items, Waiting for a reply, Tidy --

        private const string PrioritizeFailed = "Jameel Copilot could not sort the mail this time. Try again.";
        private const string TidyFailed = "Jameel Copilot could not propose a tidy-up this time. Try again.";
        private const string DayFailed = "Jameel Copilot could not prepare your day this time. Try again.";
        private const string TodosFailed = "Jameel Copilot could not list the action items this time. Try again.";
        private const string WaitingFailed = "Jameel Copilot could not check your sent mail this time. Try again.";

        // The to-dos of each card and the ones made tasks. Kept here, never taken from the page.
        private readonly Dictionary<string, List<TodoItem>> _todos = new Dictionary<string, List<TodoItem>>(StringComparer.Ordinal);
        private readonly HashSet<string> _tasksAdded = new HashSet<string>(StringComparer.Ordinal);

        // Why a card shows words instead: nothing to show (not an error), or what went wrong.
        private sealed class CardProblem : Exception
        {
            public CardProblem(string message, bool isError = true) : base(message) { IsError = isError; }
            public bool IsError { get; }
        }

        /// <summary>
        /// One chip whose answer is a card: the turn's gate, the lines on the
        /// page while Jameel Copilot works, and what a failure shows. <paramref name="fill"/>
        /// shows the card or throws a <see cref="CardProblem"/>.
        /// </summary>
        private async Task RunCardAsync(string kind, string asked, string working, string failed, Func<string, CancellationToken, Task> fill)
        {
            if (_turnInFlight || !_isReady || _surface == null) return;
            _turnInFlight = true;
            _activeCts = new CancellationTokenSource();
            var id = kind + "_" + (++_nextMessageId);
            await RunScript("jameelcopilot.setComposerEnabled(false, true);");
            await RunScript("jameelcopilot.appendUserMessage(" + JsString(asked) + ");");
            await RunScript("jameelcopilot.appendAssistantMessage(" + JsString(id) + ", " + JsString(working) + ");");
            try
            {
                await fill(id, _activeCts.Token);
            }
            catch (OperationCanceledException)
            {
                await EndCardAsync(id, "Stopped.", "{stopped:true}");
            }
            catch (CardProblem problem)
            {
                await EndCardAsync(id, problem.Message, problem.IsError ? "{error:true}" : "{}");
            }
            catch (Exception ex)
            {
                TraceLog.Write("Card " + kind + " failed: " + ex.GetType().Name, "InboxCopilot");
                await EndCardAsync(id, failed, "{error:true}");
            }
            finally
            {
                _turnInFlight = false;
                _activeCts?.Dispose();
                _activeCts = null;
                await RunScript("jameelcopilot.setComposerEnabled(true, false);");
            }
        }

        private async Task EndCardAsync(string id, string text, string opts)
        {
            await RunScript("jameelcopilot.replaceAssistantText(" + JsString(id) + ", " + JsString(text) + ");");
            await RunScript("jameelcopilot.finalizeAssistantMessage(" + JsString(id) + ", " + opts + ");");
        }

        // The model's data for a card, or a CardProblem that says why there is none.
        private async Task<JObject> AskForCardAsync(string instructions, string context, string request, string failed, CancellationToken ct)
        {
            var ctx = StructuredAnswers.NewContext(instructions, context, _chats.Memory);
            var result = await _chat.RunTurnAsync(ctx, request, _toolHost, new ChatEventSink(), ct);
            if (result.StopReason == StopReason.Cancelled) throw new OperationCanceledException();
            if (result.StopReason == StopReason.Error) throw new CardProblem(result.ErrorMessage ?? "The AI service returned an error.");
            var answer = StructuredAnswers.ParseObject(result.FinalAssistantText);
            if (result.StopReason != StopReason.Completed || answer == null) throw new CardProblem(failed);
            return answer;
        }

        // What the chat keeps of a card, so a follow-up question knows it.
        private void KeepCard(string asked, string asText)
        {
            _store.Append(StructuredAnswers.ChipLine(asked));
            _store.Append(HistoryMessage("assistant", asText));
            _chats.Save();
        }

        /// <summary>"Start my day": to-dos and topics from the recent unread mail, and today's meetings from the calendar.</summary>
        private Task RunDayAsync() => RunCardAsync("day", "Start my day.", "Reading your mail and your calendar...", DayFailed, async (id, ct) =>
        {
            var now = DateTimeOffset.Now;
            var today = now.LocalDateTime.Date;
            IReadOnlyList<CalendarEvent> events = null;   // stays null when the calendar cannot be read
            var candidates = await Task.Run(() =>
            {
                try
                {
                    events = _surface.ListCalendarEvents(today, today.AddDays(1), 20);
                }
                catch (Exception ex)
                {
                    TraceLog.Write("Day calendar failed: " + ex.GetType().Name, "InboxCopilot");
                }
                var unread = _surface.SearchMessages(InboxPriorities.UnreadArgs(now), ct)?.Messages;
                var recent = (unread?.Count ?? 0) >= 10 ? null : _surface.SearchMessages(InboxPriorities.RecentArgs(now), ct)?.Messages;
                return InboxPriorities.Candidates(unread, recent);
            }, ct);

            var todos = new List<TodoItem>();
            var topics = new List<DayTopic>();
            if (candidates.Count > 0)
            {
                var answer = await AskForCardAsync(DayBrief.Instructions(StructuredAnswers.ReplyLanguage(_store.Snapshot())),
                    StructuredAnswers.MessageList(candidates), "Prepare my day.", DayFailed, ct);
                todos = DayBrief.ParseTodos(answer, candidates);
                topics = DayBrief.ParseTopics(answer, candidates);
            }
            _todos[id] = todos;
            await RunScript("jameelcopilot.showDay(" + JsString(id) + ", " +
                            DayBrief.ToJson(today, todos, topics, events).ToString(Newtonsoft.Json.Formatting.None) + ");");
            KeepCard("Start my day.", DayBrief.AsText(todos, topics, events));
        });

        /// <summary>"Action items": what the selected email asks of the user, each row with "Add to tasks".</summary>
        private Task RunTodosAsync() => RunCardAsync("todos", "Action items of the selected email.", "Reading the selected email...", TodosFailed, async (id, ct) =>
        {
            var message = await Task.Run(() => _surface.GetCurrentSelection(includeFullBodies: true, maxItems: 1)?.Messages?.FirstOrDefault(), ct);
            if (message == null) throw new CardProblem("Select one email first, then press Action items.", isError: false);
            string ownerName = "", ownerEmail = "";
            await Task.Run(() => _surface.GetOwner(out ownerName, out ownerEmail), ct);
            var answer = await AskForCardAsync(
                DayBrief.ActionItemInstructions(StructuredAnswers.ReplyLanguage(_store.Snapshot(), "the language of the email")),
                DayBrief.EmailContext(message, ownerName, ownerEmail), "List what this email asks of me.", TodosFailed, ct);
            var source = new MessageSummary { Id = message.Id, From = message.From, Subject = message.Subject, ReceivedAt = message.ReceivedAt };
            var todos = DayBrief.ParseTodos(answer, null, source);
            _todos[id] = todos;
            await RunScript("jameelcopilot.showTodos(" + JsString(id) + ", " + DayBrief.TodosJson(todos).ToString(Newtonsoft.Json.Formatting.None) + ");");
            KeepCard("Action items of the selected email.", todos.Count == 0 ? "This email asks nothing of you." : DayBrief.AsText(todos, null, null));
        });

        /// <summary>"Waiting for a reply": what the user sent that nobody answered and that asked for something.</summary>
        private Task RunWaitingAsync() => RunCardAsync("wait", "Who has not replied to me?", "Looking through what you sent...", WaitingFailed, async (id, ct) =>
        {
            var now = DateTimeOffset.Now;
            var sent = await Task.Run(() => _surface.ListAwaitingReply(
                now.LocalDateTime.AddDays(-WaitingReplies.Days), now.LocalDateTime.AddDays(-WaitingReplies.GraceDays), WaitingReplies.MaxCandidates), ct);
            if (sent.Count == 0)
            {
                throw new CardProblem("Nothing you sent in the last " + WaitingReplies.Days + " days is still unanswered.", isError: false);
            }
            var answer = await AskForCardAsync(WaitingReplies.Instructions(StructuredAnswers.ReplyLanguage(_store.Snapshot())),
                WaitingReplies.Context(sent), "Which of these am I still waiting on?", WaitingFailed, ct);
            var items = WaitingReplies.Parse(answer, sent);
            if (items.Count == 0)
            {
                throw new CardProblem("You are not waiting on anyone: the unanswered emails you sent needed no reply.", isError: false);
            }
            await RunScript("jameelcopilot.showPriorities(" + JsString(id) + ", " + WaitingReplies.ToJson(items, now).ToString(Newtonsoft.Json.Formatting.None) + ");");
            KeepCard("Who has not replied to me?", WaitingReplies.AsText(items));
        });

        // "Add to tasks" on a to-do row: an Outlook task from the row Jameel Copilot kept, once.
        private async Task AddTaskAsync(string cardId, int index)
        {
            if (cardId == null || !_todos.TryGetValue(cardId, out var todos) || index < 0 || index >= todos.Count) return;
            var key = cardId + ":" + index;
            if (!_tasksAdded.Add(key)) return;
            var todo = todos[index];
            var added = false;
            try
            {
                added = await Task.Run(() => _surface != null && _surface.AddTask(todo.Text, todo.Due, DayBrief.TaskNote(todo)));
            }
            catch (Exception ex)
            {
                TraceLog.Write("AddTask failed: " + ex.GetType().Name, "InboxCopilot");
            }
            if (!added) _tasksAdded.Remove(key);
            await RunScript("jameelcopilot.markTodo(" + JsString(cardId) + ", " + index + ", " +
                            JsString(added ? "added to your Tasks" : "could not be added") + ", " + (added ? "true" : "false") + ");");
        }

        // -- Tidy my inbox ----------------------------------------------------

        // The proposals of each tidy card, and what was applied from it (for Undo). Kept here, never taken from the page.
        private readonly Dictionary<string, List<TidyItem>> _tidy = new Dictionary<string, List<TidyItem>>(StringComparer.Ordinal);
        private readonly Dictionary<string, List<TidyItem>> _tidied = new Dictionary<string, List<TidyItem>>(StringComparer.Ordinal);

        /// <summary>Proposes "mark read" and "flag" for the recent unread, unflagged mail, as a card the user ticks.</summary>
        private Task RunTidyAsync() => RunCardAsync("tidy", "Tidy my inbox.", "Reading your unread mail...", TidyFailed, async (id, ct) =>
        {
            var now = DateTimeOffset.Now;
            var candidates = await Task.Run(() =>
                InboxPriorities.Candidates(_surface.SearchMessages(InboxTidy.Args(now), ct)?.Messages, null), ct);
            if (candidates.Count == 0) throw new CardProblem("Nothing unread and unflagged in the last 14 days.", isError: false);

            var answer = await AskForCardAsync(InboxTidy.Instructions(StructuredAnswers.ReplyLanguage(_store.Snapshot())),
                StructuredAnswers.MessageList(candidates), "Propose a tidy-up.", TidyFailed, ct);
            var items = InboxTidy.Parse(answer, candidates);
            _tidy[id] = items;
            await RunScript("jameelcopilot.showTidy(" + JsString(id) + ", " + InboxTidy.ToJson(items).ToString(Newtonsoft.Json.Formatting.None) + ");");
            KeepCard("Tidy my inbox.", InboxTidy.AsText(items));
        });

        // "Apply selected" on a tidy card: the ticked changes, from the host's own list.
        private async Task ApplyTidyAsync(string cardId, JArray picks)
        {
            if (cardId == null || !_tidy.TryGetValue(cardId, out var items) || _tidied.ContainsKey(cardId)) return;
            var wanted = new HashSet<string>((picks ?? new JArray()).Where(t => t.Type == JTokenType.String).Select(t => (string)t), StringComparer.Ordinal);
            var chosen = items.Where(i => wanted.Contains(i.Message.Id)).ToList();
            if (chosen.Count == 0) return;
            _tidied[cardId] = new List<TidyItem>();   // applied once, even on a second quick click
            var changed = await Task.Run(() => chosen.Where(i => Change(i, apply: true)).ToList());
            _tidied[cardId] = changed;   // Undo puts back only what changed
            await RunScript("jameelcopilot.markTidy(" + JsString(cardId) + ", " + JsString(changed.Count + " of " + chosen.Count + " changed") + ", true);");
        }

        private async Task UndoTidyAsync(string cardId)
        {
            if (cardId == null || !_tidied.TryGetValue(cardId, out var applied)) return;
            _tidied.Remove(cardId);
            _tidy.Remove(cardId);
            var undone = await Task.Run(() => applied.Count(i => Change(i, apply: false)));
            await RunScript("jameelcopilot.markTidy(" + JsString(cardId) + ", " + JsString("undone: " + undone + " put back") + ", false);");
        }

        // One change, or its reverse. The emails were unread and unflagged when Jameel Copilot proposed it.
        private bool Change(TidyItem item, bool apply)
        {
            try
            {
                return item.Action == "flag"
                    ? _surface.FlagMessage(item.Message.Id, apply ? "todo" : "none")
                    : _surface.MarkAsRead(item.Message.Id, apply);
            }
            catch (Exception ex)
            {
                TraceLog.Write("Tidy change failed: " + ex.GetType().Name, "InboxCopilot");
                return false;
            }
        }
    }
}
