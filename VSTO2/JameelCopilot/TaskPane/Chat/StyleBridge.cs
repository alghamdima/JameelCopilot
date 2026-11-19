using System;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using JameelCopilot.Diagnostics;
using JameelCopilot.Services;
using JameelCopilot.Services.Chat;
using JameelCopilot.Services.Prefs;
using JameelCopilot.Services.Tools;

namespace JameelCopilot.TaskPane.Chat
{
    /// <summary>
    /// "Learn my style" in Memory. Jameel Copilot reads a few of the user's sent
    /// emails and drafts one memory note; the page's Remember button saves it,
    /// so nothing is kept unless the user says so. One request runs at a time,
    /// not while a chat turn runs; closing the pane cancels it (<see cref="Cancel"/>).
    /// </summary>
    internal sealed class StyleBridge
    {
        private readonly IStyleSurface _surface;
        private readonly CustomApiChatService _chat;
        private readonly IToolHost _toolHost;
        private readonly Func<double?> _temperature;
        private readonly Func<bool> _busy;
        private readonly Func<string, Task> _runScript;
        private readonly object _gate = new object();
        private CancellationTokenSource _running;

        public StyleBridge(IStyleSurface surface, CustomApiChatService chat, IToolHost toolHost,
            Func<double?> temperature, Func<bool> busy, Func<string, Task> runScript)
        {
            _surface = surface;
            _chat = chat;
            _toolHost = toolHost;
            _temperature = temperature ?? (() => null);
            _busy = busy ?? throw new ArgumentNullException(nameof(busy));
            _runScript = runScript ?? throw new ArgumentNullException(nameof(runScript));
        }

        /// <summary>True when the message was the Learn my style button's.</summary>
        public bool Handle(string type, JObject payload)
        {
            if (type != "learn_style") return false;
            _ = LearnAsync();
            return true;
        }

        public async Task LearnAsync()
        {
            if (_surface == null)
            {
                await Draft("", "Learn my style is not available here.");
                return;
            }
            CancellationTokenSource running = null;
            lock (_gate)
            {
                if (!_busy() && _running == null) running = _running = new CancellationTokenSource();
            }
            if (running == null)
            {
                await Draft("", "Finish the active request first.");
                return;
            }
            var token = running.Token;
            try
            {
                var samples = await Task.Run(() => _surface.SampleSentEmails(12), token);
                token.ThrowIfCancellationRequested();   // closed while Outlook read the sent mail: ask the service nothing
                if (samples == null || samples.Count == 0)
                {
                    await Draft("", "No sent emails found to analyze yet.");
                    return;
                }
                var sb = new StringBuilder();
                for (int i = 0; i < samples.Count; i++)
                {
                    sb.Append("--- Sent sample ").Append(i + 1).Append(" ---\n").Append(samples[i]).Append("\n\n");
                }
                var ctx = CustomApiChatService.NewActionContext(CustomApiChatService.ActionType.Custom);
                ctx.SystemInstructions = ComposePrompt.LearnStyleInstructions;
                ctx.Context = sb.ToString();
                ctx.Temperature = _temperature();
                var result = await _chat.RunTurnAsync(ctx, "Summarize my personal email writing style as one memory note.", _toolHost, new ChatEventSink(), token);
                if (result.StopReason == StopReason.Cancelled)
                {
                    await Draft("", "Stopped.");
                    return;
                }
                var text = (result.FinalAssistantText ?? "").TrimEnd();
                var note = UserMemoryService.Clean(text);
                // A note cut at the length limit would carry the service's notice into every prompt.
                if (result.StopReason != StopReason.Completed || string.IsNullOrEmpty(note) || text.EndsWith(ApiErrors.CutAtLimit, StringComparison.Ordinal))
                {
                    await Draft("", "Could not analyze style right now. Try again.");
                    return;
                }
                await Draft(note, "Drafted from " + samples.Count + " sent emails - review & press Remember.");
            }
            catch (OperationCanceledException)
            {
                await Draft("", "Stopped.");
            }
            catch (Exception ex)
            {
                TraceLog.Write("LearnStyle failed: " + ex.GetType().Name, "Jameel Copilot");
                await Draft("", "Could not analyze style right now.");
            }
            finally
            {
                lock (_gate) _running = null;
                running.Dispose();
            }
        }

        /// <summary>Cancels the request that runs, if any; the pane calls it when it closes.</summary>
        public void Cancel()
        {
            lock (_gate) _running?.Cancel();
        }

        private Task Draft(string note, string status) =>
            _runScript("jameelcopilot.setMemoryDraft(" + JsonConvert.SerializeObject(note) + ", " + JsonConvert.SerializeObject(status) + ");");
    }
}
