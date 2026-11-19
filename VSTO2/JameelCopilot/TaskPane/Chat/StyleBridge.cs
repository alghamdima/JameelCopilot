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
    /// so nothing is kept unless the user says so.
    /// </summary>
    internal sealed class StyleBridge
    {
        private readonly IStyleSurface _surface;
        private readonly CustomApiChatService _chat;
        private readonly IToolHost _toolHost;
        private readonly Func<double?> _temperature;
        private readonly Func<bool> _busy;
        private readonly Func<string, Task> _runScript;

        public StyleBridge(IStyleSurface surface, CustomApiChatService chat, IToolHost toolHost,
            Func<double?> temperature, Func<bool> busy, Func<string, Task> runScript)
        {
            _surface = surface;
            _chat = chat;
            _toolHost = toolHost;
            _temperature = temperature ?? (() => null);
            _busy = busy ?? (() => false);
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
            if (_busy() || _surface == null)
            {
                await _runScript("jameelcopilot.setMemoryDraft('', 'Finish the active request first.');");
                return;
            }
            try
            {
                var samples = await Task.Run(() => _surface.SampleSentEmails(12));
                if (samples == null || samples.Count == 0)
                {
                    await _runScript("jameelcopilot.setMemoryDraft('', 'No sent emails found to analyze yet.');");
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
                var result = await _chat.RunTurnAsync(ctx, "Summarize my personal email writing style as one memory note.", _toolHost, new ChatEventSink(), CancellationToken.None);
                var note = UserMemoryService.Clean(result.FinalAssistantText);
                if (result.StopReason != StopReason.Completed || string.IsNullOrEmpty(note))
                {
                    await _runScript("jameelcopilot.setMemoryDraft('', 'Could not analyze style right now. Try again.');");
                    return;
                }
                await _runScript("jameelcopilot.setMemoryDraft(" + JsonConvert.SerializeObject(note) + ", " +
                    JsonConvert.SerializeObject("Drafted from " + samples.Count + " sent emails - review & press Remember.") + ");");
            }
            catch (Exception ex)
            {
                TraceLog.Write("LearnStyle failed: " + ex.GetType().Name, "Jameel Copilot");
                await _runScript("jameelcopilot.setMemoryDraft('', 'Could not analyze style right now.');");
            }
        }

    }
}
