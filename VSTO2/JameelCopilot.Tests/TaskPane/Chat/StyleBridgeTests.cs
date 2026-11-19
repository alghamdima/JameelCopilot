using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using JameelCopilot.Services;
using JameelCopilot.Services.Tools;
using JameelCopilot.TaskPane.Chat;
using JameelCopilot.Tests.Helpers;
using Xunit;

namespace JameelCopilot.Tests.TaskPane.Chat
{
    /// <summary>
    /// "Learn my style" in Memory: Jameel Copilot reads a few of the user's sent
    /// emails and drafts one memory note, which the user saves or not.
    /// </summary>
    [Collection("Config")]
    public class StyleBridgeTests : IDisposable
    {
        private readonly FakeHttpMessageHandler _http = new FakeHttpMessageHandler();
        private readonly FakeToolHost _tools = new FakeToolHost();
        private readonly CustomApiChatService _chat;
        private readonly ConfigStateScope _config = new ConfigStateScope(TestSettings.Configured());
        private readonly Sent _sent = new Sent();
        private readonly List<string> _scripts = new List<string>();
        private bool _busy;
        private int _turns;
        private int _ended;
        private readonly System.Threading.CancellationTokenSource _cts = new System.Threading.CancellationTokenSource();

        public StyleBridgeTests()
        {
            _chat = new CustomApiChatService(new HttpClient(_http), ownsHttp: true);
        }

        public void Dispose()
        {
            _chat.Dispose();
            _config.Dispose();
        }

        private StyleBridge Bridge(IStyleSurface surface = null) =>
            new StyleBridge(surface ?? _sent, _chat, _tools, () => null,
                () => { if (_busy) return null; _turns++; return _cts.Token; }, () => _ended++,
                s => { _scripts.Add(s); return Task.CompletedTask; });

        private static string Draft(string note, string status) =>
            "jameelcopilot.setMemoryDraft(" + JsonConvert.SerializeObject(note) + ", " + JsonConvert.SerializeObject(status) + ");";

        private void Answer(string text) =>
            _http.QueueSse(HttpStatusCode.OK, "data: {\"choices\":[{\"index\":0,\"delta\":{\"content\":" + JsonConvert.ToString(text) + "}}]}\n\ndata: [DONE]\n\n");

        [Fact]
        public async Task TheNote_IsDraftedFromTheSentEmails_WithNoTools()
        {
            _sent.Emails = new[] { "Hi Sara, thanks for the file.", "Done. Regards" };
            Answer("Short and warm; signs off with Regards.\nSecond line");

            await Bridge().LearnAsync();

            Assert.Equal(12, _sent.AskedFor);
            Assert.Equal(Draft("Short and warm; signs off with Regards. Second line", "Drafted from 2 sent emails - review & press Remember."), Assert.Single(_scripts));
            var body = JObject.Parse(Assert.Single(_http.RequestBodies));
            Assert.Null(body["tools"]);
            var prompt = body.ToString();
            Assert.Contains("--- Sent sample 1 ---", prompt);
            Assert.Contains("Hi Sara, thanks for the file.", prompt);
            Assert.Contains("--- Sent sample 2 ---", prompt);
            Assert.Contains("Summarize my personal email writing style as one memory note.", prompt);
            Assert.Empty(_tools.Calls);
            Assert.Equal((1, 1), (_turns, _ended));
        }

        [Fact]
        public async Task WhileATurnRuns_NothingIsAsked()
        {
            _busy = true;

            await Bridge().LearnAsync();

            Assert.Equal(Draft("", "Finish the active request first."), Assert.Single(_scripts));
            Assert.Equal(0, _sent.AskedFor);
            Assert.Empty(_http.RequestBodies);
            Assert.Equal(0, _ended);   // no turn taken, none given back
        }

        // Stop (or closing the pane) cancels the turn's token.
        [Fact]
        public async Task Stop_CancelsIt_AndGivesTheTurnBack()
        {
            _sent.Emails = new[] { "Hello" };
            _cts.Cancel();

            await Bridge().LearnAsync();

            Assert.Equal(Draft("", "Stopped."), Assert.Single(_scripts));
            Assert.Empty(_http.RequestBodies);
            Assert.Equal((1, 1), (_turns, _ended));
        }

        // A note cut at the length limit would put the service's notice into every prompt.
        [Fact]
        public async Task AnAnswerCutAtTheLimit_IsNotOffered()
        {
            _sent.Emails = new[] { "Hello" };
            _http.QueueSse(HttpStatusCode.OK, "data: {\"choices\":[{\"index\":0,\"delta\":{\"content\":\"Short and warm\"},\"finish_reason\":\"length\"}]}\n\ndata: [DONE]\n\n");

            await Bridge().LearnAsync();

            Assert.Equal(Draft("", "Could not analyze style right now. Try again."), Assert.Single(_scripts));
        }

        [Fact]
        public async Task WithNoOutlook_ItSaysItIsNotAvailable()
        {
            await new StyleBridge(null, _chat, _tools, () => null, () => { _turns++; return _cts.Token; }, () => _ended++,
                s => { _scripts.Add(s); return Task.CompletedTask; }).LearnAsync();

            Assert.Equal(Draft("", "Learn my style is not available here."), Assert.Single(_scripts));
            Assert.Equal(0, _turns);
        }

        [Fact]
        public async Task NoSentEmails_SaysSo()
        {
            await Bridge().LearnAsync();

            Assert.Equal(Draft("", "No sent emails found to analyze yet."), Assert.Single(_scripts));
            Assert.Empty(_http.RequestBodies);
        }

        [Fact]
        public async Task TheServiceFailing_AsksToTryAgain()
        {
            _sent.Emails = new[] { "Hello" };
            _http.QueueJson(HttpStatusCode.BadRequest, "{\"error\":{\"message\":\"boom\"}}");

            await Bridge().LearnAsync();

            Assert.Equal(Draft("", "Could not analyze style right now. Try again."), Assert.Single(_scripts));
        }

        [Fact]
        public async Task OutlookFailing_SaysItCouldNot()
        {
            _sent.Throw = true;

            await Bridge().LearnAsync();

            Assert.Equal(Draft("", "Could not analyze style right now."), Assert.Single(_scripts));
        }

        [Fact]
        public void OnlyLearnStyle_IsTheBridges()
        {
            var bridge = Bridge();
            _busy = true;   // so the started request ends at once

            Assert.False(bridge.Handle("memory_save", new JObject()));
            Assert.True(bridge.Handle("learn_style", new JObject()));
        }

        private sealed class Sent : IStyleSurface
        {
            public IReadOnlyList<string> Emails = new string[0];
            public int AskedFor;
            public bool Throw;

            public IReadOnlyList<string> SampleSentEmails(int max)
            {
                if (Throw) throw new InvalidOperationException("Outlook is busy");
                AskedFor = max;
                return Emails.Take(max).ToList();
            }
        }
    }
}
