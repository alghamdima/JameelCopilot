using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using JameelCopilot.Services;
using JameelCopilot.Services.Chat;
using JameelCopilot.Services.Tools;
using JameelCopilot.Tests.Evals;
using Newtonsoft.Json.Linq;
using Xunit;

namespace JameelCopilot.Tests.Services.Tools
{
    /// <summary>A period's mail in stages, over the eval mailbox with a scripted model.</summary>
    public class OutlookSummarizePeriodToolTests
    {
        private readonly List<ConversationContext> _asked = new List<ConversationContext>();
        private readonly Queue<Func<ConversationContext, TurnResult>> _answers = new Queue<Func<ConversationContext, TurnResult>>();

        private OutlookSummarizePeriodTool Tool(int askAbove = PeriodSummary.AskAbove) => new OutlookSummarizePeriodTool((ctx, request, ct) =>
        {
            _asked.Add(ctx);
            return Task.FromResult(_answers.Count > 0 ? _answers.Dequeue()(ctx) : Answer(TopicFor(ctx)));
        }, askAbove);

        private static TurnResult Answer(string text) => new TurnResult { StopReason = StopReason.Completed, FinalAssistantText = text };

        // A topic naming the first email id the request was given, and one id the host never gave.
        private static string TopicFor(ConversationContext ctx)
        {
            var id = ctx.Context.Split(new[] { "id: " }, StringSplitOptions.None).Skip(1).Select(s => s.Split(' ')[0]).FirstOrDefault() ?? "eval-01";
            return "{\"topics\":[{\"topic\":\"Atlas\",\"summary\":\"Budget approved.\",\"ids\":[\"" + id + "\",\"forged-99\"]}],\"needs_reply\":[{\"id\":\"" + id + "\",\"why\":\"Send the vendor list.\"}]}";
        }

        private static string Args(int days, bool? confirmed = null, bool includeAutomated = false)
        {
            var args = new JObject(
                new JProperty("date_from", DateTimeOffset.Now.AddDays(-days).ToString("o")),
                new JProperty("date_to", DateTimeOffset.Now.AddDays(1).ToString("o")),
                new JProperty("language", "English"),
                new JProperty("include_automated", includeAutomated));
            if (confirmed.HasValue) args.Add("confirmed", confirmed.Value);
            return args.ToString();
        }

        private static async Task<JObject> Run(OutlookSummarizePeriodTool tool, string args, CancellationToken ct = default(CancellationToken)) =>
            JObject.Parse(await tool.ExecuteAsync(args, new EvalMailbox(), ct));

        [Fact]
        public async Task APeriod_IsSummarisedFromCounts_AndTopicsWithOnlyTheHostsIds()
        {
            var result = await Run(Tool(), Args(30));

            Assert.Single(_asked);                          // 18 emails in 30 days, newsletters left out: one batch, no merge
            Assert.True(_asked[0].Structured);
            Assert.Equal(3, (int)result["automated_skipped"]);
            Assert.Equal((int)result["messages_in_period"], (int)result["summarized"] + 3);
            Assert.True((int)result["unread"] > 0);
            Assert.Equal(EvalMailbox.Sara, (string)result["top_senders"][0]["sender"]);
            Assert.Equal("Atlas", (string)result["topics"][0]["topic"]);
            Assert.DoesNotContain("forged-99", result["topics"][0]["ids"].Select(i => (string)i));
            Assert.Single(result["needs_reply"]);
        }

        // The emails reach the model cleaned, header on one line, excerpt behind "> ".
        [Fact]
        public async Task TheBatch_CarriesHeadersAndExcerpts()
        {
            await Run(Tool(), Args(30));

            var context = _asked[0].Context;
            Assert.Contains("| Subject: Atlas budget approval\n> ", context);
            Assert.DoesNotContain("Weekly Digest", context);
            Assert.DoesNotContain("-----Original Message-----", context);   // the long thread's quote is dropped
        }

        [Fact]
        public async Task ManyEmails_AreBatched_ThenMerged()
        {
            await Run(Tool(), Args(60, includeAutomated: true));   // 23 emails in the Inbox and the 45-day-old one: still one batch of 30

            Assert.Single(_asked);
            var batched = new OutlookSummarizePeriodTool((ctx, r, ct) => { _asked.Add(ctx); return Task.FromResult(Answer(TopicFor(ctx))); });
            _asked.Clear();
            var mailbox = new ManyEmails(65);

            var result = JObject.Parse(await batched.ExecuteAsync(Args(30, confirmed: true), mailbox, default(CancellationToken)));

            Assert.Equal(4, _asked.Count);                  // 30 + 30 + 5, then the merge
            Assert.Contains("Merge the topic lists", _asked[3].SystemInstructions);
            Assert.Equal(65, (int)result["summarized"]);
        }

        // Above the limit the user is told the cost first; the model calls again once they agree.
        [Fact]
        public async Task AboveTheLimit_TheUserIsAskedFirst()
        {
            var first = await Run(Tool(askAbove: 5), Args(30));

            Assert.Equal("needs_confirmation", (string)first["status"]);
            Assert.True((int)first["estimated_tokens"] > 0);
            Assert.Empty(_asked);

            var agreed = await Run(Tool(askAbove: 5), Args(30, confirmed: true));

            Assert.NotNull(agreed["topics"]);
        }

        [Fact]
        public async Task Stop_EndsTheSummary()
        {
            var tool = new OutlookSummarizePeriodTool((ctx, r, ct) => Task.FromResult(new TurnResult { StopReason = StopReason.Cancelled }));

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => tool.ExecuteAsync(Args(30), new EvalMailbox(), default(CancellationToken)));
        }

        [Fact]
        public async Task AFailedPart_IsCounted_AndAllFailingIsAnError()
        {
            _answers.Enqueue(ctx => new TurnResult { StopReason = StopReason.Error, ErrorMessage = "busy" });

            var result = await Run(Tool(), Args(30));

            Assert.Equal("summary_failed", (string)result["error"]["code"]);
        }

        [Theory]
        [InlineData("{\"date_from\":\"2026-11-20T00:00:00Z\",\"language\":\"English\"}")]
        [InlineData("{\"date_from\":\"2026-11-20T00:00:00Z\",\"date_to\":\"2026-11-01T00:00:00Z\",\"language\":\"English\"}")]
        public async Task BadDates_AreRefused(string args)
        {
            var result = await Run(Tool(), args);

            Assert.Equal("invalid_arguments", (string)result["error"]["code"]);
        }

        [Fact]
        public async Task WithoutAModel_ItSaysSo()
        {
            var result = JObject.Parse(await new OutlookSummarizePeriodTool(null).ExecuteAsync(Args(30), new EvalMailbox(), default(CancellationToken)));

            Assert.Equal("unavailable", (string)result["error"]["code"]);
        }

        // N plain emails from different people, all in the period.
        private sealed class ManyEmails : MinimalSurface
        {
            private readonly List<MessageDetail> _mail;

            public ManyEmails(int count) => _mail = Enumerable.Range(1, count).Select(i => new MessageDetail
            {
                Id = "x" + i, From = "Person " + i + " <p" + i + "@example.com>", Subject = "Item " + i,
                ReceivedAt = DateTimeOffset.Now.AddHours(-i), BodyPlaintext = "Body " + i,
            }).ToList();

            public override int CountMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken)) => args.ReadStatus == "unread" ? 0 : _mail.Count;
            public override SearchResult SearchMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken)) =>
                new SearchResult { Messages = _mail.Take(args.MaxResults).Select(m => new MessageSummary { Id = m.Id, From = m.From, Subject = m.Subject, ReceivedAt = m.ReceivedAt }).ToList(), TotalMatches = _mail.Count };
            public override IReadOnlyList<MessageDetail> ReadMessages(string[] ids, bool includeBody, int maxItems, CancellationToken ct = default(CancellationToken)) =>
                _mail.Where(m => ids.Contains(m.Id)).ToList();
            public override IReadOnlyList<AggregationBucket> AggregateMessages(AggregateMessagesArgs args, CancellationToken ct = default(CancellationToken)) => new AggregationBucket[0];
        }
    }
}
