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
            ToolArgs.Parse(await tool.ExecuteAsync(args, new EvalMailbox(), ct));   // dates as written, not turned into local DateTime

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
            var tool = Tool(askAbove: 5);
            var args = Args(30);

            var first = await Run(tool, args);

            Assert.Equal("needs_confirmation", (string)first["status"]);
            Assert.True((int)first["estimated_tokens"] > 0);
            // Both numbers are in the words the model is given: told to give them, it gave the count alone.
            Assert.Contains(((int)first["messages_in_period"]).ToString("N0", System.Globalization.CultureInfo.InvariantCulture) + " emails", (string)first["message"]);
            Assert.Contains(((int)first["estimated_tokens"]).ToString("N0", System.Globalization.CultureInfo.InvariantCulture) + " tokens", (string)first["message"]);
            Assert.DoesNotContain("at least", (string)first["message"]);
            Assert.Empty(_asked);

            var agreed = await Run(tool, args.Replace("\"include_automated\": false", "\"include_automated\": false, \"confirmed\": true"));

            Assert.NotNull(agreed["topics"]);
        }

        // At the search's limit (1,000) the count is a floor: "1,000 emails" read as an exact count on a company PC.
        [Fact]
        public void ConfirmMessage_SaysAtLeast_AtTheLimit_InInvariantDigits()
        {
            Assert.Contains("at least 1,000 emails", OutlookSummarizePeriodTool.ConfirmMessage(1000, true, 400000));
            Assert.Contains("about 400,000 tokens", OutlookSummarizePeriodTool.ConfirmMessage(1000, true, 400000));
            Assert.StartsWith("Tell the user both numbers: 250 emails", OutlookSummarizePeriodTool.ConfirmMessage(250, false, 100000));
        }

        // confirmed:true counts only after the tool itself gave the estimate for that period.
        [Fact]
        public async Task Confirmed_OnTheFirstCall_StillAsks()
        {
            var result = await Run(Tool(askAbove: 5), Args(30, confirmed: true));

            Assert.Equal("needs_confirmation", (string)result["status"]);
            Assert.Empty(_asked);
        }

        // As a search reads them: "+03:00" is the same moment in UTC, not three hours later.
        [Fact]
        public async Task Dates_AreReadInUtc()
        {
            var result = await Run(Tool(), "{\"date_from\":\"2026-11-13T00:00:00+03:00\",\"date_to\":\"2026-11-20T00:00:00+03:00\",\"language\":\"English\"}");

            Assert.StartsWith("2026-11-12T21:00:00", (string)result["period"]["from"]);
        }

        [Fact]
        public async Task ManyParts_AreMergedInLevels()
        {
            var tool = new OutlookSummarizePeriodTool((ctx, r, ct) => { _asked.Add(ctx); return Task.FromResult(Answer(TopicFor(ctx))); }, askAbove: 1000);

            var result = JObject.Parse(await tool.ExecuteAsync(Args(30), new ManyEmails(300), default(CancellationToken)));

            Assert.Equal(13, _asked.Count);                 // 10 batches; merges of 8 and of 2 parts; then one of those two
            Assert.Equal(3, _asked.Count(c => c.SystemInstructions.Contains("Merge the topic lists")));
            Assert.True((bool)result["merged"]);
            Assert.Equal(13, (int)result["cost"]["requests"]);
        }

        // A failed merge keeps a topic from every part, not the first parts' only, and says it was not merged.
        [Fact]
        public async Task AFailedMerge_KeepsEveryPart_AndSaysSo()
        {
            var tool = new OutlookSummarizePeriodTool((ctx, r, ct) => Task.FromResult(ctx.SystemInstructions.Contains("Merge the topic lists")
                ? new TurnResult { StopReason = StopReason.Error }
                : Answer(TopicFor(ctx))));

            var result = JObject.Parse(await tool.ExecuteAsync(Args(30), new ManyEmails(90), default(CancellationToken)));

            Assert.False((bool)result["merged"]);
            Assert.Equal(new[] { "x1", "x31", "x61" }, result["topics"].Select(t => (string)t["ids"][0]));
        }

        // An answer cut at the length limit is a failed part, not an empty one.
        [Fact]
        public async Task ACutAnswer_IsAFailedPart()
        {
            var tool = new OutlookSummarizePeriodTool((ctx, r, ct) => Task.FromResult(_asked.Count == 0
                ? Answer(TopicFor(Remember(ctx)))
                : Answer("{\"topics\":[{\"topic\":\"Cut\",\"summary\":\"half\"" + "\n\n" + ApiErrors.CutAtLimit)));
            _asked.Clear();

            var result = JObject.Parse(await tool.ExecuteAsync(Args(30), new ManyEmails(60), default(CancellationToken)));

            Assert.Equal(1, (int)result["parts_failed"]);
        }

        private ConversationContext Remember(ConversationContext ctx)
        {
            _asked.Add(ctx);
            return ctx;
        }

        [Theory]
        [InlineData("Company News")]
        [InlineData("Contoso IT Notifications")]
        [InlineData("نشرة الموظفين")]
        public async Task ANewsletter_IsKnownByItsName(string sender)
        {
            var result = JObject.Parse(await Tool().ExecuteAsync(Args(30), new ManyEmails(2, firstSender: sender), default(CancellationToken)));

            Assert.Equal(1, (int)result["automated_skipped"]);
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

            public ManyEmails(int count, string firstSender = null) => _mail = Enumerable.Range(1, count).Select(i => new MessageDetail
            {
                Id = "x" + i, From = i == 1 && firstSender != null ? firstSender : "Person " + i, Subject = "Item " + i,
                ReceivedAt = DateTimeOffset.Now.AddHours(-i), BodyPlaintext = "Body " + i,
            }).ToList();

            public override SearchResult SearchMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken)) => args.ReadStatus == "unread"
                ? new SearchResult { TotalMatches = 0 }
                : new SearchResult { Messages = _mail.Take(args.MaxResults).Select(m => new MessageSummary { Id = m.Id, From = m.From, Subject = m.Subject, ReceivedAt = m.ReceivedAt }).ToList(), TotalMatches = _mail.Count };
            public override IReadOnlyList<MessageDetail> ReadMessages(string[] ids, bool includeBody, int maxItems, CancellationToken ct = default(CancellationToken)) =>
                _mail.Where(m => ids.Contains(m.Id)).ToList();
            public override IReadOnlyList<AggregationBucket> AggregateMessages(AggregateMessagesArgs args, CancellationToken ct = default(CancellationToken)) => new AggregationBucket[0];
        }
    }
}
