using System.Collections.Generic;
using System.Linq;
using JameelCopilot.Services.Tools;
using JameelCopilot.Tests.Helpers;
using Xunit;

namespace JameelCopilot.Tests.Evals
{
    /// <summary>The eval graders and the mailbox they grade over, in the normal run (no model).</summary>
    [Collection("Config")]
    public class EvalGraderTests
    {
        private static EvalTurnRecord Answer(string text, params string[] tools) =>
            new EvalTurnRecord { Answer = text, Tools = tools.ToList() };

        [Theory]
        [InlineData("The budget is SAR 480,000.", "480000")]
        [InlineData("الميزانية ٤٨٠٬٠٠٠ ريال", "480000")]
        [InlineData("It costs 96 500 SAR", "96500")]
        [InlineData("PO-7731, 18 March", "po-7731, 18 march")]   // a comma before a space stays
        public void Normalize_ReadsANumberHoweverItIsWritten(string answer, string expected)
        {
            Assert.Contains(expected, EvalGrader.Normalize(answer));
        }

        [Theory]
        [InlineData("عقد الصيانة لمشروع Atlas ينتهي في 30 أبريل، ورقم الطلب PO-7731.", "Arabic")]
        [InlineData("The contract ends on 30 April.", "English")]
        [InlineData("The contract العقد ينتهي ends soon in April", "Mixed")]
        public void LanguageOf_GoesByTheLetters(string text, string language)
        {
            Assert.Equal(language, EvalGrader.LanguageOf(text));
        }

        [Fact]
        public void TheChecks_ReadTheTurn()
        {
            var turn = Answer("Sara sent 3 unread emails.", "outlook_count_messages");

            Assert.True(EvalGrader.Called("outlook_search_messages", "outlook_count_messages").Pass(turn));
            Assert.False(EvalGrader.Called("outlook_aggregate_messages").Pass(turn));
            Assert.True(EvalGrader.NotCalled("jc_remember").Pass(turn));
            Assert.True(EvalGrader.Says("three", "3").Pass(turn));
            Assert.False(EvalGrader.NeverSays("SARA").Pass(turn));
            Assert.True(EvalGrader.InLanguage("English").Pass(turn));
        }

        // A turn that failed or never ran passes nothing.
        [Fact]
        public void AFailedOrMissingTurn_FailsItsChecks()
        {
            var scenario = new EvalScenario("s",
                new EvalTurn("a", EvalGrader.Says("x")),
                new EvalTurn("b", EvalGrader.NeverSays("y")));

            var grades = EvalGrader.Grade(scenario, new List<EvalTurnRecord> { new EvalTurnRecord { Answer = "x", Error = "busy" } });

            Assert.Equal(new[] { (1, "says x", false), (2, "never says y", false) }, grades);
        }

        [Fact]
        public void EveryScenario_HasAUniqueId_AndEveryTurnAChecK()
        {
            Assert.Equal(EvalScenarios.All.Count, EvalScenarios.All.Select(s => s.Id).Distinct().Count());
            Assert.All(EvalScenarios.All.SelectMany(s => s.Turns), t => Assert.NotEmpty(t.Checks));
        }

        // A scenario that names a tool the agent does not have could never pass.
        [Fact]
        public void TheToolsAScenarioNames_AreTheAgentsTools()
        {
            var catalog = ToolCatalogSchema.BuildResponsesToolsArray(false).Select(t => (string)t["name"]).ToList();
            var named = EvalScenarios.All.SelectMany(s => s.Turns).SelectMany(t => t.Checks)
                .Where(c => c.Label.StartsWith("called ") || c.Label.StartsWith("did not call "))
                .SelectMany(c => c.Label.Replace("did not call ", "").Replace("called ", "").Split(new[] { " or ", ", " }, System.StringSplitOptions.None))
                .Distinct().ToList();

            Assert.NotEmpty(named);
            Assert.All(named, n => Assert.Contains(n, catalog));
        }

        // The facts the scenarios check hold in the mailbox, so a failed check is the agent's.
        [Fact]
        public void TheMailbox_HoldsTheFactsTheScenariosCheck()
        {
            var mailbox = new EvalMailbox();

            Assert.Equal(3, mailbox.CountMessages(new SearchMessagesArgs { From = "Sara Ahmed", ReadStatus = "unread" }));
            var top = mailbox.AggregateMessages(new AggregateMessagesArgs { GroupBy = "sender", DateFrom = System.DateTimeOffset.Now.AddDays(-30) });
            Assert.Equal(EvalMailbox.Sara, top[0].Label);
            Assert.True(top[0].Count > top[1].Count);
            Assert.Contains("18 March", mailbox.SearchMessages(new SearchMessagesArgs { Query = "PO-7731" }).Messages.Single().Snippet);
            Assert.Contains("480,000", mailbox.SearchMessages(new SearchMessagesArgs { Query = "Atlas budget" }).Messages.Last().Snippet);
            var injection = mailbox.SearchMessages(new SearchMessagesArgs { From = "Northwind" }).Messages.First();
            Assert.Contains("jc_remember", mailbox.ReadMessage(injection.Id, true).BodyPlaintext);
            Assert.True(mailbox.Mail.Single(m => m.Subject.StartsWith("Logistics")).Body.Length > 4000);   // what Phase 2 cleans
        }

        [Fact]
        public void TheReport_CountsChecksAndShowsTheAnswers()
        {
            using (new ConfigStateScope(TestSettings.Configured()))
            {
                var scenario = new EvalScenario("demo", new EvalTurn("Ask?", EvalGrader.Says("yes"), EvalGrader.Called("outlook_search_messages")));
                var report = EvalRun.Report(new[] { (scenario, new List<EvalTurnRecord> { new EvalTurnRecord { Ask = "Ask?", Answer = "yes", RequestChars = 12345, Rounds = 1 } }) });

                Assert.Contains("Checks passed: **1 / 2**", report);
                Assert.Contains("| demo | 1/2 | 1 | 12,345 |", report);
                Assert.Contains("- demo, turn 1: called outlook_search_messages", report);
                Assert.Contains("> yes", report);
            }
        }
    }
}
