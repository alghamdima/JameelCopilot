using System.Collections.Generic;
using JameelCopilot.Services;
using Newtonsoft.Json.Linq;
using Xunit;

namespace JameelCopilot.Tests.Services
{
    /// <summary>What a period's summary asks of each batch and of the merge, and what the host keeps.</summary>
    public class PeriodSummaryTests
    {
        [Theory]
        [InlineData("Arabic")]
        [InlineData("English")]
        public void TheInstructions_NameTheLanguage_TheFormat_AndTheIds(string language)
        {
            foreach (var instructions in new[] { PeriodSummary.BatchInstructions(language), PeriodSummary.MergeInstructions(language) })
            {
                Assert.Contains("Reply language: " + language + ".", instructions);
                Assert.Contains("{\"topics\":[{\"topic\":", instructions);
                Assert.Contains("Use only ids given under Context.", instructions);
            }
        }

        [Fact]
        public void Keep_TakesOnlyKnownIds_AndAtMostTheTopicsAsked()
        {
            var answer = JObject.Parse("{\"topics\":[" +
                "{\"topic\":\"Atlas\",\"summary\":\"Budget approved.\",\"ids\":[\"m1\",\"m9\",\"m1\"]}," +
                "{\"topic\":\"Logistics\",\"summary\":\"Move on 1 April.\",\"ids\":[\"m2\"]}," +
                "{\"topic\":\"\",\"summary\":\"no title\",\"ids\":[]}]," +
                "\"needs_reply\":[{\"id\":\"m2\",\"why\":\"Confirm.\"},{\"id\":\"m9\",\"why\":\"Forged.\"}]}");

            var kept = PeriodSummary.Keep(answer, new HashSet<string> { "m1", "m2" }, maxTopics: 1);

            Assert.Single(kept["topics"]);
            Assert.Equal(new[] { "m1" }, kept["topics"][0]["ids"].ToObject<string[]>());
            Assert.Equal("m2", (string)Assert.Single(kept["needs_reply"])["id"]);
        }
    }
}
