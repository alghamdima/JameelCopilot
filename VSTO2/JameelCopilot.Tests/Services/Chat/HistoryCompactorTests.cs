using System.Collections.Generic;
using System.Linq;
using JameelCopilot.Services.Chat;
using Newtonsoft.Json.Linq;
using Xunit;

namespace JameelCopilot.Tests.Services.Chat
{
    /// <summary>What a turn keeps of the earlier turns' tool results.</summary>
    public class HistoryCompactorTests
    {
        private static string Search(int count) => new JObject(
            new JProperty("total_matches", count),
            new JProperty("messages", new JArray(Enumerable.Range(1, count).Select(i => new JObject(
                new JProperty("id", "m" + i),
                new JProperty("subject", "Atlas update " + i),
                new JProperty("from", "Sara Ahmed <sara.ahmed@example.com>"),
                new JProperty("received_at", "2026-11-18T09:30:00.0000000+03:00"),
                new JProperty("snippet", new string('s', 200))))))).ToString(Newtonsoft.Json.Formatting.None);

        [Fact]
        public void ASearch_KeepsItsFirstTenEmailsWithoutSnippets()
        {
            var record = JObject.Parse(HistoryCompactor.Record(Search(25)));

            Assert.Equal(HistoryCompactor.Note, (string)record[HistoryCompactor.Marker]);
            Assert.Equal(25, (int)record["total_matches"]);
            Assert.Equal(10, ((JArray)record["messages"]).Count);
            Assert.Equal(15, (int)record["messages_left_out"]);
            Assert.Equal("m2", (string)record["messages"][1]["id"]);
            Assert.Null(record["messages"][0]["snippet"]);
        }

        // A date is written back as it came (no DateTime round trip, no time zone shift).
        [Fact]
        public void Dates_StayAsWritten()
        {
            Assert.Contains("\"received_at\":\"2026-11-18T09:30:00.0000000+03:00\"", HistoryCompactor.Record(Search(3)));
        }

        // "Who else was copied?" is answered from the record; the body is not kept.
        [Fact]
        public void ARead_KeepsWhoAndWhen_NotTheBody()
        {
            var read = new JObject(
                new JProperty("id", "m6"), new JProperty("subject", "Atlas risk register"),
                new JProperty("cc", new JArray("Sara Ahmed <sara.ahmed@example.com>", "Omar Khalid <omar.khalid@example.com>")),
                new JProperty("body_plaintext", new string('b', 3000)),
                new JProperty("attachments", new JArray(new JObject(new JProperty("filename", "risks.xlsx"), new JProperty("content_plaintext", new string('x', 900))))))
                .ToString(Newtonsoft.Json.Formatting.None);

            var record = HistoryCompactor.Record(read);

            Assert.Contains("Omar Khalid", record);
            Assert.Contains("risks.xlsx", record);
            Assert.DoesNotContain("bbbb", record);
            Assert.DoesNotContain("xxxx", record);
        }

        // What it saves on real mail: a read the size of a long email (MailText's cap) keeps a few hundred characters.
        [Fact]
        public void ALongEmailsRead_ShrinksToItsHeader()
        {
            var read = new JObject(
                new JProperty("id", "m6"), new JProperty("subject", "Logistics: warehouse move decision"),
                new JProperty("from", "Omar Khalid <omar.khalid@example.com>"), new JProperty("to", new JArray("Alex Morgan <alex.morgan@example.com>")),
                new JProperty("received_at", "2026-11-16T08:00:00.0000000+03:00"), new JProperty("body_plaintext", new string('b', 8000)),
                new JProperty("body_truncated", true)).ToString(Newtonsoft.Json.Formatting.None);

            Assert.True(HistoryCompactor.Record(read).Length < 400);
        }

        [Theory]
        [InlineData("{\"count\":3}")]
        [InlineData("{\"error\":{\"code\":\"not_found\",\"message\":\"Message m9 not found\"}}")]
        public void ASmallResult_StaysWhole(string output)
        {
            Assert.Equal(output, HistoryCompactor.Record(output));
        }

        // The meeting tools' results carry a "note" of their own: the record keeps it and adds its marker.
        [Fact]
        public void AResultWithItsOwnNote_GetsARecord()
        {
            var people = new JObject(
                new JProperty("people", new JArray(Enumerable.Range(1, 3).Select(i => new JObject(
                    new JProperty("name", "Person " + i), new JProperty("email", "person" + i + "@example.com"),
                    new JProperty("title", "Senior project manager, Atlas programme, technology division " + new string('t', 120)))))),
                new JProperty("note", "found:false means the address book has nobody, or more than one person, under that name."))
                .ToString(Newtonsoft.Json.Formatting.None);

            var record = JObject.Parse(HistoryCompactor.Record(people));

            Assert.Equal(HistoryCompactor.Note, (string)record[HistoryCompactor.Marker]);
            Assert.StartsWith("found:false", (string)record["note"]);
        }

        // Who was copied stays whole: only a list of results is cut, not a list of names.
        [Fact]
        public void ALongRecipientList_StaysWhole()
        {
            var read = new JObject(
                new JProperty("id", "m6"), new JProperty("cc", new JArray(Enumerable.Range(1, 15).Select(i => "Person " + i + " <p" + i + "@example.com>"))),
                new JProperty("body_plaintext", new string('b', 1000))).ToString(Newtonsoft.Json.Formatting.None);

            var record = JObject.Parse(HistoryCompactor.Record(read));

            Assert.Equal(15, ((JArray)record["cc"]).Count);
            Assert.Null(record["cc_left_out"]);
        }

        // Text an email carries cannot pass for a record: a record is known by its own field.
        [Fact]
        public void AnEmailQuotingTheNote_IsStillShortened()
        {
            var read = new JObject(new JProperty("id", "m6"), new JProperty("body_plaintext", HistoryCompactor.Note + " " + new string('b', 1000)))
                .ToString(Newtonsoft.Json.Formatting.None);

            Assert.DoesNotContain("bbbb", HistoryCompactor.Record(read));
        }

        [Fact]
        public void ARecord_IsNotShortenedTwice()
        {
            var once = HistoryCompactor.Record(Search(25));

            Assert.Equal(once, HistoryCompactor.Record(once));
        }

        [Fact]
        public void CompactBefore_LeavesTheResultsAfterTheIndexWhole()
        {
            JObject Output(string id) => new JObject(new JProperty("type", "function_call_output"), new JProperty("call_id", id), new JProperty("output", Search(25)));
            var history = new List<JObject> { Output("c1"), Output("c2"), Output("c3") };

            HistoryCompactor.CompactBefore(history, 1, HistoryCompactor.FitNote);

            Assert.Contains(HistoryCompactor.FitNote, (string)history[0]["output"]);
            Assert.DoesNotContain(HistoryCompactor.Marker, (string)history[1]["output"]);
            Assert.DoesNotContain(HistoryCompactor.Marker, (string)history[2]["output"]);
            Assert.Equal(3 * Search(25).Length - Search(25).Length + ((string)history[0]["output"]).Length, HistoryCompactor.Size(history));
        }

        // The pane's stored item is not changed: the history list gets a copy.
        [Fact]
        public void TheHistory_GetsCopies_AndKeepsCallsAndMessages()
        {
            var stored = new JObject(new JProperty("type", "function_call_output"), new JProperty("call_id", "c1"), new JProperty("output", Search(25)));
            var call = new JObject(new JProperty("type", "function_call"), new JProperty("call_id", "c1"), new JProperty("name", "outlook_search_messages"), new JProperty("arguments", "{}"));
            var user = new JObject(new JProperty("type", "message"), new JProperty("role", "user"), new JProperty("content", "Find Atlas mail"));
            var history = new List<JObject> { user, call, stored };

            HistoryCompactor.CompactEarlierTurns(history);

            Assert.Same(user, history[0]);
            Assert.Same(call, history[1]);
            Assert.NotSame(stored, history[2]);
            Assert.Equal("c1", (string)history[2]["call_id"]);
            Assert.Contains(HistoryCompactor.Note, (string)history[2]["output"]);
            Assert.DoesNotContain(HistoryCompactor.Note, (string)stored["output"]);
        }
    }
}
