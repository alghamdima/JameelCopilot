using System.Linq;
using System.Threading.Tasks;
using JameelCopilot.Services.Tools;
using Newtonsoft.Json.Linq;
using Xunit;

namespace JameelCopilot.Tests.Services.Tools
{
    /// <summary>An email body as the model reads it.</summary>
    public class MailTextTests
    {
        private const string Own = "Hi Alex,\n\nThe vendor list is attached. Please confirm by Thursday.\n\nSara";

        private static string Bulk(string body, string subject = "RE: Atlas") => MailText.ForModel(body, subject, keepThread: false, out _);

        [Theory]
        [InlineData("\n\n-----Original Message-----\nFrom: Omar\nSent: Monday\nSubject: Atlas\n\nOld text the model has already seen.")]
        [InlineData("\n\n________________________________\nFrom: Omar Khalid <omar@example.com>\nSent: Monday, 3 March 2026 10:00\nTo: Sara\n\nOld text.")]
        [InlineData("\n\nOn Mon, 3 Mar 2026 at 10:00, Omar Khalid <omar@example.com> wrote:\n> Old text.\n> More.")]
        [InlineData("\n\nFrom: Omar Khalid\nDate: Mon, 3 Mar 2026\nSubject: Atlas\n\nOld text.")]
        [InlineData("\n\n-----الرسالة الأصلية-----\nمن: عمر\nإلى: سارة\n\nنص قديم.")]
        [InlineData("\n\nمن: عمر خالد\nتم الإرسال: الاثنين 3 مارس 2026\nإلى: سارة\n\nنص قديم.")]
        public void ABulkRead_DropsTheQuotedEarlierMessages(string quoted)
        {
            var text = Bulk(Own + quoted);

            Assert.Equal(Own + "\n\n" + MailText.QuotedRemoved, text);
        }

        // Reading one email: the quote is its thread ("summarize this thread").
        [Fact]
        public void OneEmail_KeepsItsThread()
        {
            var body = Own + "\n\n-----Original Message-----\nFrom: Omar\nSent: Monday\n\nThe decision is in this old text.";

            var text = MailText.ForModel(body, "RE: Atlas", keepThread: true, out var cut);

            Assert.Contains("The decision is in this old text.", text);
            Assert.False(cut);
        }

        [Theory]
        [InlineData("FW: Contract draft")]
        [InlineData("Fwd: Contract draft")]
        [InlineData("إعادة توجيه: مسودة العقد")]
        public void AForward_KeepsWhatItForwards(string subject)
        {
            var body = "FYI, see the contract terms from the vendor below - they need legal review.\n\n-----Original Message-----\nFrom: Vendor\nSent: Monday\n\nThe terms.";

            Assert.Contains("The terms.", Bulk(body, subject));
        }

        // "See below." alone: the quote is the message.
        // A request's own "From: / Date:" lines are not a quote header (that has a To or Subject line too).
        [Fact]
        public void ARequestsOwnFromAndDateLines_Stay()
        {
            var body = "Please book my trip for the Atlas workshop:\nFrom: Riyadh\nDate of travel: 3 March\nReturn: 7 March";

            Assert.Equal(body, Bulk(body));
        }

        // In an inline reply the quoted lines are the questions being answered.
        [Fact]
        public void AnInlineReply_KeepsItsQuotedQuestions()
        {
            var body = "> Can we ship on Monday as planned?\nYes, the trucks are booked.\n> Is the budget approved?\nNot yet.";

            Assert.Equal(body, Bulk(body));
        }

        [Fact]
        public void ATaggedForward_IsAForward()
        {
            var body = "FYI, see the contract terms from the vendor below - they need legal review.\n\n-----Original Message-----\nFrom: Vendor\nSent: Monday\n\nThe terms.";

            Assert.Contains("The terms.", Bulk(body, "[EXTERNAL] FW: Vendor terms"));
        }

        [Fact]
        public void LittleOwnText_KeepsTheQuote()
        {
            var body = "See below.\n\n-----Original Message-----\nFrom: Omar\nSent: Monday\n\nThe question you need to answer.";

            Assert.Contains("The question you need to answer.", Bulk(body));
        }

        [Fact]
        public void Clean_DropsWhatCostsTokensAndSaysNothing()
        {
            var body = "Hello" + (char)0x200B + " team,\r\n" + (char)0xA0 + "\r\n" + (char)0xA0 + "\r\n\r\nTrack it here https://track.example.com/c/9?utm_source=mail&id=" + new string('a', 60)
                + " please.\n" + new string('=', 70) + "\nToken: " + string.Concat(Enumerable.Repeat("Q7x", 25)) + "\nBranch\t1,200\tPort\n  End   of   note.   ";

            var text = MailText.Clean(body);

            Assert.Equal("Hello team,\n\nTrack it here https://track.example.com/c/9 please.\nToken: [...]\nBranch\t1,200\tPort\n End of note.", text);
        }

        [Fact]
        public void ShortLinksDocumentPathsAndArabicText_Stay()
        {
            var body = "التفاصيل في https://example.com/a والملف https://contoso.example.com/sites/Finance/Shared%20Documents/Budget2026_Final_Board_Pack.xlsx"
                + " في Finance/Shared-Documents/2026/Quarterly_Reports/Board_Pack_Final وشكراً.";

            Assert.Equal(body, MailText.Clean(body));
        }

        [Fact]
        public void ALongEmail_IsCutAtABreak_AndSaysSo()
        {
            var body = string.Join("\n", Enumerable.Range(1, 400).Select(i => "Line " + i + " of a long report about the warehouse move."));

            var text = MailText.ForModel(body, "Report", keepThread: true, out var cut);

            Assert.True(cut);
            Assert.True(text.Length <= MailText.MaxChars + MailText.CutNotice.Length + 2);
            Assert.EndsWith("move.\n\n" + MailText.CutNotice, text);
            Assert.StartsWith("Line 1 of", text);
        }

        [Fact]
        public void NoBody_IsEmpty()
        {
            Assert.Equal("", MailText.ForModel(null, null, keepThread: false, out var cut));
            Assert.False(cut);
        }

        // -- through the tools ------------------------------------------------

        private sealed class OneEmail : MinimalSurface
        {
            private readonly MessageDetail _m;
            public OneEmail(string body) => _m = new MessageDetail { Id = "m1", Subject = "RE: Atlas", BodyPlaintext = body, ConversationTopic = "Atlas" };
            public override MessageDetail ReadMessage(string messageId, bool includeFullBody) => _m;
            public override System.Collections.Generic.IReadOnlyList<MessageDetail> ReadMessages(string[] ids, bool includeBody, int maxItems, System.Threading.CancellationToken ct = default(System.Threading.CancellationToken)) => new[] { _m };
        }

        [Fact]
        public async Task TheBulkReadTool_DropsTheQuote_AndTheOneEmailTool_CutsALongThread()
        {
            var quoted = Own + "\n\n-----Original Message-----\nFrom: Omar\nSent: Monday\n\n" + string.Join("\n", Enumerable.Repeat("An older message in the thread.", 400));

            var bulk = JObject.Parse(await new OutlookReadMessagesTool().ExecuteAsync("{\"ids\":[\"m1\"]}", new OneEmail(quoted), default(System.Threading.CancellationToken)));
            var one = JObject.Parse(await new OutlookReadMessageTool().ExecuteAsync("{\"message_id\":\"m1\"}", new OneEmail(quoted), default(System.Threading.CancellationToken)));

            Assert.Equal(Own + "\n\n" + MailText.QuotedRemoved, (string)bulk["messages"][0]["body_plaintext"]);
            Assert.False((bool)bulk["messages"][0]["body_truncated"]);
            Assert.Contains("An older message in the thread.", (string)one["body_plaintext"]);
            Assert.True((bool)one["body_truncated"]);
        }
    }
}
