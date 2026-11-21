using System;
using System.IO;
using JameelCopilot.Services.Tools;
using JameelCopilot.Tests.Helpers;
using Xunit;

namespace JameelCopilot.Tests.Services.Tools
{
    /// <summary>
    /// A reply the model saves to Drafts (outlook_create_draft): its text goes
    /// above the quoted message, which keeps its layout.
    /// </summary>
    public class ComposeDocumentHtmlTests
    {
        private const string Para = "<p class=MsoNormal>";
        private const string Gap = "<p class=MsoNormal>&nbsp;</p>";

        // The shape of Outlook's Reply(): Word's section, then the header of the quoted message.
        private const string Reply =
            "<html><head><style>p.MsoNormal{font-family:Calibri}</style></head><body lang=EN-US style='word-wrap:break-word'>" +
            "<div class=WordSection1><p class=MsoNormal>&nbsp;</p><div id=divRplyFwdMsg><b>From:</b> Sara</div>" +
            "<p class=MsoNormal>Original question</p></div></body></html>";

        [Fact]
        public void TheText_GoesAboveTheQuotedMessage_InTheMessagesOwnStyle()
        {
            var html = ComposeDocument.InsertAtTopOfHtml(Reply, "Thanks Sara,\n\nIt is attached.");

            Assert.StartsWith("<html><head><style>p.MsoNormal{font-family:Calibri}</style></head><body lang=EN-US style='word-wrap:break-word'>" +
                "<div class=WordSection1>" + Para + "Thanks Sara,</p>" + Gap + Para + "It is attached.</p>" + Gap + "<p class=MsoNormal>&nbsp;</p><div id=divRplyFwdMsg>", html);
            Assert.EndsWith("<p class=MsoNormal>Original question</p></div></body></html>", html);
        }

        [Theory]
        [InlineData("<body><div class=\"WordSection1\" lang=AR>x</div></body>", "<body><div class=\"WordSection1\" lang=AR>")]
        [InlineData("<body><DIV CLASS='WordSection1'>x</DIV></body>", "<body><DIV CLASS='WordSection1'>")]
        public void TheWordSection_IsFound_HoweverItIsWritten(string html, string start)
        {
            Assert.StartsWith(start + Para + "Hi</p>" + Gap, ComposeDocument.InsertAtTopOfHtml(html, "Hi"));
        }

        [Fact]
        public void TheText_IsEscaped_NotMarkup()
        {
            var html = ComposeDocument.InsertAtTopOfHtml("<body>", "<script>x</script> & \"q\"\r\nline 2");

            Assert.Equal("<body>" + Para + "&lt;script&gt;x&lt;/script&gt; &amp; &quot;q&quot;</p>" + Para + "line 2</p>" + Gap, html);
        }

        [Theory]
        [InlineData(null, "")]
        [InlineData("", "")]
        [InlineData("<p>no body tag</p>", "<p>no body tag</p>")]
        public void WithoutABodyTag_TheTextLeads(string html, string rest)
        {
            Assert.Equal(Para + "Hi</p>" + Gap + rest, ComposeDocument.InsertAtTopOfHtml(html, "Hi"));
        }

        // A WordSection1 further down is the quoted message's own: the text must not go inside the quote.
        [Fact]
        public void AWordSectionInsideTheQuote_IsNotWhereTheTextGoes()
        {
            var html = "<body><div id=divRplyFwdMsg><b>From:</b> Sara</div><div class=WordSection1><p>Her text</p></div></body>";

            Assert.Equal("<body>" + Para + "Hi</p>" + Gap + "<div id=divRplyFwdMsg>", ComposeDocument.InsertAtTopOfHtml(html, "Hi").Substring(0, ("<body>" + Para + "Hi</p>" + Gap + "<div id=divRplyFwdMsg>").Length));
        }

        [Fact]
        public void ALineOfSpaces_IsAGap_AndALoneReturnBreaksTheLine()
        {
            Assert.Equal("<body>" + Para + "Thanks,</p>" + Gap + Para + "Ahmed</p>" + Para + "PS</p>" + Gap,
                ComposeDocument.InsertAtTopOfHtml("<body>", "Thanks,\n  \nAhmed\rPS"));
        }

        [Fact]
        public void WithABodyButNoWordSection_TheTextFollowsTheBody()
        {
            Assert.Equal("<BODY>" + Para + "Hi</p>" + Gap + "x</BODY>", ComposeDocument.InsertAtTopOfHtml("<BODY>x</BODY>", "Hi"));
        }

        // Assigning Body on Outlook's Reply() replaced the quoted thread with the text alone.
        [Fact]
        public void CreateDraft_KeepsTheThreadOfAReply()
        {
            var surface = File.ReadAllText(RepoFiles.Find("VSTO2", "JameelCopilot", "Services", "Tools", "LiveOutlookSurface.cs"));
            var method = surface.Substring(surface.IndexOf("public CreatedDraft CreateDraft(", StringComparison.Ordinal));
            method = method.Substring(0, method.IndexOf("public bool MarkAsRead(", StringComparison.Ordinal));

            Assert.Contains("draft.HTMLBody = ComposeDocument.InsertAtTopOfHtml(draft.HTMLBody, text);", method);
            Assert.Contains("if (!isReply) draft.Body = text;", method);
            Assert.Contains("draft.BodyFormat = Outlook.OlBodyFormat.olFormatHTML;", method);   // rich text is converted, not flattened
            Assert.DoesNotContain("draft.Body = args.BodyPlaintext", method);
            foreach (var verb in new[] { ".Send(", ".Display(" }) Assert.DoesNotContain(verb, method);
        }

        // Outlook's marks after a write before them: the same distance from the end. A signature mark that had taken
        // in the user's text (it started at 40, inside the replaced 0-60) starts after the new text.
        [Theory]
        [InlineData(100, 0, 300, 350, 150)]     // Insert at the top: the mark moves by what was inserted
        [InlineData(60, 60, 300, 280, 40)]      // Replace up to the mark: it starts where the new text ends
        [InlineData(40, 60, 300, 280, 40)]      // the mark was inside the replaced text: it starts where the new text ends
        [InlineData(300, 60, 300, 280, 280)]    // a mark's end at the document's end stays there
        public void MarkAfter_KeepsTheDistanceFromTheEnd(int mark, int changedUpTo, int oldEnd, int newEnd, int expected)
        {
            Assert.Equal(expected, ComposeDocument.MarkAfter(mark, changedUpTo, oldEnd, newEnd));
        }

        // Every write keeps the marks; the selection is not read through ActiveWindow, which threw while the pane had
        // the focus; a new email's read asks Word for no range at the document's end. Outlook-only: checked by hand too.
        [Fact]
        public void ComposeDocument_KeepsMarks_AndReadsWhatWordCanGive()
        {
            var source = File.ReadAllText(RepoFiles.Find("VSTO2", "JameelCopilot", "Services", "Tools", "ComposeDocument.cs"));

            Assert.Equal(3, System.Text.RegularExpressions.Regex.Matches(source, @"\bKeepMarks\(doc, ").Count);
            Assert.DoesNotContain(".ActiveWindow", source);
            Assert.Contains("quotedStart < end ? doc.Range(quotedStart, end).Text : \"\"", source);
        }
    }
}
