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
        private const string Reply =
            "<html><head><style>p{margin:0}</style></head><body lang=EN-US style='word-wrap:break-word'>" +
            "<div id=divRplyFwdMsg><b>From:</b> Sara</div><p>Original question</p></body></html>";

        [Fact]
        public void TheText_GoesAboveTheQuotedMessage()
        {
            var html = ComposeDocument.InsertAtTopOfHtml(Reply, "Thanks Sara,\nIt is attached.");

            Assert.StartsWith("<html><head><style>p{margin:0}</style></head><body lang=EN-US style='word-wrap:break-word'><div>Thanks Sara,<br>It is attached.</div><br><div id=divRplyFwdMsg>", html);
            Assert.EndsWith("<p>Original question</p></body></html>", html);
        }

        [Fact]
        public void TheText_IsEscaped_NotMarkup()
        {
            var html = ComposeDocument.InsertAtTopOfHtml("<body>", "<script>x</script> & \"q\"\r\nline 2");

            Assert.Equal("<body><div>&lt;script&gt;x&lt;/script&gt; &amp; &quot;q&quot;<br>line 2</div><br>", html);
        }

        [Theory]
        [InlineData(null, "<div>Hi</div><br>")]
        [InlineData("", "<div>Hi</div><br>")]
        [InlineData("<p>no body tag</p>", "<div>Hi</div><br><p>no body tag</p>")]
        [InlineData("<BODY>x</BODY>", "<BODY><div>Hi</div><br>x</BODY>")]
        public void WithoutABodyTag_TheTextLeads(string html, string expected)
        {
            Assert.Equal(expected, ComposeDocument.InsertAtTopOfHtml(html, "Hi"));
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
            Assert.DoesNotContain("draft.Body = args.BodyPlaintext", method);
            foreach (var verb in new[] { ".Send(", ".Display(" }) Assert.DoesNotContain(verb, method);
        }
    }
}
