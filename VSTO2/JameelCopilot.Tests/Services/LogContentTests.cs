using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using JameelCopilot.Tests.Helpers;
using Xunit;

namespace JameelCopilot.Tests.Services
{
    /// <summary>What the panes write to the trace log about a chat turn.</summary>
    public class LogContentTests
    {
        [Theory]
        [InlineData("TaskPane", "Chat", "ChatController.cs")]
        [InlineData("TaskPane", "InboxCopilot", "InboxCopilotController.cs")]
        public void Controllers_LogNoMessageTextToolArgumentsOrResults(string a, string b, string c)
        {
            var source = RepoFiles.ReadWithParts("VSTO2", "JameelCopilot", a, b, c);

            // The start of a web message is the user's prompt; arguments and
            // result summaries are mail content.
            Assert.DoesNotContain("json.Substring", source);
            Assert.DoesNotContain("argsJson.Substring", source);
            Assert.DoesNotContain("\" summary=\" + summary", source);
            Assert.Contains("TraceLog.Write(\"WebMessageReceived: \" + type", source);
        }

        // A search's filter holds the user's words and the people searched for; the log takes its length only.
        [Fact]
        public void NoTraceLine_WritesASearchFilterQueryOrAddress()
        {
            var root = Path.GetDirectoryName(RepoFiles.Find("VSTO2", "JameelCopilot", "JameelCopilot.csproj"));
            var content = new Regex(@"(\b(filter|effectiveFilter|query)|\bargs\.(To|From|Cc|Query|SubjectContains|BodyContains))\b(?!\s*\??\.Length)");
            var obj = Path.DirectorySeparatorChar + "obj" + Path.DirectorySeparatorChar;
            var leaks = Directory.GetFiles(root, "*.cs", SearchOption.AllDirectories)
                .Where(f => !f.Contains(obj))
                .SelectMany(f => TraceStatements(File.ReadAllText(f))
                    .Where(s => content.IsMatch(s))
                    .Select(s => Path.GetFileName(f) + ": " + s))
                .ToList();

            Assert.Empty(leaks);

            // The blanking above would hide $"...{filter}...": an interpolated trace line is checked as written.
            var interpolated = new Regex(@"TraceLog\.Write\(\s*\$@?""[^""]*\{\s*(filter|effectiveFilter|query|args\.(To|From|Cc|Query|SubjectContains|BodyContains))\b");
            Assert.Empty(Directory.GetFiles(root, "*.cs", SearchOption.AllDirectories)
                .Where(f => !f.Contains(obj) && interpolated.IsMatch(File.ReadAllText(f))));
        }

        // Outlook's error text for a bad search condition can quote the condition, which holds the user's
        // words; the tools log TraceLog.Code(ex) (type and HRESULT) instead.
        [Fact]
        public void TheTools_LogErrorCodes_NotErrorText()
        {
            var tools = Path.GetDirectoryName(RepoFiles.Find("VSTO2", "JameelCopilot", "Services", "Tools", "IOutlookTool.cs"));
            var exports = Path.GetDirectoryName(RepoFiles.Find("VSTO2", "JameelCopilot", "Services", "Export", "PdfRenderer.cs"));
            var panes = Path.GetDirectoryName(RepoFiles.Find("VSTO2", "JameelCopilot", "TaskPane", "AITaskPane.cs"));
            // .Message, or the whole exception ("+ ex"), whose text starts with its message.
            var whole = new Regex(@"\+\s*ex\b(?!\s*\.)");
            var texts = Directory.GetFiles(tools, "*.cs").Concat(Directory.GetFiles(exports, "*.cs")).Concat(Directory.GetFiles(panes, "*.cs", SearchOption.AllDirectories))
                .SelectMany(f => TraceStatements(File.ReadAllText(f)).Where(s => s.Contains(".Message") || whole.IsMatch(s)).Select(s => Path.GetFileName(f) + ": " + s))
                .ToList();

            Assert.Empty(texts);
        }

        // What the user reads of an error comes from ApiErrors (CLAUDE.md), never an exception's own text.
        [Fact]
        public void ThePanes_ShowNoExceptionTextToTheUser()
        {
            var panes = Path.GetDirectoryName(RepoFiles.Find("VSTO2", "JameelCopilot", "TaskPane", "AITaskPane.cs"));
            var shown = Directory.GetFiles(panes, "*.cs", SearchOption.AllDirectories)
                .SelectMany(f => File.ReadAllLines(f).Where(l => l.Contains("showError(") && l.Contains(".Message")).Select(l => Path.GetFileName(f) + ": " + l.Trim()))
                .ToList();

            Assert.Empty(shown);
            // Stronger: no exception's text is handled in the panes at all (labels, export cards, bubbles).
            Assert.Empty(Directory.GetFiles(panes, "*.cs", SearchOption.AllDirectories).Where(f => File.ReadAllText(f).Contains("ex.Message")));
        }

        [Fact]
        public void AnErrorCode_IsTheTypeAndHresult()
        {
            Assert.Equal("COMException 0x80020009", JameelCopilot.Diagnostics.TraceLog.Code(new System.Runtime.InteropServices.COMException("Cannot parse condition 'salary'", unchecked((int)0x80020009))));
            Assert.Equal("", JameelCopilot.Diagnostics.TraceLog.Code(null));
        }

        [Fact]
        public void TheGuard_SeesAFilterInATraceLine()
        {
            var lines = TraceStatements("TraceLog.Write(\"start \" + (x ? \"a\" : \"b\")\n + \" filter=\" + filter, \"Host\"); TraceLog.Write(\"n=\" + filter?.Length);").ToList();

            Assert.Equal(2, lines.Count);
            Assert.Matches(@"\+ filter,", lines[0]);
            Assert.DoesNotContain("filter=", lines[0]);   // literals are blanked
            Assert.Contains("filter?.Length", lines[1]);
        }

        // Each TraceLog.Write(...) call with its string literals blanked, so only the code that builds the line is left.
        private static IEnumerable<string> TraceStatements(string source)
        {
            var code = Regex.Replace(source, "\"(?:[^\"\\\\\\n]|\\\\.)*\"", "\"\"");
            for (var at = code.IndexOf("TraceLog.Write("); at >= 0; at = code.IndexOf("TraceLog.Write(", at + 1))
            {
                var depth = 0;
                var end = at + "TraceLog.Write".Length;
                for (; end < code.Length; end++)
                {
                    if (code[end] == '(') depth++;
                    else if (code[end] == ')' && --depth == 0) break;
                }
                yield return Regex.Replace(code.Substring(at, end - at + 1), @"\s+", " ");
            }
        }
    }
}
