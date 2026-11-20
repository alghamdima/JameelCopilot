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
        // words; the add-in logs TraceLog.Code(ex) or TraceLog.Failure(ex) (type, HRESULT, stack), never the text.
        [Fact]
        public void NoTraceLine_WritesAnExceptionsText()
        {
            var root = Path.GetDirectoryName(RepoFiles.Find("VSTO2", "JameelCopilot", "JameelCopilot.csproj"));
            var obj = Path.DirectorySeparatorChar + "obj" + Path.DirectorySeparatorChar;
            // .Message, the whole exception ("+ ex", ex.ToString(), {ex}), whose text starts with its message.
            var whole = new Regex(@"\+\s*ex\b(?!\s*\.)|\bex\s*\.\s*ToString\s*\(|\{\s*ex\s*\}");
            var texts = Directory.GetFiles(root, "*.cs", SearchOption.AllDirectories).Where(f => !f.Contains(obj))
                .SelectMany(f => TraceStatements(File.ReadAllText(f)).Where(s => s.Contains(".Message") || whole.IsMatch(s)).Select(s => Path.GetFileName(f) + ": " + s))
                .ToList();

            Assert.Empty(texts);
        }

        // What the user reads of an error comes from ApiErrors (CLAUDE.md), never an exception's own text:
        // no file that shows the user anything (the panes, the add-in's message boxes) handles one.
        [Fact]
        public void NoUserFacingCode_ShowsAnExceptionsText()
        {
            var panes = Path.GetDirectoryName(RepoFiles.Find("VSTO2", "JameelCopilot", "TaskPane", "AITaskPane.cs"));
            var userFacing = Directory.GetFiles(panes, "*.cs", SearchOption.AllDirectories)
                .Concat(new[] { "ThisAddIn.cs", "Ribbon.cs", "SettingsForm.cs" }.Select(f => RepoFiles.Find("VSTO2", "JameelCopilot", f)));
            var text = new Regex(@"\bex\s*\.\s*(Message|ToString\s*\()|\{\s*ex\.Message\s*\}");

            Assert.Empty(userFacing.Where(f => text.IsMatch(File.ReadAllText(f))).Select(Path.GetFileName));
        }

        [Fact]
        public void AFailure_IsLoggedWithItsCause_NeverItsText()
        {
            var cause = new System.IO.IOException("C:\\Users\\x\\Q4 salaries.pdf is locked", unchecked((int)0x80070020));
            var line = JameelCopilot.Diagnostics.TraceLog.Failure(new System.InvalidOperationException("Export of Q4 salaries failed", cause));

            Assert.StartsWith("InvalidOperationException 0x80131509 <- IOException 0x80070020", line);
            Assert.DoesNotContain("salaries", line);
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
