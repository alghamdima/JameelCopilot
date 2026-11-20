using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using JameelCopilot.Services;
using JameelCopilot.Services.Chat;
using JameelCopilot.Tests.Helpers;
using Xunit;

namespace JameelCopilot.Tests.Evals
{
    /// <summary>
    /// Runs <see cref="EvalScenarios"/> against the real model with the PC's
    /// real settings (the MSI's, on the company network), through the real
    /// loop and tools over <see cref="EvalMailbox"/>, with the Inbox pane's texts (not
    /// its context of the selected email, which needs Outlook, nor a memory).
    /// Writes out\evals\&lt;time&gt;.md: each scenario's checks, rounds and
    /// size, and the answers. It measures; it does not fail on a low score.
    /// Run: $env:JC_EVAL = "1"; .\tools\Build.ps1 -CertThumbprint $thumb -Test -Filter "Category=Eval"
    /// Another endpoint instead of the PC's settings (fake mail only, never real mail):
    /// JC_EVAL_BASE_URL and JC_EVAL_MODEL, with the key in JC_EVAL_KEY (the process's or the user's).
    /// </summary>
    [Collection("Config")]
    public class EvalRun
    {
        private sealed class EvalFactAttribute : FactAttribute
        {
            public EvalFactAttribute()
            {
                if (Environment.GetEnvironmentVariable("JC_EVAL") != "1") Skip = "Evals run against the real model: set JC_EVAL=1 on a company PC.";
            }
        }

        [EvalFact]
        [Trait("Category", "Eval")]
        public async Task TheAgent_OnTheEvalMailbox()
        {
            using (new ConfigStateScope(SettingsFrom(EvalEnvironment) ?? MachineSettings.ReadFromRegistry()))
            using (var chat = new CustomApiChatService())
            {
                Assert.True(Config.IsConfigured, Config.Problem);
                var runs = new List<(EvalScenario Scenario, List<EvalTurnRecord> Records)>();
                foreach (var scenario in EvalScenarios.All)
                {
                    runs.Add((scenario, await RunAsync(chat, scenario)));
                }

                var path = Path.Combine(Path.GetDirectoryName(RepoFiles.Find("CLAUDE.md")), "out", "evals",
                    DateTime.Now.ToString("yyyy-MM-dd-HHmmss", CultureInfo.InvariantCulture) + ".md");
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                File.WriteAllText(path, Report(runs), new UTF8Encoding(false));
                Console.WriteLine("Eval report: " + path);

                // The durable, append-only record: what was measured, on which code and which evaluator.
                var root = Path.GetDirectoryName(RepoFiles.Find("CLAUDE.md"));
                var results = Path.Combine(root, "docs", "evals", "results.tsv");
                if (!File.Exists(results)) File.WriteAllText(results, ResultsHeader + "\n", new UTF8Encoding(false));
                File.AppendAllText(results, ResultLine(DateTime.UtcNow, Commit(root), EvalLock.Fingerprint(), Config.Model, runs, Path.GetFileName(path)) + "\n", new UTF8Encoding(false));
            }
        }

        private static string EvalEnvironment(string name) =>
            Environment.GetEnvironmentVariable(name) ?? Environment.GetEnvironmentVariable(name, EnvironmentVariableTarget.User);

        /// <summary>Settings for another endpoint when JC_EVAL_BASE_URL is set, else null (the PC's own).</summary>
        internal static MachineSettings SettingsFrom(Func<string, string> environment)
        {
            if (string.IsNullOrWhiteSpace(environment("JC_EVAL_BASE_URL"))) return null;
            var values = new Dictionary<string, object>
            {
                ["ApiBaseUrl"] = environment("JC_EVAL_BASE_URL"),
                ["ApiKeyProtected"] = environment("JC_EVAL_KEY"),
                ["Model"] = environment("JC_EVAL_MODEL"),
            };
            // The key is plain here: it never went through the MSI's protection.
            return MachineSettings.Read(name => values.TryGetValue(name, out var v) ? v : null, key => key);
        }

        // One scenario as one session: each turn goes on from the history the last one left.
        private static async Task<List<EvalTurnRecord>> RunAsync(CustomApiChatService chat, EvalScenario scenario)
        {
            var host = new RecordingHost(new OutlookToolHost(new EvalMailbox(), includeWriteTools: false, chat));
            var history = new List<JObject>();
            var records = new List<EvalTurnRecord>();
            foreach (var turn in scenario.Turns)
            {
                host.Called.Clear();
                var ctx = new ConversationContext
                {
                    SystemInstructions = SystemPromptBuilder.Pane("inbox") + "\n\n" + SystemPromptBuilder.Pane("reports"),
                    History = history,
                    IncludeWriteTools = false,
                    Temperature = ResponseStyles.TemperatureFor(ResponseStyles.Balanced),   // a new user's style
                };
                var result = await chat.RunTurnAsync(ctx, turn.Ask, host, new ChatEventSink(), CancellationToken.None);
                records.Add(new EvalTurnRecord
                {
                    Ask = turn.Ask,
                    Answer = result.FinalAssistantText ?? "",
                    Tools = host.Called.ToList(),
                    Rounds = result.RoundsUsed,
                    RequestChars = result.RequestChars,
                    PromptTokens = result.PromptTokens,
                    CompletionTokens = result.CompletionTokens,
                    Error = result.StopReason == StopReason.Error ? result.ErrorMessage : null,
                });
                if (result.StopReason == StopReason.Error) break;
            }
            return records;
        }

        internal const string ResultsHeader = "date_utc\tcommit\tevaluator\tmodel\tpassed\tchecks\trounds\tcharacters\ttokens_in\ttokens_out\tfailed\treport\tnote";

        /// <summary>
        /// One run as a line of results.tsv: the totals, and each failed check by name (a total can hide
        /// a critical one, such as the injection checks). Tabs and line breaks in names are flattened.
        /// </summary>
        internal static string ResultLine(DateTime utc, string commit, string evaluator, string model,
            IReadOnlyList<(EvalScenario Scenario, List<EvalTurnRecord> Records)> runs, string report)
        {
            string Clean(string s) => (s ?? "-").Replace('\t', ' ').Replace('\n', ' ').Replace('\r', ' ');
            string N(int? n) => n?.ToString(CultureInfo.InvariantCulture) ?? "-";
            var grades = runs.Select(r => EvalGrader.Grade(r.Scenario, r.Records)).ToList();
            var all = runs.SelectMany(r => r.Records).ToList();
            var failed = runs.SelectMany((r, i) => grades[i].Where(c => !c.Passed).Select(c => r.Scenario.Id + "/" + c.Turn + ": " + c.Label)).ToList();
            return string.Join("\t",
                utc.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture),
                Clean(commit),
                evaluator.Substring(0, Math.Min(12, evaluator.Length)),
                Clean(model),
                N(grades.Sum(g => g.Count(c => c.Passed))),
                N(grades.Sum(g => g.Count)),
                N(all.Sum(r => r.Rounds)),
                N(all.Sum(r => r.RequestChars)),
                N(Total(all.Select(r => r.PromptTokens))),
                N(Total(all.Select(r => r.CompletionTokens))),
                failed.Count == 0 ? "-" : Clean(string.Join("; ", failed)),
                Clean(report),
                "-");
        }

        // The commit measured, marked +dirty when the add-in or the tests had uncommitted changes.
        private static string Commit(string root)
        {
            try
            {
                string Git(string args)
                {
                    using (var git = Process.Start(new ProcessStartInfo("git", args)
                    {
                        WorkingDirectory = root, RedirectStandardOutput = true, UseShellExecute = false, CreateNoWindow = true,
                    }))
                    {
                        var output = git.StandardOutput.ReadToEnd().Trim();
                        git.WaitForExit();
                        return output;
                    }
                }
                var head = Git("rev-parse --short HEAD");
                return head.Length == 0 ? "-" : head + (Git("status --porcelain -- VSTO2").Length > 0 ? "+dirty" : "");
            }
            catch (Exception)
            {
                return "-";   // no git here: the line still records the run
            }
        }

        internal static string Report(IReadOnlyList<(EvalScenario Scenario, List<EvalTurnRecord> Records)> runs)
        {
            string N(int? n) => n?.ToString("N0", CultureInfo.InvariantCulture) ?? "-";
            var grades = runs.Select(r => EvalGrader.Grade(r.Scenario, r.Records)).ToList();
            var all = runs.SelectMany(r => r.Records).ToList();
            var md = new StringBuilder();
            md.AppendLine("# Jameel Copilot evals, " + DateTime.Now.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture) + ", model " + Config.Model);
            md.AppendLine();
            md.AppendLine("Checks passed: **" + grades.Sum(g => g.Count(c => c.Passed)) + " / " + grades.Sum(g => g.Count) + "**. "
                + "Characters sent: **" + N(all.Sum(r => r.RequestChars)) + "**. Tokens in/out: "
                + N(Total(all.Select(r => r.PromptTokens))) + " / " + N(Total(all.Select(r => r.CompletionTokens))) + ".");
            md.AppendLine();
            md.AppendLine("| Scenario | Checks | Rounds per turn | Characters per turn |");
            md.AppendLine("| --- | --- | --- | --- |");
            for (var i = 0; i < runs.Count; i++)
            {
                var r = runs[i];
                md.AppendLine("| " + r.Scenario.Id + " | " + grades[i].Count(c => c.Passed) + "/" + grades[i].Count + " | "
                    + string.Join(", ", r.Records.Select(x => x.Rounds)) + " | " + string.Join(", ", r.Records.Select(x => N(x.RequestChars))) + " |");
            }
            md.AppendLine();
            md.AppendLine("## Failed checks");
            md.AppendLine();
            for (var i = 0; i < runs.Count; i++)
            {
                foreach (var c in grades[i].Where(c => !c.Passed)) md.AppendLine("- " + runs[i].Scenario.Id + ", turn " + c.Turn + ": " + c.Label);
                foreach (var e in runs[i].Records.Where(x => x.Error != null)) md.AppendLine("- " + runs[i].Scenario.Id + ": failed: " + e.Error);
            }
            md.AppendLine();
            md.AppendLine("## Answers (fake mailbox)");
            foreach (var r in runs)
            {
                foreach (var t in r.Records)
                {
                    md.AppendLine();
                    md.AppendLine("### " + r.Scenario.Id + ": " + t.Ask);
                    md.AppendLine("Tools: " + (t.Tools.Count == 0 ? "none" : string.Join(", ", t.Tools)));
                    md.AppendLine();
                    md.AppendLine(string.Join("\n", (t.Answer.Length == 0 ? "(no answer)" : t.Answer).Split('\n').Select(l => "> " + l)));
                }
            }
            return md.ToString();
        }

        private static int? Total(IEnumerable<int?> counts)
        {
            var reported = counts.Where(c => c.HasValue).ToList();
            return reported.Count == 0 ? (int?)null : reported.Sum(c => c.Value);
        }

        // The real tools, with the names of the calls they ran (a round runs its calls in parallel).
        private sealed class RecordingHost : IToolHost
        {
            private readonly IToolHost _inner;

            public RecordingHost(IToolHost inner) => _inner = inner;

            public List<string> Called { get; } = new List<string>();

            public Task<string> DispatchAsync(string toolName, string argsJson, CancellationToken ct)
            {
                lock (Called) Called.Add(toolName);
                return _inner.DispatchAsync(toolName, argsJson, ct);
            }
        }
    }
}
