using System.Linq;
using System.Security.Cryptography;
using System.Text;
using JameelCopilot.Tests.Helpers;

namespace JameelCopilot.Tests.Evals
{
    /// <summary>
    /// The evaluator is locked: the grader, the scenarios and the mailbox they grade over. Their
    /// fingerprint is kept in docs/evals/evaluator.sha256 and goes on every results line, so a run
    /// is only compared with runs of the same evaluator. Changing the evaluator is deliberate: a
    /// commit of its own that also updates the fingerprint, with the evals run on the old and the
    /// new one (docs/evals/README.md).
    /// </summary>
    internal static class EvalLock
    {
        public static readonly string[] Files = { "EvalGrader.cs", "EvalScenarios.cs", "EvalMailbox.cs" };

        /// <summary>SHA-256 over the locked files, line endings and byte-order marks normalised (git may check out CRLF).</summary>
        public static string Fingerprint()
        {
            var text = new StringBuilder();
            foreach (var file in Files)
            {
                var source = System.IO.File.ReadAllText(RepoFiles.Find("VSTO2", "JameelCopilot.Tests", "Evals", file));
                text.Append(file).Append('\n').Append(source.TrimStart('\uFEFF').Replace("\r\n", "\n")).Append('\n');
            }
            using (var sha = SHA256.Create())
            {
                return string.Concat(sha.ComputeHash(Encoding.UTF8.GetBytes(text.ToString())).Select(b => b.ToString("x2")));
            }
        }

        public static string Recorded() =>
            System.IO.File.ReadAllText(RepoFiles.Find("docs", "evals", "evaluator.sha256")).Trim();
    }
}
