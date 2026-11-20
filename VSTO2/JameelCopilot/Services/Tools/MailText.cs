using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace JameelCopilot.Services.Tools
{
    /// <summary>
    /// An email body as the model reads it: invisible characters, long links and
    /// opaque tokens, decoration lines and runs of white space go, and the text
    /// is cut at <see cref="MaxChars"/>. A bulk read also drops the earlier
    /// messages quoted under the sender's text; reading one email keeps them,
    /// since they are its thread. Conservative: it never guesses which of the
    /// sender's own sentences matter.
    /// </summary>
    internal static class MailText
    {
        public const int MaxChars = 8000;
        internal const string QuotedRemoved = "[earlier messages quoted in this email removed]";
        internal const string CutNotice = "[the rest of this email is cut]";

        // Less own text than this before a quote marker ("See below.") and the quote is the message.
        private const int MinOwnChars = 40;

        private static readonly char[] Invisible = { (char)0x200B, (char)0xFEFF, (char)0x2060, (char)0x00AD };

        // Where clients start the quoted earlier message: a marker line, or a From/Sent header block.
        private static readonly Regex QuoteStart = new Regex(
            @"^[ \t]*-{2,}[ \t]*(Original Message|الرسالة الأصلية)[ \t]*-{2,}[ \t]*$"
            + @"|^[ \t]*(From|من)[ \t]*:[^\n]*\n[ \t]*(Sent|Date|أرسل|أرسلت|تم الإرسال|تاريخ الإرسال|التاريخ|بتاريخ)[^\n:]*:"
            + @"|^[ \t]*On [^\n]{5,300} wrote:[ \t]*$"
            + @"|^[ \t]*في [^\n]{5,300} كتب[^\n]{0,40}:[ \t]*$",
            RegexOptions.Multiline | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        private static readonly Regex Forward = new Regex(@"^\s*(fw|fwd|tr|wg|إعادة توجيه|توجيه)\s*:", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex LongLink = new Regex(@"https?://([^/\s<>""]+)[^\s<>""]{40,}", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private static readonly Regex OpaqueToken = new Regex(@"[A-Za-z0-9+/=_\-]{60,}", RegexOptions.CultureInvariant);
        private static readonly Regex Decoration = new Regex(@"^[ \t]*[-_=*~#.•]{5,}[ \t]*$\n?", RegexOptions.Multiline | RegexOptions.CultureInvariant);
        private static readonly Regex QuotedLine = new Regex(@"^[ \t]*>[^\n]*$\n?", RegexOptions.Multiline | RegexOptions.CultureInvariant);
        private static readonly Regex Spaces = new Regex(@"[ \t]+", RegexOptions.CultureInvariant);
        private static readonly Regex TrailingSpaces = new Regex(@"[ \t]+$", RegexOptions.Multiline | RegexOptions.CultureInvariant);
        private static readonly Regex BlankLines = new Regex(@"\n{3,}", RegexOptions.CultureInvariant);

        /// <summary>
        /// The body for the model. <paramref name="keepThread"/> false drops the earlier messages
        /// quoted under the sender's text (not in a forward, where they are the message).
        /// <paramref name="cut"/> says the text was cut at <see cref="MaxChars"/>.
        /// </summary>
        public static string ForModel(string body, string subject, bool keepThread, out bool cut)
        {
            var text = Clean(body);
            if (!keepThread && !Forward.IsMatch(subject ?? "")) text = WithoutQuoted(text);
            cut = text.Length > MaxChars;
            return cut ? CutAt(text) : text;
        }

        internal static string Clean(string body)
        {
            if (string.IsNullOrEmpty(body)) return "";
            var text = new string(body.Replace("\r\n", "\n").Replace('\r', '\n')
                .Where(c => !Invisible.Contains(c) && (c >= ' ' || c == '\n' || c == '\t')).ToArray());
            text = LongLink.Replace(text, m => "[link " + m.Groups[1].Value + "]");
            text = OpaqueToken.Replace(text, "[...]");
            text = Decoration.Replace(text, "");
            text = Spaces.Replace(text, " ");
            text = TrailingSpaces.Replace(text, "");
            return BlankLines.Replace(text, "\n\n").Trim();
        }

        private static string WithoutQuoted(string text)
        {
            var start = QuoteStart.Match(text);
            var own = start.Success ? text.Substring(0, start.Index) : text;
            if (own.Count(c => !char.IsWhiteSpace(c)) < MinOwnChars) return text;
            own = QuotedLine.Replace(own, "").TrimEnd();
            return start.Success ? own + "\n\n" + QuotedRemoved : own;
        }

        // At the last line or word break in the last fifth before the limit, so no word is split.
        private static string CutAt(string text)
        {
            var end = text.LastIndexOf('\n', MaxChars - 1, MaxChars / 5);
            if (end < 0) end = text.LastIndexOf(' ', MaxChars - 1, MaxChars / 5);
            if (end < 0) end = MaxChars;
            return new StringBuilder(text, 0, end, end + CutNotice.Length + 2).Append("\n\n").Append(CutNotice).ToString();
        }
    }
}
