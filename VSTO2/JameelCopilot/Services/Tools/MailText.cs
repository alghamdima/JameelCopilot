using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace JameelCopilot.Services.Tools
{
    /// <summary>
    /// An email body as the model reads it: invisible characters, tracking query
    /// strings and opaque tokens, decoration lines and runs of spaces go, and the text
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
        private const char NoBreakSpace = (char)0x00A0;   // Outlook's empty paragraphs are made of it

        // Where clients start the quoted earlier message: a marker line, or a header block of three lines
        // (From, Sent or Date, To or Subject), so "From: Riyadh / Date of travel: 3 March" in a request is
        // the sender's own text. Stricter than ComposeBody.QuotedStart, which reads Outlook's own reply
        // header in the user's compose window; this reads mail anyone wrote.
        private static readonly Regex QuoteStart = new Regex(
            @"^[ \t]*-{2,}[ \t]*(Original Message|الرسالة الأصلية)[ \t]*-{2,}[ \t]*$"
            + @"|^[ \t]*(From|من)[ \t]*:[^\n]*\n[ \t]*(Sent|Date|أرسل|أرسلت|تم الإرسال|تاريخ الإرسال|التاريخ|بتاريخ)[^\n:]*:[^\n]*\n[ \t]*(To|Subject|Cc|إلى|الموضوع|نسخة)[^\n:]*:"
            + @"|^[ \t]*On [^\n]{5,300} wrote:[ \t]*$"
            + @"|^[ \t]*في [^\n]{5,300} كتب[^\n]{0,40}:[ \t]*$",
            RegexOptions.Multiline | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        // FW: anywhere in the subject, after a tag such as "[EXTERNAL]" too.
        private static readonly Regex Forward = new Regex(@"(^|[\s\]\)])(fw|fwd|tr|wg|إعادة توجيه|توجيه)\s*:", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        // A link keeps its address and path (a document's name); a long query string, mostly tracking, goes.
        private static readonly Regex LongQuery = new Regex(@"(https?://[^\s?#<>""]+)[?#][^\s<>""]{30,}", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        // Base64 and the like: letters and digits mixed, no slash (so a folder path stays).
        private static readonly Regex OpaqueToken = new Regex(@"(?=[A-Za-z0-9+=_\-]*\d)(?=[A-Za-z0-9+=_\-]*[A-Za-z])[A-Za-z0-9+=_\-]{60,}", RegexOptions.CultureInvariant);
        private static readonly Regex Decoration = new Regex(@"^[ \t]*[-_=*~#.•]{5,}[ \t]*$\n?", RegexOptions.Multiline | RegexOptions.CultureInvariant);
        // Spaces only: tabs separate a table's cells in Outlook's plain text.
        private static readonly Regex Spaces = new Regex(@" {2,}", RegexOptions.CultureInvariant);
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
            var text = new string(body.Replace("\r\n", "\n").Replace('\r', '\n').Replace(NoBreakSpace, ' ')
                .Where(c => !Invisible.Contains(c) && (c >= ' ' || c == '\n' || c == '\t')).ToArray());
            text = Decoration.Replace(text, "");
            text = LongQuery.Replace(text, "$1");
            text = OpaqueToken.Replace(text, "[...]");
            text = Spaces.Replace(text, " ");
            text = TrailingSpaces.Replace(text, "");
            return BlankLines.Replace(text, "\n\n").Trim();
        }

        private static string WithoutQuoted(string text)
        {
            var start = QuoteStart.Match(text);
            var own = start.Success ? text.Substring(0, start.Index) : text;
            // Lines starting with '>' stay: in an inline reply they are the questions being answered.
            if (!start.Success || own.Count(c => !char.IsWhiteSpace(c)) < MinOwnChars) return text;
            return own.TrimEnd() + "\n\n" + QuotedRemoved;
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
