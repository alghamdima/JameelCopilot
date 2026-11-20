using System.Globalization;
using System.Linq;
using System.Text;
using JameelCopilot.Services.Tools;

namespace JameelCopilot.Services
{
    /// <summary>
    /// The Inbox's Summarize and Summarize attachment chips: what the model is
    /// told, and the selected email as the data it summarizes (no tools; the
    /// email travels under Context).
    /// </summary>
    internal static class EmailSummary
    {
        public static string Instructions(string language, bool attachments) => attachments
            ? "Summarize the attached file(s) of this email concisely in " + language + ". Highlight: (1) Document purpose & key figures/facts, (2) Main conclusions or terms, (3) Action items or asks for the reader. If an attachment's text could not be extracted, note its filename cleanly."
            : "Summarize the email (including its quoted conversation thread and any extracted attachment content) concisely in " + language + ". Highlight: (1) Key points, (2) Decisions or status, (3) Action items / asks. Use clean bullet points. Do not search other unrelated emails.";

        /// <summary>
        /// The email as data: its header lines, its body (cleaned, with its thread, cut at
        /// MailText.MaxChars), then each attachment and the text read
        /// from it. What the sender wrote in a header is kept on one line, so a subject cannot
        /// add a "From:" line of its own (as StructuredAnswers does for the cards).
        /// </summary>
        public static string Context(MessageDetail message)
        {
            var attachments = new StringBuilder();
            foreach (var a in (message.Attachments ?? new AttachmentSummary[0]).Where(a => a != null))
            {
                attachments.Append("\nAttachment: ").Append(StructuredAnswers.OneLine(a.Filename));
                if (!string.IsNullOrEmpty(a.ContentPlaintext))
                {
                    attachments.Append("\nAttachment content:\n").Append(a.ContentPlaintext);
                }
            }
            return "From: " + StructuredAnswers.OneLine(message.From)
                + "\nTo: " + string.Join("; ", (message.To ?? new string[0]).Select(StructuredAnswers.OneLine))
                + "\nCc: " + string.Join("; ", (message.Cc ?? new string[0]).Select(StructuredAnswers.OneLine))
                + "\nReceived: " + message.ReceivedAt.ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture)
                + "\nSubject: " + StructuredAnswers.OneLine(message.Subject)
                + "\n\n" + MailText.ForModel(message.BodyPlaintext, message.Subject, keepThread: true, out _) + attachments;
        }
    }
}
