using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using JameelCopilot.Diagnostics;
using Outlook = Microsoft.Office.Interop.Outlook;
using Word = Microsoft.Office.Interop.Word;

namespace JameelCopilot.Services.Tools
{
    /// <summary>
    /// The compose window through its Word editor. Outlook bookmarks the
    /// automatic signature and the start of the quoted message, so this is
    /// where the user's own text can be told from both, and changed without
    /// touching either: the signature keeps its picture and formatting, the
    /// thread its layout. Call on the UI thread.
    /// </summary>
    internal static class ComposeDocument
    {
        private const string SignatureMark = "_MailAutoSig";
        private const string QuotedMark = "_MailOriginal";

        public static ComposeBody Read(Outlook.Inspector inspector, Outlook.MailItem item)
        {
            try
            {
                var doc = Editor(inspector);
                if (doc != null)
                {
                    Split(doc, out int ownEnd, out int quotedStart);
                    int end = doc.Content.End;
                    TraceLog.Write("Read: own text ends at " + ownEnd + ", quoted message starts at " + quotedStart +
                                   " of " + end, "ComposeDocument");
                    // A new email quotes nothing (quotedStart is the end), and a range that starts at the end is out of range in Word.
                    var quoted = quotedStart < end ? doc.Range(quotedStart, end).Text : "";
                    return new ComposeBody(
                        ComposeBody.StripSignatureAndFooter(ComposeBody.FromWord(doc.Range(0, ownEnd).Text)),
                        ComposeBody.StripThreadSignatures(ComposeBody.FromWord(quoted)));
                }
            }
            catch (Exception ex) when (ex is COMException || ex is InvalidCastException)
            {
                TraceLog.Write("Read: editor unavailable (" + TraceLog.Code(ex) + "), using the plain body", "ComposeDocument");
            }

            // shortcut: plain text has no mark for the signature, so it stays in Own; the editor path has none of this.
            string body = "";
            try { body = item?.Body ?? ""; } catch (COMException) { }
            return ComposeBody.FromPlainText(body);
        }

        /// <summary>Puts the text above everything the window holds. False when the window has no editor.</summary>
        public static bool InsertAtTop(Outlook.Inspector inspector, string text)
        {
            var doc = Editor(inspector);
            if (doc == null) return false;
            var clean = ComposeBody.CleanDraftForEmail(text, out var extractedSubject);
            TryFillEmptySubject(inspector, extractedSubject);
            KeepMarks(doc, 0, () => doc.Range(0, 0).InsertBefore(ComposeBody.ToWord(clean) + "\r"));
            return true;
        }

        /// <summary>
        /// A saved reply no window shows (create_draft): the text goes at the top of its HTML, above
        /// the quoted message, which keeps its layout. Assigning Body would replace the thread with
        /// the text alone. Each line is an MsoNormal paragraph inside Word's WordSection1, so it takes
        /// the message's font; the text is escaped: it is the model's, not markup.
        /// </summary>
        public static string InsertAtTopOfHtml(string html, string text)
        {
            var lines = (text ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            var block = string.Concat(Array.ConvertAll(lines, line =>
                "<p class=MsoNormal>" + (string.IsNullOrWhiteSpace(line) ? "&nbsp;" : System.Net.WebUtility.HtmlEncode(line)) + "</p>"))
                + "<p class=MsoNormal>&nbsp;</p>";
            html = html ?? "";
            var body = html.IndexOf("<body", StringComparison.OrdinalIgnoreCase);
            var open = body < 0 ? -1 : html.IndexOf('>', body);
            if (open < 0) return block + html;
            // Into Word's section only when it is the body's first div: one further down belongs to the quoted message.
            var section = System.Text.RegularExpressions.Regex.Match(html.Substring(open + 1), @"^\s*<div[^>]*\bclass=[""']?WordSection1\b[^>]*>", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            if (section.Success) open += section.Length;
            return html.Substring(0, open + 1) + block + html.Substring(open + 1);
        }

        /// <summary>Replaces what the user wrote; the signature and the quoted message stay as they are.</summary>
        public static bool ReplaceOwnText(Outlook.Inspector inspector, string text)
        {
            var doc = Editor(inspector);
            if (doc == null) return false;
            var clean = ComposeBody.CleanDraftForEmail(text, out var extractedSubject);
            TryFillEmptySubject(inspector, extractedSubject);
            Split(doc, out int ownEnd, out _);
            int end = doc.Content.End;
            // A signature or quoted message follows: the new text ends its own
            // paragraph. Otherwise the document's last paragraph mark stays.
            bool followed = ownEnd < end;
            int replaced = followed ? ownEnd : end - 1;
            KeepMarks(doc, replaced, () => doc.Range(0, replaced).Text = ComposeBody.ToWord(clean) + (followed ? "\r" : ""));
            return true;
        }

        /// <summary>
        /// Runs a write that changes the text before <paramref name="changedUpTo"/> and puts Outlook's two marks back
        /// where they were. Word moves a mark when text is written at its start: the signature's mark then takes in the
        /// new text, and the next read finds nothing typed. Nothing after the change moves, so each mark keeps its
        /// distance from the document's end.
        /// </summary>
        private static void KeepMarks(Word.Document doc, int changedUpTo, Action change)
        {
            int oldEnd = doc.Content.End;
            var marks = new List<(string Name, int Start, int End)>();
            foreach (var name in new[] { SignatureMark, QuotedMark })
            {
                if (!doc.Bookmarks.Exists(name)) continue;
                var range = doc.Bookmarks[name].Range;
                marks.Add((name, range.Start, range.End));
            }
            change();
            int newEnd = doc.Content.End;
            foreach (var mark in marks)
            {
                try
                {
                    doc.Bookmarks.Add(mark.Name, doc.Range(MarkAfter(mark.Start, changedUpTo, oldEnd, newEnd), MarkAfter(mark.End, changedUpTo, oldEnd, newEnd)));
                }
                catch (COMException ex)
                {
                    // The text is written; only the next read's split is at risk.
                    TraceLog.Write("KeepMarks: could not put a mark back (" + TraceLog.Code(ex) + ")", "ComposeDocument");
                }
            }
        }

        /// <summary>
        /// Where a mark is after a write that changed the text before <paramref name="changedUpTo"/>: as far from the
        /// document's end as before; a mark that started inside the changed text starts where the change ends.
        /// </summary>
        internal static int MarkAfter(int markPos, int changedUpTo, int oldEnd, int newEnd)
        {
            return newEnd - (oldEnd - Math.Max(markPos, changedUpTo));
        }

        private static void TryFillEmptySubject(Outlook.Inspector inspector, string subject)
        {
            if (string.IsNullOrWhiteSpace(subject)) return;
            try
            {
                if (inspector?.CurrentItem is Outlook.MailItem mail && string.IsNullOrWhiteSpace(mail.Subject))
                {
                    mail.Subject = subject;
                }
            }
            catch (COMException) { }
        }

        /// <summary>
        /// The text the user selected in their own part of the email (not the
        /// signature, not the quoted message), or null.
        /// </summary>
        public static ComposeSelection ReadSelection(Outlook.Inspector inspector)
        {
            var doc = Editor(inspector);
            if (doc == null) return null;
            var selection = SelectionIn(doc);
            if (selection == null) return null;
            if (selection.End <= selection.Start)
            {
                TraceLog.Write("ReadSelection: none (collapsed)", "ComposeDocument");
                return null;
            }
            Split(doc, out int ownEnd, out _);
            if (selection.Start < 0 || selection.End > ownEnd)
            {
                TraceLog.Write("ReadSelection: none (outside own text: " + selection.Start + "-" + selection.End +
                               ", own text ends at " + ownEnd + ")", "ComposeDocument");
                return null;
            }
            var text = ComposeBody.FromWord(doc.Range(selection.Start, selection.End).Text);
            return text.Length == 0 ? null : new ComposeSelection(selection.Start, selection.End, text);
        }

        // The document's own window: ActiveWindow threw while the pane had the focus (a company PC, 2026-11-21).
        // Then the application's selection, only when it is in this document.
        private static Word.Selection SelectionIn(Word.Document doc)
        {
            try
            {
                if (doc.Windows.Count > 0) return doc.Windows[1].Selection;
            }
            catch (COMException ex)
            {
                TraceLog.Write("ReadSelection: the document's window failed (" + TraceLog.Code(ex) + ")", "ComposeDocument");
            }
            try
            {
                var selection = doc.Application.Selection;
                if (selection != null && ReferenceEquals(selection.Document, doc)) return selection;
                TraceLog.Write("ReadSelection: none (the selection is in another window)", "ComposeDocument");
            }
            catch (COMException ex)
            {
                TraceLog.Write("ReadSelection: the application's selection failed (" + TraceLog.Code(ex) + ")", "ComposeDocument");
            }
            return null;
        }

        /// <summary>
        /// Replaces the selected text, if it is still what it was when Jameel Copilot read
        /// it. False when the user changed it since, or there is no editor.
        /// </summary>
        public static bool ReplaceSelection(Outlook.Inspector inspector, ComposeSelection selection, string text)
        {
            var doc = Editor(inspector);
            if (doc == null || selection == null || selection.End > doc.Content.End) return false;
            var range = doc.Range(selection.Start, selection.End);
            if (ComposeBody.FromWord(range.Text) != selection.Text) return false;
            KeepMarks(doc, selection.End, () => range.Text = ComposeBody.ToWord(text));
            return true;
        }

        private static Word.Document Editor(Outlook.Inspector inspector)
        {
            return inspector?.WordEditor as Word.Document;
        }

        // Where the user's own text ends and where the quoted message starts.
        private static void Split(Word.Document doc, out int ownEnd, out int quotedStart)
        {
            int end = doc.Content.End;
            quotedStart = StartOf(doc, QuotedMark, end);
            if (quotedStart == end)
            {
                // No bookmark (a draft saved by another client): find the header in the
                // text, and trust the place only if the text before it is that long in Word too.
                string text = doc.Content.Text ?? "";
                int at = ComposeBody.QuotedIndex(text.Replace('\r', '\n'));
                if (at >= 0 && (doc.Range(0, at).Text ?? "") == text.Substring(0, at)) quotedStart = at;
            }
            int sigStart = StartOf(doc, SignatureMark, end);
            bool signatureMarked = sigStart < end;
            if (sigStart > 0 && sigStart < quotedStart)
            {
                // The signature starts a paragraph, but Word moves its mark as text is typed at it, so the mark can start
                // inside the user's sentence; the rest of that paragraph is theirs.
                var paragraph = doc.Range(sigStart, sigStart).Paragraphs[1].Range;
                if (paragraph.Start < sigStart) sigStart = Math.Min(paragraph.End, quotedStart);
            }
            ownEnd = Math.Min(sigStart, quotedStart);
            if (!signatureMarked && ownEnd > 0)
            {
                // Manual signature without _MailAutoSig bookmark: find where the clean text ends
                // so ReplaceOwnText preserves the manual signature block below it.
                try
                {
                    string rawOwn = doc.Range(0, ownEnd).Text ?? "";
                    string cleanOwn = ComposeBody.StripSignatureAndFooter(ComposeBody.FromWord(rawOwn));
                    if (cleanOwn.Length == 0 && rawOwn.Trim().Length > 0)
                    {
                        // Nothing typed yet, only a manual signature sits above the quoted message.
                        ownEnd = 0;
                    }
                    else if (cleanOwn.Length > 0)
                    {
                        string[] cleanLines = cleanOwn.Split('\n');
                        string lastLine = cleanLines[cleanLines.Length - 1].Trim();
                        if (lastLine.Length > 0)
                        {
                            int idx = rawOwn.LastIndexOf(lastLine, StringComparison.Ordinal);
                            if (idx >= 0)
                            {
                                int candidateEnd = idx + lastLine.Length;
                                if (candidateEnd < ownEnd && (doc.Range(0, candidateEnd).Text ?? "") == rawOwn.Substring(0, candidateEnd))
                                {
                                    ownEnd = candidateEnd;
                                }
                            }
                        }
                    }
                }
                catch { }
            }
        }

        private static int StartOf(Word.Document doc, string mark, int none)
        {
            return doc.Bookmarks.Exists(mark) ? doc.Bookmarks[mark].Start : none;
        }
    }

    /// <summary>A stretch of the user's own text, by its place in the editor and what it said.</summary>
    internal sealed class ComposeSelection
    {
        public ComposeSelection(int start, int end, string text)
        {
            Start = start;
            End = end;
            Text = text ?? "";
        }

        public int Start { get; }
        public int End { get; }
        public string Text { get; }
    }
}
