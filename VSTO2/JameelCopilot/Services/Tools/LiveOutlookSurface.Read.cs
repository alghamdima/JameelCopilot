using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace JameelCopilot.Services.Tools
{
    // Reading mail: one message, several, recent threads, the current selection, and attachment text.
    public sealed partial class LiveOutlookSurface
    {
        public MessageDetail ReadMessage(string messageId, bool includeFullBody)
        {
            var tempFiles = new List<Tuple<AttachmentSummary, string>>();
            var detail = Run(() =>
            {
                try
                {
                    var entryId = _ids.Resolve(messageId);
                    var item = _application.Session.GetItemFromID(entryId) as Outlook.MailItem;
                    if (item == null) return null;

                    var rawBody = item.Body ?? "";
                    var attachments = SaveSupportedAttachmentsToTemp(item, includeFullBody, tempFiles);

                    return new MessageDetail
                    {
                        Id = messageId,
                        Subject = item.Subject ?? "",
                        From = FormatSender(item.SenderName, item.SenderEmailAddress),
                        To = SplitAddresses(item.To),
                        Cc = SplitAddresses(item.CC),
                        ReceivedAt = ToOffset(item.ReceivedTime),
                        BodyPlaintext = rawBody,
                        BodyTruncated = false,
                        Attachments = attachments,
                        InReplyToMessageId = null,
                        ConversationTopic = item.ConversationTopic ?? "",
                    };
                }
                catch (COMException) { return null; }
                catch (KeyNotFoundException) { return null; }
            });

            if (detail == null)
            {
                CleanupTempAttachments(tempFiles);
                return null;
            }

            // Parse body signatures and extract DOCX/XLSX/PPTX/PDF text OFF the UI thread!
            var cleanBody = ComposeBody.StripThreadSignatures(detail.BodyPlaintext);
            bool truncated = false;
            if (cleanBody.Length > MaxBodyChars)
            {
                cleanBody = cleanBody.Substring(0, MaxBodyChars);
                truncated = true;
            }
            if (!includeFullBody && cleanBody.Length > 1000)
            {
                cleanBody = cleanBody.Substring(0, 1000);
                truncated = true;
            }
            detail.BodyPlaintext = cleanBody;
            detail.BodyTruncated = truncated;
            ExtractAndCleanupTempAttachments(tempFiles);
            return detail;
        }

        public IReadOnlyList<MessageDetail> ReadMessages(string[] ids, bool includeBody, int maxItems, CancellationToken ct = default(CancellationToken))
        {
            if (ids == null || ids.Length == 0) return new MessageDetail[0];
            if (maxItems < 1) maxItems = 1;
            if (maxItems > 100) maxItems = 100;

            var capped = ids.Take(maxItems).ToArray();
            var results = new List<MessageDetail>(capped.Length);

            foreach (var shortId in capped)
            {
                ct.ThrowIfCancellationRequested();
                var currentId = shortId;
                var tempFiles = new List<Tuple<AttachmentSummary, string>>();
                MessageDetail rawDetail = _marshaller.RunAsync(() =>
                {
                    Outlook.MailItem item = null;
                    try
                    {
                        var entryId = _ids.Resolve(currentId);
                        item = _application.Session.GetItemFromID(entryId) as Outlook.MailItem;
                        if (item == null) return null;
                        return BuildMessageDetail(currentId, item, includeBody, stripOffThread: true, tempFiles: capped.Length <= 10 ? tempFiles : null);
                    }
                    catch (COMException ex)
                    {
                        try { JameelCopilot.Diagnostics.TraceLog.Write("ReadMessages COMException id=" + currentId + ": " + JameelCopilot.Diagnostics.TraceLog.Code(ex), "LiveOutlookSurface"); } catch { }
                        return null;
                    }
                    catch (System.Collections.Generic.KeyNotFoundException)
                    {
                        try { JameelCopilot.Diagnostics.TraceLog.Write("ReadMessages unknown short id=" + currentId, "LiveOutlookSurface"); } catch { }
                        return null;
                    }
                    finally
                    {
                        if (item != null && Marshal.IsComObject(item))
                        {
                            try { Marshal.ReleaseComObject(item); } catch { }
                        }
                    }
                }, ct).GetAwaiter().GetResult();

                if (rawDetail != null)
                {
                    if (includeBody && !string.IsNullOrEmpty(rawDetail.BodyPlaintext))
                    {
                        var stripped = ComposeBody.StripThreadSignatures(rawDetail.BodyPlaintext);
                        if (stripped.Length > MaxBodyChars)
                        {
                            stripped = stripped.Substring(0, MaxBodyChars);
                            rawDetail.BodyTruncated = true;
                        }
                        rawDetail.BodyPlaintext = stripped;
                    }
                    ExtractAndCleanupTempAttachments(tempFiles);
                    results.Add(rawDetail);
                }
                else
                {
                    CleanupTempAttachments(tempFiles);
                }
            }

            return results;
        }

        // Builds a MessageDetail for a single MailItem. Mirrors ReadMessage's
        // projection so the bulk and single tools return identical shapes.
        private MessageDetail BuildMessageDetail(
            string shortId,
            Outlook.MailItem item,
            bool includeBody,
            bool stripOffThread = false,
            List<Tuple<AttachmentSummary, string>> tempFiles = null)
        {
            var body = "";
            bool truncated = false;
            if (includeBody)
            {
                try
                {
                    var raw = item.Body ?? "";
                    body = stripOffThread ? raw : ComposeBody.StripThreadSignatures(raw);
                }
                catch (COMException) { }
                if (!stripOffThread && body.Length > MaxBodyChars)
                {
                    body = body.Substring(0, MaxBodyChars);
                    truncated = true;
                }
            }

            var attachments = SaveSupportedAttachmentsToTemp(item, includeBody && tempFiles != null, tempFiles);

            string subject = ""; try { subject = item.Subject ?? ""; } catch (COMException) { }
            string senderName = ""; try { senderName = item.SenderName ?? ""; } catch (COMException) { }
            string senderAddr = ""; try { senderAddr = item.SenderEmailAddress ?? ""; } catch (COMException) { }
            string sender = FormatSender(senderName, senderAddr);
            string to = ""; try { to = item.To ?? ""; } catch (COMException) { }
            string cc = ""; try { cc = item.CC ?? ""; } catch (COMException) { }
            DateTimeOffset receivedAt = DateTimeOffset.MinValue;
            try { receivedAt = ToOffset(item.ReceivedTime); } catch (COMException) { }
            string conversationTopic = ""; try { conversationTopic = item.ConversationTopic ?? ""; } catch (COMException) { }

            return new MessageDetail
            {
                Id = shortId,
                Subject = subject,
                From = sender,
                To = SplitAddresses(to),
                Cc = SplitAddresses(cc),
                ReceivedAt = receivedAt,
                BodyPlaintext = body,
                BodyTruncated = truncated,
                Attachments = attachments,
                InReplyToMessageId = null,
                ConversationTopic = conversationTopic,
            };
        }

        public IReadOnlyList<ThreadSummary> ListRecentThreadsWith(string recipientEmail, int maxThreads) =>
            Run(() =>
            {
                var results = new List<ThreadSummary>();
                if (string.IsNullOrEmpty(recipientEmail)) return (IReadOnlyList<ThreadSummary>)results;
                try
                {
                    var byConvId = new Dictionary<string, ThreadSummary>(StringComparer.Ordinal);
                    foreach (var defaultFolder in new[] { Outlook.OlDefaultFolders.olFolderInbox, Outlook.OlDefaultFolders.olFolderSentMail })
                    {
                        Outlook.MAPIFolder folder = null;
                        try { folder = _application.Session.GetDefaultFolder(defaultFolder); }
                        catch (COMException) { continue; }
                        if (folder == null) continue;

                        var filter = "@SQL=" +
                            "(\"urn:schemas:httpmail:from\" LIKE '%" + Escape(recipientEmail) + "%' " +
                            "OR \"urn:schemas:httpmail:fromemail\" LIKE '%" + Escape(recipientEmail) + "%' " +
                            "OR \"urn:schemas:httpmail:displayto\" LIKE '%" + Escape(recipientEmail) + "%' " +
                            "OR \"urn:schemas:httpmail:displaycc\" LIKE '%" + Escape(recipientEmail) + "%')";
                        Outlook.Items items;
                        try { items = folder.Items.Restrict(filter); }
                        catch (COMException) { continue; }
                        try { items.Sort("[ReceivedTime]", true); } catch (COMException) { }

                        int scanned = 0;
                        foreach (var obj in items)
                        {
                            if (scanned++ >= 200) break;
                            var mi = obj as Outlook.MailItem;
                            if (mi == null) continue;
                            var convId = mi.ConversationID ?? mi.ConversationTopic ?? mi.EntryID;
                            if (string.IsNullOrEmpty(convId)) continue;
                            if (!byConvId.TryGetValue(convId, out var s))
                            {
                                s = new ThreadSummary
                                {
                                    ThreadTopic = mi.ConversationTopic ?? "",
                                    LastMessageAt = ToOffset(mi.ReceivedTime),
                                    MessageCount = 0,
                                    Snippet = SnippetOf(mi.Body),
                                    ThreadId = _ids.Shorten(convId),
                                };
                                byConvId[convId] = s;
                            }
                            s.MessageCount++;
                            var ra = ToOffset(mi.ReceivedTime);
                            if (ra > s.LastMessageAt) s.LastMessageAt = ra;
                        }
                    }
                    results = byConvId.Values
                        .OrderByDescending(t => t.LastMessageAt)
                        .Take(maxThreads)
                        .ToList();
                }
                catch (COMException) { }
                return (IReadOnlyList<ThreadSummary>)results;
            }) ?? (IReadOnlyList<ThreadSummary>)new List<ThreadSummary>();

        private Outlook.Explorer GetLiveExplorer()
        {
            if (_composeInspector != null) return null;
            if (_explorer != null)
            {
                try
                {
                    var _ = _explorer.CurrentFolder;
                    return _explorer;
                }
                catch (COMException) { }
            }
            try { return _application.ActiveExplorer(); }
            catch (COMException) { return null; }
        }

        public CurrentSelectionResult GetCurrentSelection(bool includeFullBodies, int maxItems)
        {
            var tempFiles = new List<Tuple<AttachmentSummary, string>>();
            var result = Run(() =>
            {
                var explorer = GetLiveExplorer();
                if (explorer == null)
                {
                    return new CurrentSelectionResult
                    {
                        Folder = "",
                        FolderId = "",
                        Count = 0,
                        Messages = new MessageDetail[0],
                    };
                }

                string folderName = "";
                string folderId = "";
                try
                {
                    var folder = explorer.CurrentFolder;
                    if (folder != null)
                    {
                        folderName = folder.Name ?? "";
                        folderId = _ids.Shorten(folder.EntryID ?? "");
                    }
                }
                catch (COMException) { }

                Outlook.Selection selection = null;
                int totalCount = 0;
                try
                {
                    selection = explorer.Selection;
                    if (selection != null) totalCount = selection.Count;
                }
                catch (COMException) { selection = null; totalCount = 0; }

                var picked = new List<MessageDetail>();
                if (selection != null && totalCount > 0)
                try
                {
                    int taken = 0;
                    // Outlook Selection is 1-based.
                    for (int i = 1; i <= totalCount && taken < maxItems; i++)
                    {
                        object item = null;
                        try { item = selection[i]; } catch (COMException) { continue; }
                        var mi = item as Outlook.MailItem;
                        if (mi == null) continue;

                        var rawBody = mi.Body ?? "";
                        if (!includeFullBodies && rawBody.Length > 2500) rawBody = rawBody.Substring(0, 2500);
                        var atts = SaveSupportedAttachmentsToTemp(mi, includeFullBodies, tempFiles);

                        picked.Add(new MessageDetail
                        {
                            Id = _ids.Shorten(mi.EntryID ?? ""),
                            Subject = mi.Subject ?? "",
                            From = FormatSender(mi.SenderName, mi.SenderEmailAddress),
                            To = SplitAddresses(mi.To),
                            Cc = SplitAddresses(mi.CC),
                            ReceivedAt = ToOffset(mi.ReceivedTime),
                            BodyPlaintext = rawBody,
                            BodyTruncated = false,
                            Attachments = atts,
                            InReplyToMessageId = null,
                            ConversationTopic = mi.ConversationTopic ?? "",
                        });
                        taken++;
                    }
                }
                catch (COMException) { }

                return new CurrentSelectionResult
                {
                    Folder = folderName,
                    FolderId = folderId,
                    Count = totalCount,
                    Messages = picked,
                };
            });

            // Heavy regex signature stripping & attachment file extraction run OFF the UI thread.
            foreach (var msg in result?.Messages ?? new MessageDetail[0])
            {
                var body = includeFullBodies
                    ? ComposeBody.StripThreadSignatures(msg.BodyPlaintext ?? "")
                    : ComposeBody.StripSignatureAndFooter(ComposeBody.FromPlainText(msg.BodyPlaintext ?? "").Own);
                bool truncated = false;
                if (!includeFullBodies && body.Length > 1000)
                {
                    body = body.Substring(0, 1000);
                    truncated = true;
                }
                else if (body.Length > MaxBodyChars)
                {
                    body = body.Substring(0, MaxBodyChars);
                    truncated = true;
                }
                msg.BodyPlaintext = body;
                msg.BodyTruncated = truncated;
            }
            ExtractAndCleanupTempAttachments(tempFiles);
            return result;
        }

        private static List<AttachmentSummary> SaveSupportedAttachmentsToTemp(
            Outlook.MailItem item, bool saveForExtraction, List<Tuple<AttachmentSummary, string>> savedTempFiles)
        {
            var list = new List<AttachmentSummary>();
            if (item == null) return list;
            int savedCount = 0;
            try
            {
                foreach (Outlook.Attachment att in item.Attachments)
                {
                    string fileName = "";
                    long size = 0;
                    try { fileName = att.FileName ?? ""; } catch (COMException) { }
                    try { size = att.Size; } catch (COMException) { }
                    var summary = new AttachmentSummary { Filename = fileName, SizeBytes = size };
                    if (saveForExtraction && savedTempFiles != null && savedCount < 4
                        && size > 0 && size <= AttachmentTextExtractor.MaxAttachmentBytes
                        && AttachmentTextExtractor.IsSupportedExtension(fileName))
                    {
                        var ext = Path.GetExtension(fileName) ?? ".tmp";
                        var tempFile = Path.Combine(Path.GetTempPath(), "jc-att-" + Guid.NewGuid().ToString("N") + ext);
                        try
                        {
                            att.SaveAsFile(tempFile);
                            savedTempFiles.Add(Tuple.Create(summary, tempFile));
                            savedCount++;
                        }
                        catch
                        {
                            TryDeleteTempFile(tempFile);
                        }
                    }
                    list.Add(summary);
                }
            }
            catch (COMException) { }
            return list;
        }

        private static void ExtractAndCleanupTempAttachments(List<Tuple<AttachmentSummary, string>> savedTempFiles)
        {
            if (savedTempFiles == null) return;
            foreach (var pair in savedTempFiles)
            {
                try
                {
                    pair.Item1.ContentPlaintext = AttachmentTextExtractor.ExtractFromFile(pair.Item2, pair.Item1.Filename);
                }
                catch { }
                finally
                {
                    TryDeleteTempFile(pair.Item2);
                }
            }
        }

        private static void CleanupTempAttachments(List<Tuple<AttachmentSummary, string>> savedTempFiles)
        {
            if (savedTempFiles == null) return;
            foreach (var pair in savedTempFiles) TryDeleteTempFile(pair.Item2);
        }
    }
}
