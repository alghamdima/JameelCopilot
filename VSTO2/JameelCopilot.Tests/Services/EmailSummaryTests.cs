using System;
using System.IO;
using JameelCopilot.Services;
using JameelCopilot.Services.Tools;
using JameelCopilot.Tests.Helpers;
using Xunit;

namespace JameelCopilot.Tests.Services
{
    /// <summary>Summarize and Summarize attachment on the selected email in the Inbox.</summary>
    public class EmailSummaryTests
    {
        [Fact]
        public void TheInstructions_SayWhatToHighlight_InTheReplyLanguage()
        {
            var email = EmailSummary.Instructions("Arabic", attachments: false);
            Assert.StartsWith("Summarize the email (including its quoted conversation thread and any extracted attachment content) concisely in Arabic.", email);
            Assert.Contains("Do not search other unrelated emails.", email);

            var files = EmailSummary.Instructions("English", attachments: true);
            Assert.StartsWith("Summarize the attached file(s) of this email concisely in English.", files);
            Assert.Contains("If an attachment's text could not be extracted, note its filename cleanly.", files);
        }

        [Fact]
        public void TheEmail_TravelsAsData_WithItsAttachmentsAfterTheBody()
        {
            var message = new MessageDetail
            {
                From = "Sara Example <sara@example.com>",
                To = new[] { "me@example.com", "team@example.com" },
                Cc = new string[0],
                ReceivedAt = new DateTimeOffset(2026, 11, 18, 9, 5, 0, TimeSpan.FromHours(3)),
                Subject = "Q4 numbers",
                BodyPlaintext = "Please see the file.",
                Attachments = new[]
                {
                    new AttachmentSummary { Filename = "q4.xlsx", ContentPlaintext = "Revenue 10" },
                    new AttachmentSummary { Filename = "scan.png" },
                },
            };

            using (TestCultures.ArabicDecimals())   // ar-SA: its calendar is Um Al-Qura, so a local date would read 1448
            {
                Assert.Equal(
                    "From: Sara Example <sara@example.com>\nTo: me@example.com; team@example.com\nCc: \nReceived: 2026-11-18 09:05\nSubject: Q4 numbers\n\n" +
                    "Please see the file.\nAttachment: q4.xlsx\nAttachment content:\nRevenue 10\nAttachment: scan.png",
                    EmailSummary.Context(message));
            }
        }

        // CLAUDE.md: callers never add rules to SystemInstructions; the pane takes them from here.
        [Fact]
        public void TheInboxPane_TakesTheInstructionsFromHere()
        {
            var controller = File.ReadAllText(RepoFiles.Find("VSTO2", "JameelCopilot", "TaskPane", "InboxCopilot", "InboxCopilotController.cs"));

            Assert.Contains("SystemInstructions = EmailSummary.Instructions(language, attachments: isAttachmentChip),", controller);
            Assert.DoesNotContain("Summarize the email (including", controller);
            Assert.DoesNotContain("Summarize the attached file(s) of this email", controller);
        }
    }
}
