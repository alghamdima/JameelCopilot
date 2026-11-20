using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using JameelCopilot.Services;
using Xunit;

namespace JameelCopilot.Tests.Services
{
    public class ApiErrorsTests
    {
        [Fact]
        public void NotConfigured_Copy()
        {
            Assert.Equal("Jameel Copilot is not configured. Contact IT.", ApiErrors.NotConfigured);
        }

        // What the user reads when something other than the AI service fails: never an exception's text.
        [Fact]
        public void OtherFailures_Copy()
        {
            Assert.Equal("Jameel Copilot ran into a problem. Try again.", ApiErrors.Unexpected);
            Assert.Equal("The export could not be made. Try again.", ApiErrors.ExportFailed);
            Assert.Equal("The file could not be opened.", ApiErrors.OpenFileFailed);
            Assert.Equal("The folder could not be shown.", ApiErrors.RevealFailed);
            Assert.Equal("This step could not be completed.", ApiErrors.StepFailed);
            Assert.Equal("Jameel Copilot could not start its pane. Restart Outlook, and contact IT if it happens again.", ApiErrors.PaneFailed);
        }

        // An export failure says what the user can act on, by its code; the exception's words never.
        [Theory]
        [InlineData("webview2_missing", "Microsoft Edge WebView2 Runtime is required to export PDF files. Contact IT.")]
        [InlineData("disk_full", "The disk is full. Free some space, then try again.")]
        [InlineData("file_locked", "The file is open in another program. Close it, then try again.")]
        [InlineData("pdf_render_failed", "The export could not be made. Try again.")]
        [InlineData(null, "The export could not be made. Try again.")]
        public void AnExportFailure_SaysWhatToDo(string code, string text)
        {
            Assert.Equal(text, ApiErrors.ForExport(code));
        }

        // The page gets a failed tool's code with ApiErrors' text; the model keeps the tool's own words.
        [Theory]
        [InlineData("outlook_export_pdf", "{\"error\":{\"code\":\"pdf_render_failed\",\"message\":\"Access to C:\\\\Users\\\\x\\\\a.pdf denied\"}}", "{\"error\":{\"code\":\"pdf_render_failed\",\"message\":\"The export could not be made. Try again.\"}}")]
        [InlineData("outlook_read_message", "{\"error\":{\"code\":\"InvalidOperationException\",\"message\":\"Object reference not set\"}}", "{\"error\":{\"code\":\"InvalidOperationException\",\"message\":\"This step could not be completed.\"}}")]
        [InlineData("outlook_read_message", "{\"error\":\"busy\"}", "{\"error\":{\"code\":\"failed\",\"message\":\"This step could not be completed.\"}}")]
        public void AFailedToolResult_ReachesThePageWithoutItsMessage(string tool, string result, string page)
        {
            Assert.Equal(page, JameelCopilot.TaskPane.Chat.PageToolResult.For(tool, false, result));
        }

        [Theory]
        [InlineData(true, "{\"subject\":\"error\"}")]
        [InlineData(true, "{\"error\":{\"code\":\"x\"}}")]
        public void ASuccessfulResult_ReachesThePageAsItIs(bool ok, string result)
        {
            Assert.Equal(result, JameelCopilot.TaskPane.Chat.PageToolResult.For("outlook_read_message", ok, result));
        }

        [Theory]
        [InlineData(HttpStatusCode.Unauthorized)]
        [InlineData(HttpStatusCode.Forbidden)]
        public void SignInFailures(HttpStatusCode status)
        {
            Assert.Equal("Jameel Copilot could not sign in to the AI service. Contact IT.", ApiErrors.ForStatus(status, null));
        }

        [Fact]
        public void Busy_WithRetryAfter_ShowsTheSeconds()
        {
            Assert.Equal(
                "The AI service is busy. Try again in 12 seconds.",
                ApiErrors.ForStatus((HttpStatusCode)429, TimeSpan.FromSeconds(12)));
        }

        [Fact]
        public void Busy_RoundsUpAFractionOfASecond()
        {
            Assert.Equal(
                "The AI service is busy. Try again in 2 seconds.",
                ApiErrors.ForStatus((HttpStatusCode)429, TimeSpan.FromSeconds(1.2)));
        }

        [Theory]
        [InlineData(null)]
        [InlineData(0d)]
        [InlineData(-5d)]
        public void Busy_WithoutAUsableRetryAfter(double? seconds)
        {
            var retryAfter = seconds.HasValue ? TimeSpan.FromSeconds(seconds.Value) : (TimeSpan?)null;

            Assert.Equal("The AI service is busy. Try again shortly.", ApiErrors.ForStatus((HttpStatusCode)429, retryAfter));
        }

        [Theory]
        [InlineData(HttpStatusCode.InternalServerError, "The AI service returned an error (HTTP 500).")]
        [InlineData(HttpStatusCode.BadRequest, "The AI service returned an error (HTTP 400).")]
        [InlineData(HttpStatusCode.Redirect, "The AI service returned an error (HTTP 302).")]
        public void OtherStatuses_ShowTheCode(HttpStatusCode status, string expected)
        {
            Assert.Equal(expected, ApiErrors.ForStatus(status, null));
        }

        [Fact]
        public void NetworkFailures_CannotReach()
        {
            const string expected = "Jameel Copilot cannot reach the AI service.";

            Assert.Equal(expected, ApiErrors.ForException(new HttpRequestException("name not resolved")));
            Assert.Equal(expected, ApiErrors.ForException(new WebException("tls")));
            Assert.Equal(expected, ApiErrors.ForException(new TaskCanceledException()));
            Assert.Equal(expected, ApiErrors.ForException(new IOException("reset")));
        }
    }
}
