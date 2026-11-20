using System;
using System.Net;

namespace JameelCopilot.Services
{
    /// <summary>
    /// What the user is told when the AI service can't answer, or something else
    /// fails. The service's own error text, and an exception's, is never shown:
    /// it may repeat mail content, file paths or internals.
    /// </summary>
    internal static class ApiErrors
    {
        public const string NotConfigured = "Jameel Copilot is not configured. Contact IT.";
        public const string SignIn = "Jameel Copilot could not sign in to the AI service. Contact IT.";
        public const string CannotReach = "Jameel Copilot cannot reach the AI service.";
        public const string ErrorInAnswer = "The AI service returned an error.";
        public const string EmptyAnswer = "The AI service returned an empty answer.";
        public const string Unexpected = "Jameel Copilot ran into a problem. Try again.";
        public const string ExportFailed = "The export could not be made. Try again.";
        public const string OpenFileFailed = "The file could not be opened.";
        public const string RevealFailed = "The folder could not be shown.";
        public const string StepFailed = "This step could not be completed.";
        public const string PaneFailed = "Jameel Copilot could not start its pane. Restart Outlook, and contact IT if it happens again.";
        /// <summary>An export failure's text by its code: what the user can act on, never the exception's words.</summary>
        public static string ForExport(string code)
        {
            switch (code)
            {
                case "webview2_missing": return "Microsoft Edge WebView2 Runtime is required to export PDF files. Contact IT.";
                case "webview2_init_failed": return "The PDF could not be made: WebView2 did not start. Restart Outlook, and contact IT if it happens again.";
                case "disk_full": return "The disk is full. Free some space, then try again.";
                case "file_locked": return "The file is open in another program. Close it, then try again.";
                case "path_unavailable": return "The Reports folder is not available.";
                case "pdf_render_timeout": return "The PDF took too long to make. Try again.";
                default: return ExportFailed;
            }
        }

        public const string CutAtLimit = "[The answer reached the length limit and stops here.]";

        public static string ForStatus(HttpStatusCode status, TimeSpan? retryAfter)
        {
            var code = (int)status;
            if (code == 401 || code == 403) return SignIn;
            if (code == 429)
            {
                return retryAfter.HasValue && retryAfter.Value > TimeSpan.Zero
                    ? "The AI service is busy. Try again in " + (int)Math.Ceiling(retryAfter.Value.TotalSeconds) + " seconds."
                    : "The AI service is busy. Try again shortly.";
            }
            return "The AI service returned an error (HTTP " + code + ").";
        }

        /// <summary>A request that never got an answer: name resolution, TLS, connection or timeout.</summary>
        public static string ForException(Exception ex)
        {
            return CannotReach;
        }
    }
}
