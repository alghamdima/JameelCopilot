using System;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Web.WebView2.WinForms;
using JameelCopilot.Diagnostics;

namespace JameelCopilot.TaskPane.Chat
{
    /// <summary>Runs a script in a pane's page, from any thread.</summary>
    internal static class WebViewScripts
    {
        /// <summary>
        /// Every WebView2 property or method, even reading CoreWebView2, must be
        /// used on the UI thread: marshal first, then touch the control. The
        /// control is read when the script runs, not when it was asked for.
        /// Off the UI thread the script is posted and not awaited, so only a
        /// failure on the UI thread, or in posting, is logged; none is thrown:
        /// a chat turn must not stall on the page.
        /// </summary>
        public static async Task RunAsync(Func<WebView2> webView, Func<bool> disposed, string script, string logTag)
        {
            if (disposed()) return;
            try
            {
                var marshaller = Globals.ThisAddIn?.OutlookMarshaller;
                if (marshaller != null && Thread.CurrentThread.ManagedThreadId != marshaller.UiThreadId)
                {
                    await marshaller.RunAsync(() =>
                    {
                        if (disposed()) return;
                        var core = webView()?.CoreWebView2;
                        if (core == null) return;
                        _ = core.ExecuteScriptAsync(script);
                    }, CancellationToken.None).ConfigureAwait(false);
                    return;
                }
                var coreOnUi = webView()?.CoreWebView2;
                if (coreOnUi == null) return;
                await coreOnUi.ExecuteScriptAsync(script);
            }
            catch (Exception ex)
            {
                TraceLog.Write("RunScript EXCEPTION: " + TraceLog.Code(ex), logTag);
            }
        }
    }
}
