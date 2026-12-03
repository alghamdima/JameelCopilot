using System;
using Microsoft.Office.Tools;
using Outlook = Microsoft.Office.Interop.Outlook;
using JameelCopilot.Diagnostics;
using JameelCopilot.Services;
using JameelCopilot.Services.Export;
using JameelCopilot.Services.Prefs;
using JameelCopilot.TaskPane;
using JameelCopilot.TaskPane.InboxCopilot;

namespace JameelCopilot
{
    public partial class ThisAddIn
    {
        public CustomApiChatService ChatService { get; private set; }
        public OutlookThreadMarshaller OutlookMarshaller { get; private set; }
        public UserPrefsService UserPrefs { get; private set; }

        /// <summary>The user's saved Jameel Copilot conversations, kept in their mailbox.</summary>
        public ChatArchive Chats { get; private set; }

        /// <summary>What the user asked Jameel Copilot to remember, kept in their mailbox.</summary>
        public UserMemoryService Memory { get; private set; }

        /// <summary>The user's own prompts (their chips), kept like the memory notes.</summary>
        public UserMemoryService Prompts { get; private set; }
        public IdResolver IdResolver { get; private set; }
        public JameelCopilot.Services.Tools.IOutlookAdvancedSearchRunner AdvancedSearchRunner { get; private set; }
        public JameelCopilot.Services.Tools.IFolderClassifier FolderClassifier { get; private set; }
        private PdfRenderer _pdfRenderer;
        public PdfRenderer PdfRenderer => _pdfRenderer ?? (_pdfRenderer = new PdfRenderer());
        private ExportPathResolver _exportPathResolver;
        public ExportPathResolver ExportPathResolver => _exportPathResolver ?? (_exportPathResolver = new ExportPathResolver());
        private IExportPathPolicy _exportPathPolicy;
        public IExportPathPolicy ExportPathPolicy => _exportPathPolicy ?? (_exportPathPolicy = new ExportPathPolicy(ExportPathResolver));

        private JameelCopilot.Services.Tools.LiveAdvancedSearchHost _advancedSearchHost;

        private bool _servicesReady;

        // Outlook times this and disables an add-in whose start takes over a
        // second (the median of five starts). Nothing is built here: what the
        // panes need is built by the first click on a Jameel Copilot button.
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            TraceLog.MarkUiThread();
            TraceLog.Write("ThisAddIn_Startup entered", "ThisAddIn");

            // What "Always enable this add-in" does, so a slow start does not
            // leave the user without Jameel Copilot. One registry value; a company policy still decides.
            try
            {
                TraceLog.Write("Do-not-disable list: " + AddinResiliency.KeepEnabled(Application.Version), "ThisAddIn");
            }
            catch (Exception ex)
            {
                TraceLog.Write("Do-not-disable list failed: " + ex.GetType().Name, "ThisAddIn");
            }

            // Catch every unhandled exception that escapes a WinForms event
            // handler or background task. Helps us see exceptions that would
            // otherwise be swallowed during this freeze investigation.
            System.Windows.Forms.Application.ThreadException += (s, ev) =>
                TraceLog.Write("Application.ThreadException: " + ev.Exception, "GlobalEx");
            System.AppDomain.CurrentDomain.UnhandledException += (s, ev) =>
                TraceLog.Write("AppDomain.UnhandledException: " + ev.ExceptionObject, "GlobalEx");
            System.Threading.Tasks.TaskScheduler.UnobservedTaskException += (s, ev) =>
            {
                TraceLog.Write("UnobservedTaskException: " + ev.Exception, "GlobalEx");
                ev.SetObserved();
            };
        }

        /// <summary>
        /// Builds what the panes and the About dialog need, once, on the UI
        /// thread. Every entry point calls it first. One attempt: a failure is
        /// logged and the pane then says Jameel Copilot is not available.
        /// </summary>
        private void EnsureServices()
        {
            if (_servicesReady) return;
            _servicesReady = true;

            try
            {
                Config.Load();
                ChatService = new CustomApiChatService();

                // SynchronizationContext captured on the Outlook UI thread.
                // Forms apps install a WindowsFormsSynchronizationContext per
                // UI thread; for a VSTO add-in, that's done by the runtime
                // before ThisAddIn_Startup. If we somehow don't have one
                // (e.g. running under a non-Forms host in tests), we install
                // one explicitly so OutlookThreadMarshaller has somewhere to
                // post.
                var syncCtx = System.Threading.SynchronizationContext.Current;
                TraceLog.Write("SynchronizationContext.Current is "
                    + (syncCtx == null ? "NULL" : syncCtx.GetType().FullName + " hash=" + syncCtx.GetHashCode()),
                    "ThisAddIn");
                if (syncCtx == null)
                {
                    syncCtx = new System.Windows.Forms.WindowsFormsSynchronizationContext();
                    System.Threading.SynchronizationContext.SetSynchronizationContext(syncCtx);
                    TraceLog.Write("Installed new WindowsFormsSynchronizationContext hash=" + syncCtx.GetHashCode(), "ThisAddIn");
                    // CRITICAL: force the marshaling control's HWND to be
                    // created on THIS (UI) thread. WindowsFormsSynchronizationContext
                    // lazily creates its marshaling control on the thread that
                    // first calls Post against it. If we let a threadpool
                    // thread Post first, the HWND ends up on the threadpool
                    // thread, which has no message pump - every subsequent
                    // post is silently lost. This warm-up Post from the UI
                    // thread guarantees the HWND lives on the UI thread.
                    syncCtx.Post(_ => TraceLog.Write("Warm-up Post fired", "ThisAddIn"), null);
                    TraceLog.Write("Posted warm-up to force marshaling-control HWND on UI thread", "ThisAddIn");
                }
                OutlookMarshaller = new OutlookThreadMarshaller(syncCtx);
                var userStore = new MailboxUserStore(Application, OutlookMarshaller);
                UserPrefs = new UserPrefsService(userStore);
                Chats = new ChatArchive(userStore);
                Memory = new UserMemoryService(userStore);
                Prompts = new UserMemoryService(userStore, "Prompts");
                IdResolver = new IdResolver();
                TraceLog.Write("Services initialized OK; marshaller _uiThreadId=" + OutlookMarshaller.UiThreadId, "ThisAddIn");

                // Phase 3b: shared AdvancedSearch host + runner. One host
                // owns the AdvancedSearchComplete subscription for the whole
                // process; one runner serialises in-flight searches.
                FolderClassifier = new JameelCopilot.Services.Tools.FolderClassifier();
                _advancedSearchHost = new JameelCopilot.Services.Tools.LiveAdvancedSearchHost(
                    this.Application, OutlookMarshaller, IdResolver);
                AdvancedSearchRunner = new JameelCopilot.Services.Tools.OutlookAdvancedSearchRunner(_advancedSearchHost);
                TraceLog.Write("AdvancedSearch services constructed", "ThisAddIn");
            }
            catch (Exception ex)
            {
                TraceLog.Write("EnsureServices error: " + ex.GetType().Name, "ThisAddIn");
            }
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            try
            {
                // Runner before host: runner unsubscribes its handler from
                // the host on Dispose; the host then drops its own COM
                // subscription. Reverse order would leave a dangling handler.
                try { AdvancedSearchRunner?.Dispose(); }
                catch (Exception ex) { TraceLog.Write("Runner dispose: " + TraceLog.Code(ex), "ThisAddIn"); }
                try { _advancedSearchHost?.Dispose(); }
                catch (Exception ex) { TraceLog.Write("Host dispose: " + TraceLog.Code(ex), "ThisAddIn"); }
                try { _pdfRenderer?.Dispose(); }
                catch (Exception ex) { TraceLog.Write("PDF renderer dispose: " + TraceLog.Code(ex), "ThisAddIn"); }

                ChatService?.Dispose();
            }
            catch (Exception ex)
            {
                TraceLog.Write("Shutdown failed: " + TraceLog.Code(ex), "ThisAddIn");
            }
        }

        /// <summary>
        /// Entry point from the ribbon button (registered on both
        /// TabNewMailMessage and TabMail in Ribbon.xml). Phase 3a routes
        /// based on the currently-active Outlook window: Inspector (compose)
        /// -> existing per-Inspector AITaskPane; Explorer (mailbox view)
        /// -> new per-Explorer InboxCopilotPane.
        /// </summary>
        public void ShowTaskPane()
        {
            using (TraceLog.Scope("ShowTaskPane", "ThisAddIn"))
            try
            {
                EnsureServices();
                object activeWindow = null;
                try { activeWindow = this.Application.ActiveWindow(); } catch { }
                TraceLog.Write("ActiveWindow=" + (activeWindow?.GetType().FullName ?? "<null>"), "ThisAddIn");

                if (activeWindow is Outlook.Inspector insp)
                {
                    ShowInspectorTaskPane(insp);
                    return;
                }
                if (activeWindow is Outlook.Explorer expl)
                {
                    ShowExplorerTaskPane(expl);
                    return;
                }

                // Fallback: no compose window or inbox view in focus.
                TraceLog.Write("No Inspector or Explorer active; showing info dialog", "ThisAddIn");
                System.Windows.Forms.MessageBox.Show(
                    "Open Outlook to your Inbox or compose an email, then click Jameel Copilot.",
                    "Jameel Copilot",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                TraceLog.Write("ShowTaskPane error: " + TraceLog.Failure(ex), "ThisAddIn");
                System.Windows.Forms.MessageBox.Show(
                    JameelCopilot.Services.ApiErrors.Unexpected,
                    "Jameel Copilot",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        private void ShowInspectorTaskPane(Outlook.Inspector inspector)
        {
            foreach (CustomTaskPane pane in this.CustomTaskPanes)
            {
                try
                {
                    if (pane.Window == inspector)
                    {
                        TraceLog.Write("Reusing existing Inspector CustomTaskPane", "ThisAddIn");
                        pane.Visible = !pane.Visible;
                        return;
                    }
                }
                catch (System.Runtime.InteropServices.COMException) { }
            }
            TraceLog.Write("Creating new AITaskPane for Inspector", "ThisAddIn");
            var taskPaneControl = new AITaskPane();
            taskPaneControl.Bind(inspector);
            var customTaskPane = this.CustomTaskPanes.Add(taskPaneControl, "Jameel Copilot", inspector);
            customTaskPane.Width = 400;
            customTaskPane.Visible = true;
            try
            {
                var inspectorEvents = (Outlook.InspectorEvents_10_Event)inspector;
                Outlook.InspectorEvents_10_CloseEventHandler onClose = null;
                onClose = () =>
                {
                    try { inspectorEvents.Close -= onClose; } catch { }
                    try { this.CustomTaskPanes.Remove(customTaskPane); } catch { }
                    try { taskPaneControl.Dispose(); } catch { }
                };
                inspectorEvents.Close += onClose;
            }
            catch (Exception ex)
            {
                TraceLog.Write("Inspector Close hook failed: " + TraceLog.Code(ex), "ThisAddIn");
            }
            TraceLog.Write("Inspector CustomTaskPane.Visible = true", "ThisAddIn");
        }

        private void ShowExplorerTaskPane(Outlook.Explorer explorer)
        {
            foreach (CustomTaskPane pane in this.CustomTaskPanes)
            {
                try
                {
                    if (pane.Window == explorer && pane.Control is InboxCopilotPane)
                    {
                        TraceLog.Write("Reusing existing Explorer CustomTaskPane (toggle visibility)", "ThisAddIn");
                        pane.Visible = !pane.Visible;
                        return;
                    }
                }
                catch (System.Runtime.InteropServices.COMException) { }
            }
            TraceLog.Write("Creating new InboxCopilotPane for Explorer", "ThisAddIn");
            var paneControl = new InboxCopilotPane();
            paneControl.Bind(explorer);
            var ctp = this.CustomTaskPanes.Add(paneControl, "Jameel Copilot", explorer);
            ctp.Width = 400;
            ctp.Visible = true;
            TraceLog.Write("Explorer CustomTaskPane.Visible = true", "ThisAddIn");
        }

        /// <summary>
        /// Settings button on the ribbon (Inbox and compose windows).
        /// </summary>
        public void ShowSettings()
        {
            using (TraceLog.Scope("ShowSettings", "ThisAddIn"))
                try
                {
                    EnsureServices();
                    SettingsForm.Open(ChatService);
                }
                catch (Exception ex)
                {
                    TraceLog.Write("ShowSettings error: " + TraceLog.Failure(ex), "ThisAddIn");
                    System.Windows.Forms.MessageBox.Show(
                        JameelCopilot.Services.ApiErrors.Unexpected,
                        "Jameel Copilot",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Error);
                }
        }

        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new Ribbon();
        }

        #region VSTO generated code

        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}
