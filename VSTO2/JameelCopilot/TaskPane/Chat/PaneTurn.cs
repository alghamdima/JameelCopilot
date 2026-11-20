using System;
using System.Threading;
using System.Threading.Tasks;

namespace JameelCopilot.TaskPane.Chat
{
    /// <summary>
    /// The one turn a pane runs at a time (a chat turn, a draft, a review, a
    /// card): the gate, the token Stop cancels, and the composer switched off
    /// while it runs and on again after. Learn my style runs on its own
    /// (StyleBridge) and does not start while a turn runs. Used on the UI
    /// thread, where the pane's turns start and end.
    /// </summary>
    internal sealed class PaneTurn
    {
        private readonly Func<string, Task> _runScript;
        private CancellationTokenSource _cts;

        public PaneTurn(Func<string, Task> runScript)
        {
            _runScript = runScript ?? throw new ArgumentNullException(nameof(runScript));
        }

        public bool InFlight { get; private set; }

        /// <summary>The running turn's token; none between turns.</summary>
        public CancellationToken Token => _cts?.Token ?? CancellationToken.None;

        /// <summary>Takes the gate; false while another turn runs. A true answer is ended with <see cref="EndAsync"/>.</summary>
        public bool TryBegin()
        {
            if (InFlight) return false;
            InFlight = true;
            _cts = new CancellationTokenSource();
            return true;
        }

        /// <summary>Switches the composer off and shows Stop.</summary>
        public Task ComposerOffAsync() => _runScript("jameelcopilot.setComposerEnabled(false, true);");

        /// <summary>Releases the gate and switches the composer on again.</summary>
        public Task EndAsync()
        {
            InFlight = false;
            _cts?.Dispose();
            _cts = null;
            return _runScript("jameelcopilot.setComposerEnabled(true, false);");
        }

        /// <summary>Cancels the running turn, if any (the page's Stop, the pane closing).</summary>
        public void Stop()
        {
            try { _cts?.Cancel(); } catch { }
        }
    }
}
