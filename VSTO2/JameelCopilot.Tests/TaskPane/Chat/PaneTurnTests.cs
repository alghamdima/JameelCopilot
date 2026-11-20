using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using JameelCopilot.TaskPane.Chat;
using JameelCopilot.Tests.Helpers;
using Xunit;

namespace JameelCopilot.Tests.TaskPane.Chat
{
    /// <summary>The one turn a pane runs at a time.</summary>
    public class PaneTurnTests
    {
        private readonly List<string> _scripts = new List<string>();

        private PaneTurn NewTurn() => new PaneTurn(script =>
        {
            _scripts.Add(script);
            return Task.CompletedTask;
        });

        [Fact]
        public async Task ASecondTurn_WaitsForTheFirstToEnd()
        {
            var turn = NewTurn();

            Assert.True(turn.TryBegin());
            Assert.False(turn.TryBegin());
            Assert.True(turn.InFlight);

            await turn.EndAsync();

            Assert.False(turn.InFlight);
            Assert.True(turn.TryBegin());
        }

        [Fact]
        public async Task TheComposer_IsOffWhileATurnRuns_AndOnAfter()
        {
            var turn = NewTurn();
            turn.TryBegin();

            await turn.ComposerOffAsync();
            await turn.EndAsync();

            Assert.Equal(new[]
            {
                "jameelcopilot.setComposerEnabled(false, true);",
                "jameelcopilot.setComposerEnabled(true, false);",
            }, _scripts);
        }

        [Fact]
        public async Task Stop_CancelsTheRunningTurn_AndNothingBetweenTurns()
        {
            var turn = NewTurn();
            turn.Stop();   // no turn: nothing to cancel
            Assert.Equal(CancellationToken.None, turn.Token);

            turn.TryBegin();
            var token = turn.Token;
            turn.Stop();

            Assert.True(token.IsCancellationRequested);
            await turn.EndAsync();
            Assert.Equal(CancellationToken.None, turn.Token);
            turn.Stop();   // after the end: no throw
        }

        // Every turn of both panes takes the one gate: no controller keeps its own flag, token or composer script.
        [Theory]
        [InlineData("Chat", "ChatController.cs", 3)]
        [InlineData("InboxCopilot", "InboxCopilotController.cs", 3)]
        public void EachPane_RunsItsTurnsThroughPaneTurn(string folder, string file, int turns)
        {
            var controller = RepoFiles.ReadWithParts("VSTO2", "JameelCopilot", "TaskPane", folder, file);

            Assert.DoesNotContain("setComposerEnabled", controller);
            Assert.DoesNotContain("new CancellationTokenSource", controller);
            Assert.Equal(turns, System.Text.RegularExpressions.Regex.Matches(controller, @"_turn\.TryBegin\(\)").Count);
            Assert.Equal(turns, System.Text.RegularExpressions.Regex.Matches(controller, @"await _turn\.EndAsync\(\);").Count);
            Assert.Contains("_turn.Stop();", controller);
        }
    }
}
