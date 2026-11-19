using System;
using System.IO;
using JameelCopilot.Services.Tools;
using JameelCopilot.Tests.Helpers;
using Xunit;
using Step = JameelCopilot.Services.Tools.LiveOutlookSurface.TeamsStep;

namespace JameelCopilot.Tests.Services.Tools
{
    /// <summary>
    /// A Teams meeting opened from a card gets its join link: Outlook adds it
    /// when it takes the Teams provider, else Jameel Copilot presses the meeting
    /// window's Teams button, once it is sure no link is on its way.
    /// </summary>
    public class TeamsLinkStepsTests
    {
        private static Step Next(int tick, bool hasLink = false, bool providerSet = false, int tries = 0, bool running = false, bool clicked = false) =>
            LiveOutlookSurface.NextTeamsStep(tick, hasLink, providerSet, tries, running, clicked);

        [Fact]
        public void AMeetingWithItsLink_NeedsNothing()
        {
            Assert.Equal(Step.Stop, Next(1, hasLink: true));
            Assert.Equal(Step.Stop, Next(5, hasLink: true, running: true));
        }

        [Fact]
        public void WithNoProvider_TheButtonIsPressedAtOnce()
        {
            Assert.Equal(Step.Click, Next(1));
        }

        // Pressing the button while Outlook adds the link itself would take the link off again.
        [Fact]
        public void WhenOutlookTookTheProvider_ItWaitsForTheLinkFirst()
        {
            for (var tick = 1; tick < LiveOutlookSurface.TeamsProviderWaitTicks; tick++)
                Assert.Equal(Step.Wait, Next(tick, providerSet: true));
            Assert.Equal(Step.Click, Next(LiveOutlookSurface.TeamsProviderWaitTicks, providerSet: true));
        }

        [Fact]
        public void APressedButton_IsWaitedFor_NotPressedAgain()
        {
            Assert.Equal(Step.Wait, Next(2, tries: 1, running: true));
            Assert.Equal(Step.Wait, Next(3, tries: 1, clicked: true));
        }

        [Fact]
        public void AButtonNotFound_IsTriedOnceMore_ThenLeft()
        {
            Assert.Equal(Step.Click, Next(2, tries: 1));
            Assert.Equal(Step.Stop, Next(3, tries: 2));
        }

        [Fact]
        public void ItStops_AfterAFewSeconds_Whatever_Happens()
        {
            Assert.Equal(Step.Stop, Next(LiveOutlookSurface.TeamsMaxTicks, tries: 1, clicked: true));
            Assert.Equal(Step.Stop, Next(LiveOutlookSurface.TeamsMaxTicks, providerSet: true));
        }

        // The old code reported "pressed" before the press ran, so it never tried again, and with no
        // caption it searched every window of Outlook for a Teams button.
        [Fact]
        public void ThePress_ReportsWhatHappened_AndNeedsTheMeetingsWindow()
        {
            var calendar = File.ReadAllText(RepoFiles.Find("VSTO2", "JameelCopilot", "Services", "Tools", "LiveOutlookSurface.Calendar.cs"));

            Assert.DoesNotContain("invoked || true", calendar);
            Assert.Contains("private static Task<bool> TryInvokeTeamsRibbonButtonAsync(string caption)", calendar);
            Assert.Contains("if (string.IsNullOrEmpty(caption)) return Task.FromResult(false);", calendar);
            Assert.DoesNotContain("IndexOf(\"Meeting\"", calendar);
        }
    }
}
