using System;
using System.IO;
using System.Linq;
using JameelCopilot.Services.Tools;
using JameelCopilot.Tests.Helpers;
using Xunit;

namespace JameelCopilot.Tests.Services.Tools
{
    /// <summary>
    /// The all-mail search, newest first, stops looking in a folder only when
    /// that folder cannot hold anything newer than the results already kept
    /// (owner, 2026-11-19: exact, not "two folders and enough results").
    /// </summary>
    public class SearchFolderPruningTests
    {
        private static readonly DateTimeOffset Day = new DateTimeOffset(2026, 11, 19, 0, 0, 0, TimeSpan.FromHours(3));

        private static DateTimeOffset[] Kept(params int[] hours) => hours.Select(h => Day.AddHours(h)).ToArray();

        [Fact]
        public void AFolderWhoseNewestIsOlderThanAllWeNeed_IsSkipped()
        {
            // Three wanted; the third newest kept is 08:00. A folder whose newest is 07:00 adds nothing.
            Assert.True(SearchFallbackBudget.CanSkipFolder(Kept(10, 9, 8, 2), 3, Day.AddHours(7)));
        }

        [Fact]
        public void AFolderWithNewerMail_IsSearched()
        {
            // The rule-filed folder with today's mail: the reason this exists.
            Assert.False(SearchFallbackBudget.CanSkipFolder(Kept(10, 9, 8, 2), 3, Day.AddHours(9)));
            Assert.False(SearchFallbackBudget.CanSkipFolder(Kept(10, 9, 8), 3, Day.AddHours(8)));   // a tie may still win
        }

        [Fact]
        public void UntilEnoughAreKept_EveryFolderIsSearched()
        {
            Assert.False(SearchFallbackBudget.CanSkipFolder(Kept(10, 9), 3, Day.AddHours(1)));
            Assert.False(SearchFallbackBudget.CanSkipFolder(Kept(), 1, Day));
        }

        [Fact]
        public void AFolderWithNoMatchingMail_IsSkipped_AndOneOutlookCouldNotRead_IsSearched()
        {
            Assert.True(SearchFallbackBudget.CanSkipFolder(Kept(10, 9, 8), 3, null));
            Assert.True(SearchFallbackBudget.CanSkipFolder(Kept(), 3, null));
            Assert.False(SearchFallbackBudget.CanSkipFolder(Kept(10, 9, 8), 3, DateTimeOffset.MaxValue));
        }

        [Fact]
        public void TheSearch_PrunesExactly_InsteadOfStoppingAfterTwoFolders()
        {
            var search = File.ReadAllText(RepoFiles.Find("VSTO2", "JameelCopilot", "Services", "Tools", "LiveOutlookSurface.Search.cs"));

            Assert.DoesNotContain("allInputs.Count >= args.MaxResults && searched >= 2", search);
            Assert.Contains("SearchFallbackBudget.CanSkipFolder(", search);
        }
    }
}
