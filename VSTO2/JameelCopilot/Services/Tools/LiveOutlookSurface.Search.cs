using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace JameelCopilot.Services.Tools
{
    // Mail search: search, count and group, the iterative fallback, the folders searched, and the DASL filter.
    public sealed partial class LiveOutlookSurface
    {
        public SearchResult SearchMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken))
        {
            args = args ?? new SearchMessagesArgs();
            var filter = BuildRestrictFilter(args);
            var scopeMode = (args.Scope ?? "auto").Trim().ToLowerInvariant();

            // For all_mail / auto without an explicit folder, skip the
            // AdvancedSearch primary path entirely. Application.AdvancedSearch
            // empirically throws COMException("Sorry, something went wrong")
            // on multi-store scopes, and building the multi-store scope
            // costs ~10 seconds of UI-thread enumeration that the fallback
            // would have to redo anyway. AdvancedSearch stays the right
            // tool for narrow scopes (specific folder); for all-mail it
            // is pure waste.
            // For auto without an explicit folder: try current_folder first via fast Table API!
            // Only expand across all 44+ folders when current_folder finds nothing (or scope == all_mail).
            if (string.IsNullOrEmpty(args.FolderId) && scopeMode == "auto")
            {
                var localHits = FallbackIterativeSearch(args, filter, "current_folder", ct);
                if (localHits != null && localHits.Messages != null && localHits.Messages.Count > 0)
                {
                    return localHits;
                }
            }

            bool useAdvancedSearch = !string.IsNullOrEmpty(args.FolderId) || scopeMode == "current_folder";

            if (useAdvancedSearch)
            {
                // Step 1: resolve scope on UI thread.
                SearchScope scope;
                try
                {
                    scope = _marshaller.RunAsync(() => BuildSearchScope(args, scopeMode, ct), ct).GetAwaiter().GetResult();
                }
                catch (OperationCanceledException) { throw; }

                JameelCopilot.Diagnostics.TraceLog.Write(
                    "SearchMessages primary=AdvancedSearch start scope_paths=" + (scope.ResolvedFolderPaths?.Count ?? 0)
                    + " sub=" + scope.SearchSubFolders + " filter_len=" + (filter?.Length ?? 0),
                    "LiveOutlookSurface");

                // Step 2: try AdvancedSearch.
                AdvancedSearchResult primary;
                try
                {
                    primary = _runner.RunAsync(scope.ScopeString, filter, scope.SearchSubFolders, _searchTimeout, ct)
                        .GetAwaiter().GetResult();
                }
                catch (OperationCanceledException) { throw; }

                if (primary.Cancelled)
                {
                    JameelCopilot.Diagnostics.TraceLog.Write("SearchMessages primary cancelled by user", "LiveOutlookSurface");
                    throw new OperationCanceledException(ct);
                }

                if (primary.Completed && primary.Items != null)
                {
                    JameelCopilot.Diagnostics.TraceLog.Write(
                        "SearchMessages primary=AdvancedSearch complete raw_count=" + primary.Items.Count,
                        "LiveOutlookSurface");
                    return ProjectWithYieldedSnippets(primary.Items, args, ct);
                }

                var reason = primary.TimedOut ? "timeout" :
                             primary.Error != null ? "com:" + primary.Error.GetType().Name :
                             "null_results";
                JameelCopilot.Diagnostics.TraceLog.Write("SearchMessages fallback reason=" + reason, "LiveOutlookSurface");
            }
            else
            {
                JameelCopilot.Diagnostics.TraceLog.Write(
                    "SearchMessages skipping primary=AdvancedSearch (scope=" + scopeMode + " multi-store fallback path)",
                    "LiveOutlookSurface");
            }

            return FallbackIterativeSearch(args, filter, scopeMode, ct);
        }

        public int CountMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken))
        {
            // CRITICAL perf path. The Phase 3b version routed counts
            // through SearchMessages with MaxResults=int.MaxValue, which
            // built a MessageProjectionInput per mail item across all
            // matching folders. On the user's 200-folder mailbox a
            // single count_messages call could touch ~thousands of items
            // and freeze Outlook for 30+ seconds. Outlook's resiliency
            // detector noticed and threatened to auto-disable the add-in.
            //
            // Items.Count (or Items.Restrict(...).Count) is O(1) metadata
            // most stores serve from cache. Use it. Skip-list still
            // applied at the folder level via ResolveSearchFolders /
            // WalkMailFolders + IFolderClassifier.
            args = args ?? new SearchMessagesArgs();
            var filter = BuildRestrictFilter(args);
            var scopeMode = (args.Scope ?? "auto").Trim().ToLowerInvariant();
            var total = 0;

            IReadOnlyList<Outlook.MAPIFolder> folders;
            try
            {
                folders = _marshaller.RunAsync(
                    () => ResolveSearchFolders(
                        SearchFallbackBudget.CountFolderResolutionArgs(args),
                        allMail: scopeMode != "current_folder",
                        ct),
                    ct).GetAwaiter().GetResult();
            }
            catch (OperationCanceledException) { throw; }

            foreach (var folder in folders)
            {
                ct.ThrowIfCancellationRequested();
                try
                {
                    _marshaller.RunAsync(() =>
                    {
                        ct.ThrowIfCancellationRequested();
                        Outlook.Items items;
                        try
                        {
                            items = string.IsNullOrEmpty(filter)
                                ? folder.Items
                                : folder.Items.Restrict(filter);
                        }
                        catch (COMException) { return; }
                        try { total += items.Count; } catch (COMException) { }
                    }, ct).GetAwaiter().GetResult();
                }
                catch (OperationCanceledException) { throw; }
                // Release Outlook's UI thread between folders (see YieldAsync).
                try { _marshaller.YieldAsync(ct).GetAwaiter().GetResult(); } catch (OperationCanceledException) { throw; }
            }
            return total;
        }

        public IReadOnlyList<AggregationBucket> AggregateMessages(AggregateMessagesArgs args, CancellationToken ct = default(CancellationToken))
        {
            args = args ?? new AggregateMessagesArgs();
            var scopeMode = (args.Scope ?? "auto").Trim().ToLowerInvariant();
            var filter = BuildAggregateFilter(args);
            var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            // Step 1: resolve folder list on UI thread (reuse the existing
            // method used by the search fallback).
            IReadOnlyList<Outlook.MAPIFolder> folders;
            try
            {
                folders = _marshaller.RunAsync(
                    () => ResolveSearchFolders(
                        new SearchMessagesArgs { FolderId = args.FolderId },
                        allMail: scopeMode != "current_folder",
                        ct),
                    ct).GetAwaiter().GetResult();
            }
            catch (OperationCanceledException) { throw; }

            // Step 2: per-folder Table API read, classifier-filter mail rows,
            // group into the dictionary. One marshalled call per folder so the
            // UI thread is released between folders.
            foreach (var folder in folders)
            {
                ct.ThrowIfCancellationRequested();
                try
                {
                    _marshaller.RunAsync(
                        () => AccumulateFolderBuckets(folder, args, filter, counts, ct),
                        ct).GetAwaiter().GetResult();
                }
                catch (OperationCanceledException) { throw; }
            }

            // Step 3: convert dictionary to AggregationBucket list and clamp
            // via TopNBucketSelector for deterministic ordering.
            var allBuckets = counts.Select(kv => new AggregationBucket { Label = kv.Key, Count = kv.Value }).ToList();
            return TopNBucketSelector.TakeTop(allBuckets, args.TopN);
        }

        // Builds a DASL @SQL filter for the aggregate query. Mirrors the
        // existing BuildRestrictFilter clauses for date_from / date_to / from /
        // subject_contains / body_contains. Property names are double-quoted
        // for folder.GetTable() compatibility (same Phase 3b bug).
        // Returns null if no clauses.
        private static string BuildAggregateFilter(AggregateMessagesArgs args)
        {
            var clauses = new List<string>();
            if (!string.IsNullOrEmpty(args.From))
            {
                var f = (args.From ?? "").Replace("'", "''");
                clauses.Add("(" + PropFrom + " LIKE '%" + f + "%' OR " + PropFromEmail + " LIKE '%" + f + "%' OR " + PropFromSmtp + " LIKE '%" + f + "%')");
            }
            if (!string.IsNullOrEmpty(args.SubjectContains))
            {
                clauses.Add(PropSubject + " LIKE '%" + args.SubjectContains.Replace("'", "''") + "%'");
            }
            if (!string.IsNullOrEmpty(args.BodyContains))
            {
                clauses.Add(PropBody + " ci_phrasematch '" + args.BodyContains.Replace("'", "''") + "'");
            }
            if (args.DateFrom.HasValue)
            {
                clauses.Add(PropReceivedAt + " >= '" + args.DateFrom.Value.UtcDateTime.ToString("M/d/yyyy h:mm:ss tt", System.Globalization.CultureInfo.InvariantCulture) + "'");
            }
            if (args.DateTo.HasValue)
            {
                clauses.Add(PropReceivedAt + " <= '" + args.DateTo.Value.UtcDateTime.ToString("M/d/yyyy h:mm:ss tt", System.Globalization.CultureInfo.InvariantCulture) + "'");
            }
            if (clauses.Count == 0) return null;
            return "@SQL=" + string.Join(" AND ", clauses);
        }

        // Read one folder's rows via the Table API, classify mail-only, and
        // accumulate counts into the shared dictionary keyed by args.GroupBy.
        private void AccumulateFolderBuckets(
            Outlook.MAPIFolder folder,
            AggregateMessagesArgs args,
            string filter,
            Dictionary<string, int> counts,
            CancellationToken ct)
        {
            if (folder == null) return;

            string folderName = "";
            bool folderIsMail = true;
            try { folderName = folder.Name ?? ""; } catch (COMException) { }
            try { folderIsMail = folder.DefaultItemType == Outlook.OlItemType.olMailItem; } catch (COMException) { }
            if (_classifier.IsSystemFolder(folderName, folderIsMail)) return;

            Outlook.Table table;
            try
            {
                table = folder.GetTable(filter ?? "", Outlook.OlTableContents.olUserItems);
            }
            catch (COMException ex)
            {
                try { JameelCopilot.Diagnostics.TraceLog.Write("AggregateMessages GetTable COMException folder=" + folderName + ": " + JameelCopilot.Diagnostics.TraceLog.Code(ex), "LiveOutlookSurface"); } catch { }
                return;
            }

            try
            {
                table.Columns.RemoveAll();
                table.Columns.Add("SenderName");
                table.Columns.Add("SenderEmailAddress");
                table.Columns.Add("ReceivedTime");
                table.Columns.Add("MessageClass");
            }
            catch (COMException) { }

            int rowsScanned = 0;
            try
            {
                while (!table.EndOfTable)
                {
                    ct.ThrowIfCancellationRequested();
                    rowsScanned++;
                    Outlook.Row row = null;
                    try
                    {
                        row = table.GetNextRow();
                        if (row == null) break;

                        string messageClass = "";
                        try { messageClass = row["MessageClass"] as string ?? ""; } catch (COMException) { }
                        if (!TableMessageClassFilter.IsMailMessage(messageClass)) continue;

                        string key = ResolveBucketKey(row, folderName, args.GroupBy);
                        if (key == null) continue;

                        int existing;
                        counts.TryGetValue(key, out existing);
                        counts[key] = existing + 1;
                    }
                    catch (COMException) { break; }
                    finally
                    {
                        if (row != null && Marshal.IsComObject(row))
                        {
                            try { Marshal.ReleaseComObject(row); } catch { }
                        }
                    }

                    // Pump UI every ~50 rows so a big folder doesn't freeze
                    // the UI for the whole folder scan.
                    if ((rowsScanned % 50) == 0) YieldUi(ct);
                }
            }
            catch (COMException ex)
            {
                try { JameelCopilot.Diagnostics.TraceLog.Write("AggregateMessages row scan COMException folder=" + folderName + ": " + JameelCopilot.Diagnostics.TraceLog.Code(ex), "LiveOutlookSurface"); } catch { }
            }
            finally
            {
                if (table != null && Marshal.IsComObject(table))
                {
                    try { Marshal.ReleaseComObject(table); } catch { }
                }
            }
        }

        // Picks the bucket key for one row given args.GroupBy.
        private static string ResolveBucketKey(Outlook.Row row, string folderName, string groupBy)
        {
            if (string.Equals(groupBy, "folder", StringComparison.OrdinalIgnoreCase))
            {
                return string.IsNullOrEmpty(folderName) ? null : folderName;
            }

            if (string.Equals(groupBy, "day", StringComparison.OrdinalIgnoreCase))
            {
                try
                {
                    var rt = row["ReceivedTime"];
                    if (rt is DateTime dt) return DateBucketFormatter.Format(new DateTimeOffset(dt));
                }
                catch (COMException) { }
                return DateBucketFormatter.UnknownDate;
            }

            // Default: sender
            string name = "";
            string email = "";
            try { name = row["SenderName"] as string ?? ""; } catch (COMException) { }
            try { email = row["SenderEmailAddress"] as string ?? ""; } catch (COMException) { }
            return SenderKeyNormalizer.Normalize(name, email);
        }

        // Phase 3b primary scope resolver. Runs on the UI thread via the
        // marshaller in SearchMessages. Builds a SearchScope (DASL scope
        // string + SearchSubFolders flag) for Application.AdvancedSearch.
        // Yields the message pump (Application.DoEvents) between each
        // store so Outlook's UI stays responsive while we walk many
        // stores synchronously on the UI thread (35 stores observed in
        // one real trace; that alone froze the UI for ~10 seconds).
        private SearchScope BuildSearchScope(SearchMessagesArgs args, string scopeMode, CancellationToken ct)
        {
            var started = DateTimeOffset.UtcNow;
            var paths = new List<string>();
            bool searchSubFolders = true;

            try
            {
                if (!string.IsNullOrEmpty(args.FolderId))
                {
                    var folder = ResolveFolder(args.FolderId);
                    if (folder != null)
                    {
                        try { paths.Add(folder.FolderPath); } catch (COMException) { }
                    }
                }
                else if (scopeMode == "current_folder")
                {
                    var folder = ResolveCurrentFolder();
                    if (folder != null)
                    {
                        try { paths.Add(folder.FolderPath); } catch (COMException) { }
                    }
                    searchSubFolders = false;
                }
                else
                {
                    foreach (Outlook.Store store in _application.Session.Stores)
                    {
                        try
                        {
                            var root = store.GetRootFolder();
                            if (root != null)
                            {
                                try { paths.Add(root.FolderPath); } catch (COMException) { }
                            }
                        }
                        catch (COMException) { }
                        YieldUi(ct);
                    }
                }
            }
            catch (COMException ex)
            {
                try { JameelCopilot.Diagnostics.TraceLog.Write("BuildSearchScope COMException: " + JameelCopilot.Diagnostics.TraceLog.Code(ex), "LiveOutlookSurface"); } catch { }
            }

            var elapsedMs = (long)(DateTimeOffset.UtcNow - started).TotalMilliseconds;
            try { JameelCopilot.Diagnostics.TraceLog.Write("BuildSearchScope elapsed_ms=" + elapsedMs + " paths=" + paths.Count, "LiveOutlookSurface"); } catch { }

            return new SearchScope
            {
                ScopeString = SearchScopeFormatter.Format(paths),
                SearchSubFolders = searchSubFolders,
                ResolvedFolderPaths = paths,
            };
        }

        // Phase 3b yielding fallback. Walks each folder via one
        // marshaller.RunAsync call so the UI thread is released between
        // folders (Outlook can pump messages between marshalled calls).
        private SearchResult FallbackIterativeSearch(
            SearchMessagesArgs args, string filter, string scopeMode, CancellationToken ct)
        {
            var allInputs = new List<MessageProjectionInput>();
            var searchAllMail = scopeMode == "all_mail" || scopeMode == "auto";

            IReadOnlyList<Outlook.MAPIFolder> folders;
            try
            {
                folders = _marshaller.RunAsync(
                    () => ResolveSearchFolders(args, allMail: searchAllMail, ct),
                    ct).GetAwaiter().GetResult();
            }
            catch (OperationCanceledException) { throw; }

            var searched = 0;
            var pruned = 0;
            bool hasBodyFilter = !string.IsNullOrEmpty(args.Query) || !string.IsNullOrEmpty(args.BodyContains);
            string indexedFilter = hasBodyFilter ? BuildIndexedPhraseFilter(args) : filter;
            string fastMetaFilter = filter;
            if (hasBodyFilter)
            {
                var fallbackSubject = !string.IsNullOrEmpty(args.SubjectContains)
                    ? args.SubjectContains
                    : (!string.IsNullOrEmpty(args.Query) ? args.Query : args.BodyContains);
                var metaArgs = new SearchMessagesArgs
                {
                    SubjectContains = fallbackSubject,
                    From = args.From,
                    To = args.To,
                    DateFrom = args.DateFrom,
                    DateTo = args.DateTo,
                    AttachmentFilter = args.AttachmentFilter,
                    ReadStatus = args.ReadStatus,
                    FlagStatus = args.FlagStatus,
                    ImportanceFilter = args.ImportanceFilter,
                    SortOrder = args.SortOrder,
                    MaxResults = args.MaxResults,
                };
                fastMetaFilter = BuildRestrictFilter(metaArgs);
            }

            foreach (var folder in folders)
            {
                ct.ThrowIfCancellationRequested();
                // Synchronous folder.GetTable() with unindexed textdescription LIKE '%...%' freezes
                // Outlook's UI thread for 12-25s on large Exchange folders (causing white-screen flashes).
                // Use Windows Search indexed ci_phrasematch when enabled on the store (~10x faster and
                // matches full body text!); fall back to fastMetaFilter only on unindexed stores.
                // Newest first over all mail: once enough results are kept, a folder whose newest matching
                // mail is older than the last one wanted cannot add to them. One row read instead of the
                // folder (owner, 2026-11-19); a folder with newer mail, rule-filed say, is still searched.
                if (searchAllMail && args.MaxResults > 0 && args.MaxResults < int.MaxValue
                    && SearchFallbackBudget.DescendingForSortOrder(args.SortOrder) && allInputs.Count >= args.MaxResults)
                {
                    DateTimeOffset? newest;
                    try
                    {
                        newest = _marshaller.RunAsync(() =>
                        {
                            bool inst = false;
                            if (hasBodyFilter)
                            {
                                Outlook.Store st = null;
                                try { st = folder?.Store; inst = st != null && st.IsInstantSearchEnabled; }
                                catch (COMException) { inst = false; }
                                finally { if (st != null && Marshal.IsComObject(st)) { try { Marshal.ReleaseComObject(st); } catch { } } }
                            }
                            return NewestReceived(folder, !hasBodyFilter ? filter : (inst ? indexedFilter : fastMetaFilter));
                        }, ct).GetAwaiter().GetResult();
                    }
                    catch (OperationCanceledException) { throw; }
                    if (SearchFallbackBudget.CanSkipFolder(allInputs.Select(i => i.ReceivedAt).ToList(), args.MaxResults, newest))
                    {
                        pruned++;
                        try { _marshaller.YieldAsync(ct).GetAwaiter().GetResult(); } catch (OperationCanceledException) { throw; }
                        continue;
                    }
                }

                List<MessageProjectionInput> folderInputs = null;
                if (hasBodyFilter && !searchAllMail && _runner != null)
                {
                    string folderPath = "";
                    try { folderPath = _marshaller.RunAsync(() => { try { return folder?.FolderPath ?? ""; } catch (COMException) { return ""; } }, ct).GetAwaiter().GetResult(); }
                    catch (OperationCanceledException) { throw; }
                    if (!string.IsNullOrEmpty(folderPath))
                    {
                        var asyncBody = _runner.RunAsync("'" + folderPath.Replace("'", "''") + "'", indexedFilter ?? filter, false, TimeSpan.FromSeconds(6), ct).GetAwaiter().GetResult();
                        if (asyncBody.Cancelled) throw new OperationCanceledException(ct);
                        if (asyncBody.Completed && asyncBody.Items != null)
                        {
                            folderInputs = asyncBody.Items.ToList();
                        }
                    }
                }

                if (folderInputs == null)
                {
                    try
                    {
                        folderInputs = _marshaller.RunAsync(
                            () =>
                            {
                                bool instantSearch = false;
                                if (hasBodyFilter)
                                {
                                    Outlook.Store st = null;
                                    try { st = folder?.Store; instantSearch = st != null && st.IsInstantSearchEnabled; }
                                    catch (COMException) { instantSearch = false; }
                                    finally { if (st != null && Marshal.IsComObject(st)) { try { Marshal.ReleaseComObject(st); } catch { } } }
                                }
                                var chosenFilter = !hasBodyFilter ? filter : (instantSearch ? indexedFilter : fastMetaFilter);
                                return CollectFolderInputs(folder, args, chosenFilter, ct);
                            },
                            ct).GetAwaiter().GetResult();
                    }
                    catch (OperationCanceledException) { throw; }
                }
                allInputs.AddRange(folderInputs);
                searched++;
                try
                {
                    JameelCopilot.Diagnostics.TraceLog.Write(
                        "SearchMessages fallback folder_done=" + SafeFolderName(folder)
                        + " taken=" + folderInputs.Count + " searched=" + searched,
                        "LiveOutlookSurface");
                }
                catch { }

                // Give Outlook's UI thread a turn between folders. CollectFolderInputs
                // blocks the UI thread for the whole folder; without this the mail
                // client freezes until the walk ends.
                try { _marshaller.YieldAsync(ct).GetAwaiter().GetResult(); } catch (OperationCanceledException) { throw; }
            }

            var projected = ProjectWithYieldedSnippets(allInputs, args, ct);
            try { JameelCopilot.Diagnostics.TraceLog.Write("SearchMessages fallback folders=" + folders.Count + " searched=" + searched + " pruned=" + pruned, "LiveOutlookSurface"); } catch { }
            return projected;
        }

        private SearchResult ProjectWithYieldedSnippets(
            IReadOnlyList<MessageProjectionInput> allInputs, SearchMessagesArgs args, CancellationToken ct)
        {
            // Sort and clamp in pure C# OFF the UI thread, then evaluate each survivor's
            // SnippetFactory in its OWN tiny UI-thread post so Outlook never stalls across 25 items!
            var items = allInputs ?? new MessageProjectionInput[0];
            var preProjected = SearchResultProjector.Project(
                items.Select(i => i == null ? null : new MessageProjectionInput
                {
                    Id = i.Id,
                    Subject = i.Subject,
                    From = i.From,
                    To = i.To,
                    ReceivedAt = i.ReceivedAt,
                    HasAttachments = i.HasAttachments,
                    FolderName = i.FolderName,
                    FolderDefaultItemTypeIsMail = i.FolderDefaultItemTypeIsMail,
                    SnippetFactory = null,
                }),
                args,
                _classifier);

            var inlineById = new Dictionary<string, string>(StringComparer.Ordinal);
            var factoryById = new Dictionary<string, Func<string>>(StringComparer.Ordinal);
            foreach (var inp in items)
            {
                if (inp == null || string.IsNullOrEmpty(inp.Id)) continue;
                if (!string.IsNullOrEmpty(inp.InlineSnippet) && !inlineById.ContainsKey(inp.Id))
                    inlineById[inp.Id] = inp.InlineSnippet;
                else if (inp.SnippetFactory != null && !factoryById.ContainsKey(inp.Id))
                    factoryById[inp.Id] = inp.SnippetFactory;
            }
            int snippetsRead = 0;
            foreach (var msg in preProjected.Messages)
            {
                ct.ThrowIfCancellationRequested();
                if (inlineById.TryGetValue(msg.Id, out var fastSnippet))
                {
                    msg.Snippet = fastSnippet;
                    continue;
                }
                if (snippetsRead >= 45) continue;
                if (factoryById.TryGetValue(msg.Id, out var fn))
                {
                    msg.Snippet = _marshaller.RunAsync(() =>
                    {
                        try { return fn() ?? ""; } catch { return ""; }
                    }, ct).GetAwaiter().GetResult();
                    snippetsRead++;
                }
            }
            return preProjected;
        }

        // Collect one folder's worth of MessageProjectionInput using Outlook's
        // Table API. Table.GetTable() returns a server-side index-backed view
        // that supports bulk column reads, Restrict, and Sort with NO
        // per-item COM round trips. On a 200-folder smoke that previously
        // took 100s+ via folder.Items iteration, this brings each folder's
        // collection cost from ~300-4500 ms down to ~10-50 ms.
        //
        // Body is still deferred via SnippetFactory and resolved on demand
        // (GetItemFromID + read Body) only for items the projector keeps
        // in its top-N.
        private List<MessageProjectionInput> CollectFolderInputs(
            Outlook.MAPIFolder folder, SearchMessagesArgs args, string filter, CancellationToken ct)
        {
            var inputs = new List<MessageProjectionInput>();
            if (folder == null) return inputs;

            string folderName = "";
            bool folderIsMail = true;
            try { folderName = folder.Name ?? ""; } catch (COMException) { }
            try { folderIsMail = folder.DefaultItemType == Outlook.OlItemType.olMailItem; } catch (COMException) { }
            if (_classifier.IsSystemFolder(folderName, folderIsMail)) return inputs;

            Outlook.Table table;
            try
            {
                table = folder.GetTable(filter ?? "", Outlook.OlTableContents.olUserItems);
            }
            catch (COMException ex)
            {
                try { JameelCopilot.Diagnostics.TraceLog.Write("CollectFolderInputs GetTable COMException folder=" + folderName + ": " + JameelCopilot.Diagnostics.TraceLog.Code(ex), "LiveOutlookSurface"); } catch { }
                return inputs;
            }

            try
            {
                table.Columns.RemoveAll();
                table.Columns.Add("EntryID");
                table.Columns.Add("Subject");
                table.Columns.Add("SenderName");
                table.Columns.Add("SenderEmailAddress");
                table.Columns.Add("To");
                table.Columns.Add("ReceivedTime");
                table.Columns.Add("MessageClass");
                // Use DASL for hasattachment so we get a clean bool, plus a 255-char body preview
                // straight from the server-side MAPI table so up to 50-10000 items get snippets in 0 ms!
                try { table.Columns.Add("urn:schemas:httpmail:hasattachment"); } catch { }
                try { table.Columns.Add("http://schemas.microsoft.com/mapi/proptag/0x1000001F"); } catch { }
            }
            catch (COMException ex)
            {
                try { JameelCopilot.Diagnostics.TraceLog.Write("CollectFolderInputs Columns COMException folder=" + folderName + ": " + JameelCopilot.Diagnostics.TraceLog.Code(ex), "LiveOutlookSurface"); } catch { }
            }

            // Server-side sort using Outlook's index.
            try
            {
                var descending = SearchFallbackBudget.DescendingForSortOrder(args.SortOrder);
                table.Sort("ReceivedTime",
                    descending ? Outlook.OlSortOrder.olDescending : Outlook.OlSortOrder.olAscending);
            }
            catch (COMException) { /* best-effort; some stores reject Sort */ }

            var limit = SearchFallbackBudget.PerFolderItems(args);
            int taken = 0;
            int rowsScanned = 0;
            // Scan a small buffer past `limit` so we can skip non-mail rows
            // (meeting reqs, calendar items pinned to mail folders, etc.)
            // without falling short. With taken-counting only mail messages
            // this buffer is rarely needed but cheap insurance.
            int rowScanCap = Math.Max(limit * 3, 10);

            try
            {
                while (!table.EndOfTable && taken < limit && rowsScanned < rowScanCap)
                {
                    ct.ThrowIfCancellationRequested();
                    rowsScanned++;
                    Outlook.Row row = null;
                    try
                    {
                        row = table.GetNextRow();
                        if (row == null) break;
                        var input = TryBuildFallbackInputFromRow(row, folderName, folderIsMail);
                        if (input != null) { inputs.Add(input); taken++; }
                    }
                    catch (COMException) { break; }
                    finally
                    {
                        if (row != null && Marshal.IsComObject(row))
                        {
                            try { Marshal.ReleaseComObject(row); } catch { }
                        }
                    }
                }
            }
            catch (COMException ex)
            {
                try { JameelCopilot.Diagnostics.TraceLog.Write("CollectFolderInputs row scan COMException folder=" + folderName + ": " + JameelCopilot.Diagnostics.TraceLog.Code(ex), "LiveOutlookSurface"); } catch { }
            }
            finally
            {
                if (table != null && Marshal.IsComObject(table))
                {
                    try { Marshal.ReleaseComObject(table); } catch { }
                }
            }

            return inputs;
        }

        // Reads one Outlook.Table row into a MessageProjectionInput. Returns
        // null for non-mail rows or rows that fail to project. EntryID is
        // captured for the snippet factory so we only pay Body cost for
        // items the projector keeps as top-N survivors.
        private MessageProjectionInput TryBuildFallbackInputFromRow(
            Outlook.Row row, string folderName, bool folderIsMail)
        {
            string messageClass = "";
            try { messageClass = row["MessageClass"] as string ?? ""; } catch (COMException) { }
            if (!TableMessageClassFilter.IsMailMessage(messageClass)) return null;

            string entryId = "";
            try { entryId = row["EntryID"] as string ?? ""; } catch (COMException) { }
            string id = "";
            try { if (!string.IsNullOrEmpty(entryId)) id = _ids.Shorten(entryId); } catch (COMException) { }

            string subject = "";
            try { subject = row["Subject"] as string ?? ""; } catch (COMException) { }

            string senderName = "";
            try { senderName = row["SenderName"] as string ?? ""; } catch (COMException) { }
            string senderEmail = "";
            try { senderEmail = row["SenderEmailAddress"] as string ?? ""; } catch (COMException) { }
            string from = !string.IsNullOrEmpty(senderName) ? senderName : (senderEmail ?? "");

            string to = "";
            try { to = row["To"] as string ?? ""; } catch (COMException) { }

            DateTimeOffset receivedAt = DateTimeOffset.MinValue;
            try
            {
                var rt = row["ReceivedTime"];
                if (rt is DateTime dt) receivedAt = ToOffset(dt);
            }
            catch (COMException) { }

            bool hasAttachments = false;
            try
            {
                var ha = row["urn:schemas:httpmail:hasattachment"];
                if (ha is bool b) hasAttachments = b;
            }
            catch (COMException) { }
            catch (System.Runtime.InteropServices.InvalidComObjectException) { }

            string tableBodyPreview = null;
            try
            {
                var bp = row["http://schemas.microsoft.com/mapi/proptag/0x1000001F"] as string;
                if (!string.IsNullOrEmpty(bp)) tableBodyPreview = SnippetOf(bp);
            }
            catch { }

            var capturedEntryId = entryId;
            var capturedPreview = tableBodyPreview;
            var application = _application;
            Func<string> snippetFactory = capturedPreview != null
                ? (Func<string>)(() => capturedPreview)
                : () =>
                {
                    if (string.IsNullOrEmpty(capturedEntryId)) return "";
                    Outlook.MailItem item = null;
                    try
                    {
                        item = application.Session.GetItemFromID(capturedEntryId) as Outlook.MailItem;
                        if (item == null) return "";
                        return SnippetOf(item.Body);
                    }
                    catch (COMException) { return ""; }
                    catch (System.Collections.Generic.KeyNotFoundException) { return ""; }
                    finally
                    {
                        if (item != null && Marshal.IsComObject(item))
                        {
                            try { Marshal.ReleaseComObject(item); } catch { }
                        }
                    }
                };

            return new MessageProjectionInput
            {
                Id = id,
                Subject = subject,
                From = from,
                To = SplitAddresses(to),
                ReceivedAt = receivedAt,
                HasAttachments = hasAttachments,
                FolderName = folderName,
                FolderDefaultItemTypeIsMail = folderIsMail,
                InlineSnippet = capturedPreview,
                SnippetFactory = snippetFactory,
            };
        }

        // The newest received time of a folder's items that match the filter: one row read. Null when none
        // matches or the search leaves the folder out; MaxValue when Outlook cannot say, so it is searched.
        private DateTimeOffset? NewestReceived(Outlook.MAPIFolder folder, string filter)
        {
            if (folder == null) return null;
            Outlook.Table table = null;
            Outlook.Row row = null;
            try
            {
                string name = "";
                bool isMail = true;
                try { name = folder.Name ?? ""; } catch (COMException) { }
                try { isMail = folder.DefaultItemType == Outlook.OlItemType.olMailItem; } catch (COMException) { }
                if (_classifier.IsSystemFolder(name, isMail)) return null;
                table = folder.GetTable(filter ?? "", Outlook.OlTableContents.olUserItems);
                table.Columns.RemoveAll();
                table.Columns.Add("ReceivedTime");
                table.Sort("ReceivedTime", Outlook.OlSortOrder.olDescending);
                if (table.EndOfTable) return null;
                row = table.GetNextRow();
                return row?["ReceivedTime"] is DateTime received ? ToOffset(received) : DateTimeOffset.MaxValue;
            }
            catch (COMException) { return DateTimeOffset.MaxValue; }
            finally
            {
                if (row != null && Marshal.IsComObject(row)) { try { Marshal.ReleaseComObject(row); } catch { } }
                if (table != null && Marshal.IsComObject(table)) { try { Marshal.ReleaseComObject(table); } catch { } }
            }
        }

        private Outlook.MAPIFolder ResolveCurrentFolder()
        {
            try
            {
                var folder = GetLiveExplorer()?.CurrentFolder as Outlook.MAPIFolder;
                if (folder != null) return folder;
            }
            catch (COMException) { }

            try { return _application.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox); }
            catch (COMException) { return null; }
        }

        private IReadOnlyList<Outlook.MAPIFolder> ResolveSearchFolders(SearchMessagesArgs args, bool allMail, CancellationToken ct)
        {
            var started = DateTimeOffset.UtcNow;
            var folders = new List<Outlook.MAPIFolder>();
            var folderLimit = SearchFallbackBudget.MaxFoldersForSearch(args, allMail);
            if (!string.IsNullOrEmpty(args?.FolderId))
            {
                var folder = ResolveFolder(args.FolderId);
                if (folder != null) folders.Add(folder);
                return folders;
            }

            if (!allMail)
            {
                var folder = ResolveCurrentFolder();
                if (folder != null) folders.Add(folder);
                return folders;
            }

            if (folderLimit < SearchFallbackBudget.MaxSearchFolders)
            {
                try
                {
                    JameelCopilot.Diagnostics.TraceLog.Write(
                        "ResolveSearchFolders broad_all_mail_folder_cap cap=" + folderLimit
                        + " max_results=" + args.MaxResults,
                        "LiveOutlookSurface");
                }
                catch { }
            }

            if (_cachedAllMailFolders != null && (DateTime.UtcNow - _cachedAllMailFoldersUtc).TotalMinutes < 2)
            {
                return _cachedAllMailFolders.Count <= folderLimit
                    ? (IReadOnlyList<Outlook.MAPIFolder>)_cachedAllMailFolders
                    : _cachedAllMailFolders.Take(folderLimit).ToList();
            }

            try
            {
                foreach (Outlook.Store store in _application.Session.Stores)
                {
                    WalkMailFolders(store.GetRootFolder(), folders, depth: 0, folderLimit, ct);
                    if (folders.Count >= folderLimit) break;
                }
            }
            catch (COMException) { }
            if (folders.Count > 0 && folderLimit >= SearchFallbackBudget.MaxListFolders)
            {
                _cachedAllMailFolders = folders;
                _cachedAllMailFoldersUtc = DateTime.UtcNow;
            }
            var elapsedMs = (long)(DateTimeOffset.UtcNow - started).TotalMilliseconds;
            try { JameelCopilot.Diagnostics.TraceLog.Write("ResolveSearchFolders elapsed_ms=" + elapsedMs + " folders=" + folders.Count + " cap=" + folderLimit, "LiveOutlookSurface"); } catch { }
            return folders;
        }

        private void WalkMailFolders(Outlook.MAPIFolder folder, List<Outlook.MAPIFolder> results, int depth, int folderLimit, CancellationToken ct)
        {
            if (folder == null || depth > MaxFolderDepth) return;
            ct.ThrowIfCancellationRequested();
            var name = SafeFolderName(folder);
            bool isMailFolder = false;
            try { isMailFolder = folder.DefaultItemType == Outlook.OlItemType.olMailItem; }
            catch (COMException) { }
            if (!_classifier.IsSystemFolder(name, isMailFolder))
            {
                if (isMailFolder) results.Add(folder);
            }

            if (results.Count >= folderLimit) return;

            try
            {
                int childIndex = 0;
                foreach (Outlook.MAPIFolder child in folder.Folders)
                {
                    WalkMailFolders(child, results, depth + 1, folderLimit, ct);
                    // Yield every few children to keep the UI responsive
                    // during deep folder trees.
                    if ((++childIndex % 5) == 0) YieldUi(ct);
                    if (results.Count >= folderLimit) break;
                }
            }
            catch (COMException) { }
        }

        // DASL property name constants. Property names in @SQL= filter
        // expressions MUST be wrapped in double quotes for folder.GetTable()
        // (which is what Phase 3b's iterative fallback uses); Items.Restrict
        // is forgiving and accepts unquoted names. Without the quotes,
        // GetTable silently returns 0 rows. Microsoft DASL spec:
        // https://learn.microsoft.com/en-us/office/vba/outlook/concepts/forms/refer-to-properties-by-namespace
        private const string PropSubject     = "\"urn:schemas:httpmail:subject\"";
        private const string PropBody        = "\"urn:schemas:httpmail:textdescription\"";
        // urn:schemas:httpmail:from is the RFC 822 From header value as
        // Outlook resolves it - typically "Display Name" <smtp@domain> or
        // just smtp@domain. This is the property the model means when it
        // says "from X". 'fromname' (which we used previously) is NOT a
        // real DASL URN; folder.GetTable's strict parser silently treated
        // it as FALSE, killing every from= search.
        private const string PropFrom        = "\"urn:schemas:httpmail:from\"";
        private const string PropFromEmail   = "\"urn:schemas:httpmail:fromemail\"";
        // PR_SENDER_SMTP_ADDRESS (0x5D01) PT_UNICODE_STRING (0x001F) ->
        // always-SMTP form of the sender, when set. Not populated for many
        // Exchange-routed messages. Backstop only.
        private const string PropFromSmtp    = "\"http://schemas.microsoft.com/mapi/proptag/0x5D01001F\"";
        private const string PropDisplayTo   = "\"urn:schemas:httpmail:displayto\"";
        // NOTE: we deliberately do NOT include PR_TRANSPORT_MESSAGE_HEADERS
        // (proptag 0x007D001F) in any routine filter. It is a multi-KB raw
        // RFC 822 header blob, server-NOT-indexed, and LIKE'ing against it
        // forces a full per-message read across every folder. On a large
        // mailbox this freezes Outlook for 10+ minutes and trips the
        // "trouble connecting to server" cascade. The 'from' URN above
        // already contains the resolved SMTP segment for typical received
        // mail, so the headers blob is redundant on the hot path.
        private const string PropHasAttach   = "\"urn:schemas:httpmail:hasattachment\"";
        private const string PropRead        = "\"urn:schemas:httpmail:read\"";
        private const string PropReceivedAt  = "\"urn:schemas:httpmail:datereceived\"";
        private const string PropFlagStatus  = "\"http://schemas.microsoft.com/mapi/proptag/0x10900003\"";
        private const string PropImportance  = "\"http://schemas.microsoft.com/mapi/proptag/0x00170003\"";

        internal static string BuildRestrictFilter(SearchMessagesArgs args)
        {
            if (args == null) return null;
            var clauses = new List<string>();

            if (!string.IsNullOrEmpty(args.Query))
            {
                var q = Escape(args.Query);
                clauses.Add("(" + PropSubject + " LIKE '%" + q + "%' OR " +
                            PropBody + " LIKE '%" + q + "%')");
            }
            if (!string.IsNullOrEmpty(args.From))
            {
                var v = Escape(args.From);
                clauses.Add("(" + PropFrom + " LIKE '%" + v + "%' OR " +
                            PropFromEmail + " LIKE '%" + v + "%' OR " +
                            PropFromSmtp + " LIKE '%" + v + "%')");
            }
            if (!string.IsNullOrEmpty(args.To))
            {
                clauses.Add(PropDisplayTo + " LIKE '%" + Escape(args.To) + "%'");
            }
            if (!string.IsNullOrEmpty(args.SubjectContains))
            {
                clauses.Add(PropSubject + " LIKE '%" + Escape(args.SubjectContains) + "%'");
            }
            if (!string.IsNullOrEmpty(args.BodyContains))
            {
                clauses.Add(PropBody + " LIKE '%" + Escape(args.BodyContains) + "%'");
            }
            var attachmentFilter = (args.AttachmentFilter ?? "any").Trim().ToLowerInvariant();
            if (attachmentFilter == "with" || args.HasAttachment == true)
            {
                clauses.Add(PropHasAttach + " = 1");
            }
            else if (attachmentFilter == "without")
            {
                clauses.Add(PropHasAttach + " = 0");
            }

            var readStatus = (args.ReadStatus ?? "any").Trim().ToLowerInvariant();
            if (readStatus == "unread" || args.IsUnread == true)
            {
                clauses.Add(PropRead + " = 0");
            }
            else if (readStatus == "read")
            {
                clauses.Add(PropRead + " = 1");
            }

            var flagStatus = (args.FlagStatus ?? "any").Trim().ToLowerInvariant();
            if (flagStatus == "flagged" || args.IsFlagged == true)
            {
                clauses.Add(PropFlagStatus + " = 2");
            }
            else if (flagStatus == "unflagged")
            {
                clauses.Add(PropFlagStatus + " <> 2");
            }

            var importanceFilter = (args.ImportanceFilter ?? "any").Trim().ToLowerInvariant();
            if (importanceFilter == "any" && !string.IsNullOrEmpty(args.Importance))
            {
                importanceFilter = args.Importance.Trim().ToLowerInvariant();
            }
            if (importanceFilter == "low" || importanceFilter == "normal" || importanceFilter == "high")
            {
                // PR_IMPORTANCE (0x0017) PT_LONG => 0x00170003. 0=low, 1=normal, 2=high.
                var val = importanceFilter == "low" ? "0" : importanceFilter == "normal" ? "1" : "2";
                clauses.Add(PropImportance + " = " + val);
            }
            if (args.DateFrom.HasValue)
            {
                // Outlook Table DASL ignores ISO-8601 T literals; US UTC date
                // literals are live-verified with folder.GetTable.
                clauses.Add(PropReceivedAt + " >= '" +
                    args.DateFrom.Value.UtcDateTime.ToString("M/d/yyyy h:mm:ss tt", CultureInfo.InvariantCulture) + "'");
            }
            if (args.DateTo.HasValue)
            {
                clauses.Add(PropReceivedAt + " <= '" +
                    args.DateTo.Value.UtcDateTime.ToString("M/d/yyyy h:mm:ss tt", CultureInfo.InvariantCulture) + "'");
            }

            if (clauses.Count == 0) return null;
            return "@SQL=" + string.Join(" AND ", clauses);
        }

        internal static string BuildIndexedPhraseFilter(SearchMessagesArgs args)
        {
            var baseFilter = BuildRestrictFilter(args);
            if (string.IsNullOrEmpty(baseFilter)) return baseFilter;
            var result = baseFilter;
            if (!string.IsNullOrEmpty(args?.Query))
            {
                var q = Escape(args.Query);
                result = result.Replace(
                    PropSubject + " LIKE '%" + q + "%' OR " + PropBody + " LIKE '%" + q + "%'",
                    PropSubject + " ci_phrasematch '" + q + "' OR " + PropBody + " ci_phrasematch '" + q + "'");
            }
            if (!string.IsNullOrEmpty(args?.BodyContains))
            {
                var b = Escape(args.BodyContains);
                result = result.Replace(
                    PropBody + " LIKE '%" + b + "%'",
                    PropBody + " ci_phrasematch '" + b + "'");
            }
            return result;
        }
    }
}
