using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Threading;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace JameelCopilot.Services.Tools
{
    // People and rooms: name checks, the room list, and the owner's place in the organization.
    public sealed partial class LiveOutlookSurface
    {
        // ---------- helpers ----------

        // -- people and rooms --------------------------------------------------

        /// <summary>
        /// Each name as Outlook's own name check resolves it. A name with no
        /// match, or with several, comes back without an address: Outlook
        /// gives no list to choose from here.
        /// </summary>
        public IReadOnlyList<PersonMatch> ResolvePeople(IReadOnlyList<string> names)
        {
            var result = new List<PersonMatch>();
            foreach (var rawName in names ?? new string[0])
            {
                var query = (rawName ?? "").Trim();
                if (query.Length == 0)
                {
                    result.Add(new PersonMatch { Query = rawName });
                    continue;
                }
                PersonMatch cached = null;
                lock (_cacheSync)
                {
                    _personCache.TryGetValue(query, out cached);
                }
                if (cached != null)
                {
                    result.Add(new PersonMatch
                    {
                        Query = rawName,
                        Name = cached.Name,
                        Email = cached.Email,
                        JobTitle = cached.JobTitle,
                        Department = cached.Department,
                    });
                    continue;
                }

                // Resolve ONE person per UI-thread post so Outlook never stalls across a batch of names.
                var match = Run(() =>
                {
                    var m = new PersonMatch { Query = rawName };
                    try
                    {
                        var recipient = _application.Session.CreateRecipient(query);
                        if (recipient.Resolve())
                        {
                            var entry = recipient.AddressEntry;
                            m.Name = entry?.Name ?? recipient.Name ?? "";
                            m.Email = TryGetSmtp(entry) ?? CleanAddress(recipient.Address);
                            try
                            {
                                var exUser = entry?.GetExchangeUser();
                                if (exUser != null)
                                {
                                    m.JobTitle = CleanJobTitle(exUser.JobTitle);
                                    m.Department = (exUser.Department ?? "").Trim();
                                }
                            }
                            catch (COMException) { }
                        }
                    }
                    catch (COMException) { /* not found */ }
                    return m;
                });
                if (!string.IsNullOrEmpty(match.Email))
                {
                    lock (_cacheSync)
                    {
                        _personCache[query] = match;
                        if (!string.IsNullOrEmpty(match.Name)) _personCache[match.Name] = match;
                        _personCache[match.Email] = match;
                    }
                }
                result.Add(match);
            }
            return result;
        }

        /// <summary>
        /// The rooms of the address book's room list ("All Rooms" in Exchange)
        /// and whether each is free for the time. Falls back to resolving the
        /// company's known meeting rooms through Outlook when the address list
        /// cannot be enumerated.
        /// </summary>
        public IReadOnlyList<RoomInfo> FindRooms(DateTime start, DateTime end, string nameContains, int max)
        {
            // Step 1: discover room names & SMTP addresses once per process.
            if (_cachedRoomIdentities == null) _cachedRoomIdentities = _processRoomIdentities;
            if (_cachedRoomIdentities == null)
            {
                _cachedRoomIdentities = Run(() =>
                {
                    var discovered = new List<Tuple<string, string>>();
                    Outlook.AddressList rooms = null;
                    try
                    {
                        foreach (Outlook.AddressList list in _application.Session.AddressLists)
                        {
                            string listName;
                            try { listName = list.Name ?? ""; } catch (COMException) { continue; }
                            if (string.Equals(listName, "All Rooms", StringComparison.OrdinalIgnoreCase)) { rooms = list; break; }
                            if (rooms == null && IsRoomListName(listName)) rooms = list;
                        }
                    }
                    catch (COMException) { }

                    if (rooms != null)
                    {
                        int looked = 0;
                        try
                        {
                            foreach (Outlook.AddressEntry entry in rooms.AddressEntries)
                            {
                                if (++looked > 120) break;
                                string name;
                                try { name = entry.Name ?? ""; } catch (COMException) { continue; }
                                if (IsExcludedRoom(name)) continue;
                                string smtp = "";
                                try { smtp = CleanAddress(entry.Address) ?? ""; } catch (COMException) { }
                                discovered.Add(Tuple.Create(name, smtp));
                            }
                        }
                        catch (COMException) { }
                    }

                    if (discovered.Count == 0)
                    {
                        foreach (var known in KnownRoomNames)
                        {
                            try
                            {
                                var recipient = _application.Session.CreateRecipient(known);
                                if (!recipient.Resolve()) continue;
                                var entry = recipient.AddressEntry;
                                var name = entry?.Name ?? recipient.Name ?? known;
                                if (IsExcludedRoom(name)) continue;
                                discovered.Add(Tuple.Create(name, TryGetSmtp(entry) ?? CleanAddress(recipient.Address) ?? ""));
                            }
                            catch (COMException) { }
                        }
                    }
                    return discovered.Count > 0 || rooms != null ? discovered : null;
                });
                _processRoomIdentities = _cachedRoomIdentities;
            }

            if (_cachedRoomIdentities == null) return null;

            // Step 2: check free/busy ONE room per UI-thread post, reusing the 30-day grid returned by Exchange!
            var found = new List<RoomInfo>();
            var nowUtc = DateTime.UtcNow;
            foreach (var room in _cachedRoomIdentities)
            {
                if (found.Count >= max) break;
                var roomName = room.Item1;
                var roomEmail = room.Item2;
                if (!string.IsNullOrEmpty(nameContains) && roomName.IndexOf(nameContains, StringComparison.OrdinalIgnoreCase) < 0) continue;

                var lookupKey = !string.IsNullOrEmpty(roomEmail) ? roomEmail : roomName;
                var grid = GetCachedOrFetchRoomGrid(lookupKey, start.Date, nowUtc, out var gridBase);
                found.Add(new RoomInfo { Name = roomName, Email = roomEmail, Free = MeetingTimes.IsFree(grid, gridBase, start, end) });
            }
            return found;
        }

        private static readonly string[] KnownRoomNames =
        {
            "Room Crown HO1 FF Wing4",
            "Room Supra HO1 FF Wing4",
            "Room Lexus HO2 FF Wing4",
            "Room Avalon HO2 FF Wing3",
            "Room Camry HO2 FF Wing4",
            "Room Corolla HO2 FF Wing4",
            "Room Fortuner HO2 GF Wing2",
            "Room Prado HO2 GF Wing2",
            "Room Highlander HO2 GF Wing1",
            "Room Yaris HO2 FF Wing3",
            "Room HO2 Teleconference",
        };

        internal static bool IsExcludedRoom(string name)
        {
            var n = name ?? "";
            return n.IndexOf("Test Room", StringComparison.OrdinalIgnoreCase) >= 0
                || n.IndexOf("ACCL", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        // An address list of rooms under another name: "Rooms", "Meeting rooms", or the Arabic for rooms and halls.
        internal static bool IsRoomListName(string name)
        {
            var n = name ?? "";
            return n.IndexOf("room", StringComparison.OrdinalIgnoreCase) >= 0 || n.Contains("\u063A\u0631\u0641") || n.Contains("\u0642\u0627\u0639\u0627\u062A");
        }

        public OrgContextInfo GetOrgContext()
        {
            if (_cachedOrg != null) return _cachedOrg;
            if (_processOrgLoaded) return _cachedOrg = _processCachedOrg;
            // A lookup that failed (Exchange offline, say) is tried again after a while, not given up for the process.
            if (DateTime.UtcNow < _processOrgRetryUtc) return null;
            _cachedOrg = Run(() =>
            {
                try
                {
                    var currentEntry = _application.Session.CurrentUser?.AddressEntry;
                    var me = currentEntry?.GetExchangeUser();
                    if (me == null) return null;

                    var mePerson = ToOrgPerson(me);
                    Outlook.ExchangeUser mgr = null;
                    try { mgr = me.GetExchangeUserManager(); } catch (COMException) { }
                    var mgrPerson = mgr != null ? ToOrgPerson(mgr) : null;
                    YieldUi(CancellationToken.None);

                    var reports = new List<OrgPerson>();
                    try
                    {
                        var drList = me.GetDirectReports();
                        if (drList != null)
                        {
                            int idx = 0;
                            foreach (Outlook.AddressEntry entry in drList)
                            {
                                if (reports.Count >= 30) break;
                                var p = ToRealEmployee(entry);
                                if (p != null) reports.Add(p);
                                if ((++idx % 4) == 0) YieldUi(CancellationToken.None);
                            }
                        }
                    }
                    catch (COMException) { }

                    var peers = new List<OrgPerson>();
                    try
                    {
                        var peerList = mgr?.GetDirectReports();
                        if (peerList != null)
                        {
                            int idx = 0;
                            foreach (Outlook.AddressEntry entry in peerList)
                            {
                                if (peers.Count >= 25) break;
                                var p = ToRealEmployee(entry);
                                if (p != null && !string.Equals(p.Email, mePerson.Email, StringComparison.OrdinalIgnoreCase))
                                {
                                    peers.Add(p);
                                }
                                if ((++idx % 4) == 0) YieldUi(CancellationToken.None);
                            }
                        }
                    }
                    catch (COMException) { }

                    var isTechGroup = IsTechDivision(mePerson, mgrPerson, false);
                    if (!isTechGroup)
                    {
                        try
                        {
                            var groups = me.GetMemberOfList();
                            if (groups != null)
                            {
                                foreach (Outlook.AddressEntry g in groups)
                                {
                                    string gName = "";
                                    try { gName = g.Name ?? ""; } catch (COMException) { }
                                    if (string.Equals(gName, "IT", StringComparison.OrdinalIgnoreCase)
                                        || gName.IndexOf("ALJUF IT", StringComparison.OrdinalIgnoreCase) >= 0)
                                    {
                                        isTechGroup = true;
                                        break;
                                    }
                                }
                            }
                        }
                        catch (COMException) { }
                    }

                    var building = InferPreferredBuilding(mePerson, mgrPerson, isTechGroup);
                    return new OrgContextInfo
                    {
                        User = mePerson,
                        Manager = mgrPerson,
                        DirectReports = reports,
                        Peers = peers,
                        PreferredBuilding = building,
                    };
                }
                catch (COMException) { return null; }
            });
            if (_cachedOrg == null)
            {
                _processOrgRetryUtc = DateTime.UtcNow.AddMinutes(5);
                return null;
            }
            _processCachedOrg = _cachedOrg;
            _processOrgLoaded = true;
            return _cachedOrg;
        }

        internal static string CleanJobTitle(string raw)
        {
            var t = (raw ?? "").Trim();
            while (t.StartsWith("Alj.", StringComparison.OrdinalIgnoreCase))
            {
                t = t.Substring(4).TrimStart();
            }
            return t;
        }

        private static OrgPerson ToOrgPerson(Outlook.ExchangeUser u)
        {
            if (u == null) return null;
            string name = "", email = "", title = "", dept = "";
            try { name = u.Name ?? ""; } catch (COMException) { }
            try { email = u.PrimarySmtpAddress ?? ""; } catch (COMException) { }
            try { title = CleanJobTitle(u.JobTitle); } catch (COMException) { }
            try { dept = (u.Department ?? "").Trim(); } catch (COMException) { }
            return new OrgPerson { Name = name, Email = email, JobTitle = title, Department = dept };
        }

        private static OrgPerson ToRealEmployee(Outlook.AddressEntry entry)
        {
            if (entry == null) return null;
            try
            {
                var u = entry.GetExchangeUser();
                if (u == null) return null;
                var p = ToOrgPerson(u);
                if (string.IsNullOrEmpty(p.Email)) return null;
                if (string.IsNullOrEmpty(p.JobTitle) && string.IsNullOrEmpty(p.Department)) return null;
                if (p.Name.EndsWith(" admin", StringComparison.OrdinalIgnoreCase)) return null;
                return p;
            }
            catch (COMException) { return null; }
        }

        private string InferPreferredBuilding(OrgPerson me, OrgPerson manager, bool isTechGroup)
        {
            if (IsTechDivision(me, manager, isTechGroup)) return "HO1";
            try
            {
                var cal = _application.Session.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderCalendar);
                var from = DateTime.Today.AddDays(-45);
                var items = cal.Items.Restrict("@SQL=\"urn:schemas:calendar:dtstart\" >= '" +
                    from.ToString("M/d/yyyy h:mm:ss tt", CultureInfo.InvariantCulture) + "'");
                int ho1 = 0, ho2 = 0, scanned = 0;
                foreach (var item in items)
                {
                    if (++scanned > 40) break;
                    if (!(item is Outlook.AppointmentItem a)) continue;
                    var loc = a.Location ?? "";
                    if (loc.IndexOf("HO1", StringComparison.OrdinalIgnoreCase) >= 0) ho1++;
                    else if (loc.IndexOf("HO2", StringComparison.OrdinalIgnoreCase) >= 0) ho2++;
                }
                if (ho1 > ho2) return "HO1";
                if (ho2 > ho1) return "HO2";
            }
            catch (COMException) { }
            return "";
        }

        internal static bool IsTechDivision(OrgPerson me, OrgPerson manager, bool isTechGroup)
        {
            if (isTechGroup) return true;
            var dept = me?.Department ?? "";
            if (dept == "72901") return true;
            var combined = ((me?.JobTitle ?? "") + " " + (manager?.JobTitle ?? "")).ToLowerInvariant();
            // "it" as a word: "credit analyst" and "audit officer" hold the letters, not the department.
            return System.Text.RegularExpressions.Regex.IsMatch(combined, @"(^|[^a-z])it([^a-z]|$)")
                || combined.Contains("information technology") || combined.Contains("technology")
                || combined.Contains("data ") || combined.Contains("pmo") || combined.Contains("project management");
        }

        private string GetCachedOrFetchRoomGrid(string lookupKey, DateTime requestedDate, DateTime nowUtc, out DateTime gridBase)
        {
            lock (_cacheSync)
            {
                // Exchange FreeBusy returns ~30 days (1,440 30-min chars) in one call: reuse any cached grid covering requestedDate!
                foreach (var kvp in _roomGridCache)
                {
                    if (!kvp.Key.StartsWith(lookupKey + "|", StringComparison.OrdinalIgnoreCase)) continue;
                    if ((nowUtc - kvp.Value.Item1).TotalMinutes >= 5 || string.IsNullOrEmpty(kvp.Value.Item2)) continue;
                    var datePart = kvp.Key.Substring(lookupKey.Length + 1);
                    if (DateTime.TryParseExact(datePart, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var cachedBase))
                    {
                        var spanDays = (requestedDate.Date - cachedBase.Date).TotalDays;
                        if (spanDays >= 0 && (spanDays + 1) * 48 <= kvp.Value.Item2.Length)
                        {
                            gridBase = cachedBase.Date;
                            return kvp.Value.Item2;
                        }
                    }
                }
            }

            // The grid starts today; for a past date MeetingTimes.IsFree answers "unknown".
            var baseDay = DateTime.Today;
            if ((requestedDate.Date - baseDay).TotalDays > 25) baseDay = requestedDate.Date;
            var fetched = Run(() =>
            {
                try
                {
                    var r = _application.Session.CreateRecipient(lookupKey);
                    return r.Resolve() ? r.FreeBusy(baseDay, MeetingTimes.SlotMinutes, true) : null;
                }
                catch (COMException) { return null; }
            });
            gridBase = baseDay;
            if (fetched != null)
            {
                var storeKey = lookupKey + "|" + baseDay.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
                lock (_cacheSync) { _roomGridCache[storeKey] = Tuple.Create(nowUtc, fetched); }
            }
            return fetched;
        }
    }
}
