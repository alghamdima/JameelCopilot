# Jameel Copilot structure refactor

Goal: stop the two pane controllers and `LiveOutlookSurface` from growing into
one tangle, without changing what any user sees or what any request sends.

Diagnosis (2026-11-19): the layering is sound (pure parts tested alone, five
surface interfaces, the `*Bridge` pattern). The debt sits in three files:
`LiveOutlookSurface.cs` (2988 lines), `InboxCopilotController.cs` (1475) and
`ChatController.cs` (891), which share about 430 lines of near-copies
(`OpenMeeting` 99 %, `OpenMessage` 100 %, `RunLearnStyleAsync` 97 %,
`RunScript` 83 %).

Every phase: behaviour unchanged, one commit on branch `refactor/structure`
(no push), `.\tools\Build.ps1 -CertThumbprint <thumb> -Test` green, then
`/code-review high` on that commit before the next phase starts.

Baseline (2026-11-19, `main` at 893b996): add-in builds with 0 warnings;
1256 tests passed, 0 failed, 0 skipped.

## Phases

### Phase 1: Dead code (Size: XS)
Verified when: build and all tests green; `LoadFromFile`, `BuildFallbackInput`
and `IsWriteTool` are gone.
- Delete `PrintTemplateRenderer.LoadFromFile` and `LiveOutlookSurface.BuildFallbackInput`
  (no caller in the add-in or the tests).
- Delete `ChatController.WebViewSink.IsWriteTool` (a stub that always returns
  false) and the "Wrote: ..." branch it guards: that line never appears today.
- Delete bare "Phase 3a" labels. Comments that pair a phase label with a
  real why (about 14, e.g. "CRITICAL perf path. The Phase 3b version...")
  stay as they are: rewording them is churn for little gain.
- Files: `Services/Export/PrintTemplateRenderer.cs`, `Services/Tools/LiveOutlookSurface.cs`,
  `TaskPane/Chat/ChatController.cs`, others the grep finds.
- Blocked by: none.

### Phase 2: One place for the meeting and email windows (Size: M)
Verified when: build and all tests green; neither controller holds
`_meetings` as a dictionary, `OpenMeeting` or `OpenMessage`.

#### Step 2.1: Room choice as a pure method (Size: S)
- `MeetingProposal.WithRoomFor(int slot, int roomIndex)` returns the proposal
  `OpenMeeting` builds today (room busy at that slot -> first slot-free room,
  else "Microsoft Teams Meeting").
- Characterization tests in `CalendarToolsTests`: no room index; room free;
  room busy with a free alternative; room busy with none.
- Files: `Services/Tools/CalendarTools.cs`, `Tests/Services/Tools/CalendarToolsTests.cs`.
- Blocked by: Phase 1.

#### Step 2.2: `MeetingsBridge` (Size: M)
- New `TaskPane/Chat/MeetingsBridge.cs`, shaped like `RulesBridge`:
  `Offered(callId, toolName, ok, resultJson)` keeps proposals from
  `jc_propose_meeting`; `Handle(type, payload)` takes `meeting_open` and
  `open_message`. Same audit-row texts, same trace lines.
- Both controllers: drop `_meetings`, `OpenMeeting`, `OpenMessage` and the two
  `case`s; call `_meetings.Handle(...)` next to `_rules.Handle(...)` and
  `_meetings.Offered(...)` next to `_rules.Offered(...)`.
- Guards move with the code and keep their meaning: `CalendarToolsTests`
  (`_meetings.TryGetValue(callId, out var proposal)`, `MeetingProposal.FromResult(resultJson)`)
  and `OnePaneTests` (`_surface.OpenMessage(id)`, `case "open_message":`) read
  `MeetingsBridge.cs`, and also assert that each controller calls the bridge.
- Bridge tests: an unknown call id opens nothing; a page cannot name a proposal
  the host did not keep.
- Files: the two controllers, `MeetingsBridge.cs`, `JameelCopilot.csproj`,
  `CalendarToolsTests.cs`, `OnePaneTests.cs`, a new `MeetingsBridgeTests.cs`.
- Blocked by: 2.1.

### Phase 3: `StyleBridge` for "learn my style" (Size: S)
Verified when: build and all tests green; `RunLearnStyleAsync` exists once.
- New `TaskPane/Chat/StyleBridge.cs`: `Handle("learn_style")`, with the
  surface, chat service, tool host, temperature and a `busy` function (as
  `ChatsBridge` takes one). Texts unchanged.
- Files: the two controllers, `StyleBridge.cs`, `JameelCopilot.csproj`, a test.
- Blocked by: Phase 2.

### Phase 4: One `RunScript` (Size: S)
Verified when: build, all tests and `WebView2LockDownTests` green.
- One implementation of "run this script on the WebView2, on the UI thread"
  (marshal first, then touch the control); both controllers call it.
- Files: the two controllers, a new `TaskPane/Chat/WebViewScripts.cs`, `JameelCopilot.csproj`.
- Blocked by: Phase 3.

### Phase 5: Chip texts defined once (Size: XS)
Verified when: build and all tests green; no chip prompt literal appears in
`InboxCopilotController.cs`.
- `QuickActionChip` exposes the prompt texts as constants; the controller's
  `StartsWith(...)` checks and the attachment chip use them.
- Files: `QuickActionChip.cs`, `InboxCopilotController.cs`.
- Blocked by: Phase 1.

### Phase 6: `LiveOutlookSurface` in partial files by concern (Size: M, mechanical)
Verified when: build and all tests green; the main file is under ~900 lines;
the guards read every part.
- Moves only, no edits to method bodies. `LiveOutlookSurface.cs` keeps the
  fields, constructor, compose state, the guarded run
  `OpenMessage ... OpenMeetingRequest -> GetOwner -> OpenReplyWithText -> ListFolders`,
  the four writes, `CreateRule -> Run<T>`, and the small shared helpers.
- `LiveOutlookSurface.Search.cs`: search, count, aggregate, restrict filter,
  folder walking.
- `LiveOutlookSurface.Read.cs`: read message(s), message detail, attachments,
  current selection, recent threads.
- `LiveOutlookSurface.Export.cs`: Excel, PDF, print template, file helpers.
- `LiveOutlookSurface.People.cs`: resolve people, rooms, org context, their caches.
- `LiveOutlookSurface.Calendar.cs`: free/busy cache, Teams link scheduling.
- Guard: `OnePaneTests` "no `.Send(` in the surface" reads all
  `LiveOutlookSurface*.cs`, not only the main file.
- Files: the six files, `JameelCopilot.csproj`, `OnePaneTests.cs`, `CLAUDE.md`.
- Blocked by: Phase 1.

### Phase 7: Docs (Size: XS)
- `CLAUDE.md` Architecture and Key Patterns name the new bridges and the
  surface's parts; README only if it names moved files.
- Blocked by: Phases 2-6.

## Decision log
| Decision | Chosen option | Why |
| --- | --- | --- |
| Split `LiveOutlookSurface` | `partial` files (see ADR below) | No API change, no constructor change, moves only |
| Shared controller code | `*Bridge` classes like `RulesBridge` | The pattern the repo already uses and tests |
| Phase 2 bridge name and seam | `WindowsBridge` over a new `IWindowSurface` (meeting request + email); room choice is a private method tested through `Handle("meeting_open")` | It opens both kinds of window, so "Meetings" was too narrow; testing at the bridge's interface covers the room choice without a new public method on `MeetingProposal` |
| `WebViewSink`, `InitializeAsync`, `ShowFallback` | Left per pane | 70-80 % alike but differ on purpose; a base class would need hooks for each difference |
| Tidy, Todos, Day cards | Left in the Inbox controller | Tied to turn state; a bridge would need a wide set of delegates |
| `chat.js` | Not split now | No JS test runner; splitting touches `index.html`, the csproj and the lock-down tests |
| "Wrote: ..." audit row | Delete the dead stub | `IsWriteTool` always returns false; neither pane shows it (owner, 2026-11-19) |
| Guards that read the controllers | Move to the bridge file, plus "each controller calls the bridge" | Same guarantee, new place (owner, 2026-11-19) |
| Review | `/code-review high` per phase commit | Owner, 2026-11-19 |
| Phase 4 `Debug.WriteLine` | Dropped; the `TraceLog` line stays | Invisible to users; the trace log is the record |

### ADR-1: How to split `LiveOutlookSurface`
Status: Proposed. Date: 2026-11-19.

Context: one class of 2988 lines implements five interfaces over Outlook COM.
Source guards cut it by method names and check the whole file for `.Send(`.

Options:
- A, `partial` class in six files. Complexity low; no caller changes; guards
  keep working once the whole-file check reads every part. Con: still one
  class with shared fields.
- B, separate classes per interface (search, people, export...) sharing the
  marshaller and id resolver. Real separation. Con: changes construction in
  `ThisAddIn`, `AITaskPane` and `InboxCopilotPane`, shared private helpers
  must become a shared type, larger diff, more risk.

Decision: A now (owner, 2026-11-19). B stays open if one part keeps growing.

## Not yet specified
- Nothing open.

## Follow-ups (outside this refactor)
- "Wrote: ..." audit row: the stub's reason (no tool name) was stale; the
  sink keeps names in `_names`, so `Config.AllWriteTools.Contains(name)` would
  turn it on in both panes. A behaviour change: owner's call, own commit and test.
- Race (found in Phase 2 review, existed before): `WindowsBridge.Offered` and
  `RulesBridge.Offered` write their dictionary on a thread-pool thread (after
  `ConfigureAwait(false)` in `CustomApiChatService`) while `Handle` reads it from
  the page's message. Fix once in both bridges: a lock.
- `CustomApiChatService` marks a tool call failed when its output contains
  `"error"` anywhere (line 426), so a meeting whose subject is "error" opens no
  window. Check the top-level `error` property instead.
- A busy room is swapped for a free one, or for Teams, without telling the
  user (`WindowsBridge.WithRoomFor`). Product decision.
- "Learn my style" (found in Phase 3 review, existed before): an answer cut at
  the length limit is drafted with the `ApiErrors.CutAtLimit` text in the note;
  the request is not marked as a running turn, so a chat turn can overlap it;
  it runs with `CancellationToken.None`, so Stop and closing the pane do not
  cancel it; with no surface it says "Finish the active request first."
- Inbox chips known by their text (found in Phase 5 review, existed before):
  a typed message that begins like a chip is taken over by it ("...into
  French" is translated by letter ratio; "Help me schedule a meeting about the
  selected email with Sara" shows a blank setup card). Moving Summarize,
  Translate, Attachment and Prep to `chip_action` ids, as the card chips are,
  removes both. The Schedule chip is already turned into `schedule_setup` by
  label in `PushContextStripAndChips`; the attachment chip is built in the
  controller, not in `QuickActionChip`.
- `StartTurnAsync` (Inbox): `isScheduleChip ? "Schedule a meeting for this
  email."` never runs (the function returned already); the summarize and
  attachment path writes rules into `SystemInstructions` directly, against the
  `SystemPromptBuilder` rule in CLAUDE.md.
- **Trace log holds tool arguments (against CLAUDE.md; found in Phase 6
  review, existed before):** `LiveOutlookSurface.Search.cs` writes the whole
  DASL filter (search terms, sender) and `recipient=args.To` to the trace log.
  Log the filter's length and the recipient's presence instead.
- Older bugs in the surface (Phase 6 review): `CreateDraft` assigns `Body` on
  `Reply()`, dropping the quoted thread; `TryInvokeTeamsRibbonButton` returns
  `invoked || true`, so the three tries never run; `GetOrgContext` caches a
  failed lookup for the whole process; `IsTechDivision` matches "it " inside
  "credit "; a moved occurrence of a recurring meeting is skipped; the all-mail
  fallback stops after two folders; `GetCachedOrFetchRoomGrid` has
  `? DateTime.Today : DateTime.Today`.

## Always / Never
- Always: behaviour unchanged; one phase per commit; guards keep their
  meaning when they move; `CLAUDE.md` rules (COM through the marshaller,
  no address literal, no mail content in the trace log).
- Never: new features, prompt text changes, UI changes, new dependencies,
  changes to the installer, `chat.js` splitting, the Teams UI Automation code's behaviour.

## Progress
| Phase | Status |
| --- | --- |
| 1 Dead code | done: net 59 lines removed; 1256 tests green, 0 warnings |
| 2 WindowsBridge | done: about 150 duplicated lines gone; 1267 tests green (11 new), 0 warnings; mutations in the room choice and the copy caught |
| 3 StyleBridge | done: `RunLearnStyleAsync` once, over a new `IStyleSurface`; 1273 tests green (6 new, it had none), 0 warnings; mutation in the busy check caught |
| 4 One RunScript | done: `WebViewScripts.RunAsync`; 1273 tests green, 0 warnings. No test reaches it (needs Outlook's `Globals.ThisAddIn`): a move, checked by the pane in Outlook |
| 5 Chip texts | done: the five prompt starts are constants in `QuickActionChip`, still matched by `StartsWith`; 1278 tests green (5 new), 0 warnings |
| 6 Surface partials | done: main file 2988 -> 717 lines; Search 975, Read 428, People 419, Export 240, Calendar 238; helpers shared by two parts live in the main file. All 118 members byte-identical (checked by re-splitting); guards on the whole class read every part; 1278 tests green, 0 warnings |
| 7 Docs | done: CLAUDE.md names the new bridges, the bridge pattern, and the surface's parts |
