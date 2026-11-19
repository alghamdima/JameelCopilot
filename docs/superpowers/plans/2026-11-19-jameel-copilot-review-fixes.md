# Jameel Copilot: fixes from the refactor reviews

Branch `fix/review-findings`, from `refactor/structure`. Each fix is its own
commit with a test that fails without it (or, for Outlook-only code, a
manual check added to `Deploy/README.txt`). `.\tools\Build.ps1 -Test` after
each fix; `/code-review high` after each batch.

The findings are listed under "Follow-ups" in
`2026-11-19-jameel-copilot-structure-refactor.md`.

## Batches

### Batch 1: what the service records and reports
1. Trace log: no DASL filter, search terms or recipient
   (`LiveOutlookSurface.Search.cs`, `LiveAdvancedSearchHost.cs`). A guard
   over every add-in file keeps tool arguments out of `TraceLog.Write`.
2. A tool call fails only when its output has a top-level `error` property,
   not when the text "error" appears anywhere (`CustomApiChatService.DispatchAsync`).
3. "Wrote: <summary>" row in both panes after a write tool succeeds
   (`Config.AllWriteTools`), shared through the sinks.

### Batch 2: the bridges
4. `WindowsBridge` and `RulesBridge`: the kept proposals are locked
   (written from the service's thread, read from the page's message).
5. Busy room: the swap stays, and a line in the chat names the room picked
   and the one used (or Teams). Owner, 2026-11-19.
6. Learn my style: runs as a turn (the composer is busy, Stop cancels it,
   closing the pane cancels it); an answer cut at the length limit is not
   offered as a note; with no Outlook surface it says the feature is not
   available, not "finish the active request".

### Batch 3: the Inbox chips
7. Summarize, Translate, Schedule, Prepare for my next meeting and Summarize
   attachment become `chip_action` chips with ids (like the card chips), so
   a typed message is never taken for a chip. Their prompts and shown lines
   live in `QuickActionChip`; the controller's label rewrite and the dead
   `isScheduleChip` branch go.
8. The summarize and attachment instructions move from the controller into
   `Services/EmailSummary.cs` (as `DraftCoaching`, `InboxTidy`), with tests.

### Batch 4: the Outlook surface
9. `CreateDraft` on a reply puts the text above the quoted thread (HTML:
   inserted after `<body>` through `ComposeDocument`), instead of replacing
   the body.
10. Teams link: the decision (wait, click once, stop) is a pure, tested
    function; the click's real result is used; with no window caption
    nothing is clicked; when Outlook took the Teams provider, wait for the
    link before any click.
11. `GetOrgContext`: a failed lookup is retried after 5 minutes instead of
    cached for the whole process.
12. `IsTechDivision`: "it" matches as a word ("Credit Analyst" is not IT).
13. Calendar: moved occurrences of a repeating meeting (its exceptions) are
    listed, and one that started the day before is found.
14. `GetCachedOrFetchRoomGrid`: `? DateTime.Today : DateTime.Today` becomes
    `DateTime.Today` (no behaviour change; `IsFree` already answers
    "unknown" before the grid).

### Batch 5: the all-mail search
15. Early stop made exact: before each remaining folder, read its newest
    message date; skip it only when it cannot beat the results kept.
    Owner, 2026-11-19.

## Always / Never
- Always: CLAUDE.md rules; COM through the marshaller; no mail content in
  the trace log; Outlook-only behaviour gets a manual check in
  `Deploy/README.txt`.
- Never: send, save-and-send or delete anything; new network destinations;
  prompt changes beyond moving the two summarize texts.

## Progress
| Fix | Status |
| --- | --- |
| 1 Trace log | done |
| 2 Tool failure check | done |
| 3 Wrote: line | done |
| 4 Bridge locks | done (guard; a stress test could not show the race) |
| 5 Busy room note | done |
| 6 Learn my style | done: its own cancellation (Dispose), one at a time, not during a chat turn (holding the turn broke Chats and the Inbox context; reverted) |
| 7 Inbox chips by id | done |
| 8 EmailSummary | done |
| 9 Reply draft keeps the thread | done (HTML step tested; Outlook by hand) |
| 10 Teams link | done (decision tested; Outlook by hand) |
| 11 Org lookup retry | done (Outlook only) |
| 12 IT as a word | done |
| 13 Moved occurrences | done (Outlook by hand) |
| 14 Room grid line | done (no behaviour change) |
| 15 Exact search pruning | done (decision tested; speed on a large mailbox by hand) |

## Found while fixing (not yet done)
- Done: every tool's arguments are read as written (`ToolArgs.Parse`, in the
  dispatcher and every tool; Excel types a date cell from the string).
- Tidy's Undo can reverse an email the user changed after the proposal (read
  it in Outlook, then Apply, then Undo marks it unread). Fixing it needs the
  surface to tell "changed" from "was already so" (a third answer for
  MarkAsRead/FlagMessage, or a read of the current state); deferred: COM code
  no test here reaches, for a rare case Undo itself makes visible.
- `GetOrgContext`: a partial failure (the manager or reports lookup throws
  while the user's own entry reads) is still kept for the process; a full
  failure is tried again every 5 minutes on Outlook's UI thread, which can
  wait for the RPC timeout while Exchange is offline. Accepted for now.
- The exact search pruning reads a folder's table twice when it is searched
  (one row for the check, then the folder) and sorts the kept dates per
  folder. Cheap next to COM; a running cut-off would save the sort.
- Speed of the all-mail search without its two early stops (broad newest,
  To:) is unmeasured on a large mailbox: the deployment checklist times it.
- Done: the round-limit answer is the last tool round itself (tool_choice
  "none", agent prompt); the second ask under the rewrite prompt is gone, and
  chip lines are made by `StructuredAnswers.ChipLine` alone.
- Found then: Summarize, Summarize attachment and Learn my style also run with
  `UseTools = false`, so under `core-rewrite.txt` ("You rewrite or draft one
  email ... Return only the email text"). They need a core of their own (the
  structured one, or a "summarize" core); a prompt change, so the owner's call.
- `ComposeDocument.InsertAtTopOfHtml` goes into WordSection1 only when it is
  the first thing after `<body>`; a comment or wrapper before it puts the
  text just outside it. Unknown without Outlook's real reply HTML: the
  compose checks in Deploy/README.txt.
- The calendar opens exceptions whose original date is within a month of the
  period. Letting Outlook expand occurrences (Items.Sort("[Start]") with
  IncludeRecurrences) would replace the day walk and the exception walk, and
  needs the calendar checks run by hand.
