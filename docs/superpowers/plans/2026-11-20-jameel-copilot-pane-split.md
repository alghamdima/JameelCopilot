# Jameel Copilot: the panes, one feature per file

Branch `refactor/pane-split`, from `refactor/inbox-cards`. No push.

From the code-quality review of `main..refactor/inbox-cards` (2026-11-20):
both pane controllers still hold features beside running the pane (hard
rule 1), the turn's gate is written six times (hard rule 3), and both
show the user an exception's own text.

Every phase: `.\tools\Build.ps1 -CertThumbprint <thumb> -Test` green,
its own commit, `/code-review high`, and a code-quality pass (hard rules
file by file, plus a spec pass against this plan) before the next phase.
A split switches every guard that reads the split file to
`RepoFiles.ReadWithParts` in the same commit.

## Phases

### Phase 1: errors the user sees come from ApiErrors (behaviour, Size: XS)
Verified when: build and tests green; no `showError(` in `TaskPane` takes
`ex.Message`; a guard holds it.
- `ApiErrors.Unexpected` (wording: Decision log). Both `StartTurnAsync`
  catches log `TraceLog.Code(ex)` and show it.
- Widened after its review (2026-11-20): every path an error takes to the
  user, not only `showError`: export errors (`ExportBridge` posted
  `ex.Message` as the card's detail), a failed tool's message that the page
  shows for a PDF (the page gets a copy with a fixed message; the model keeps
  its own), the WebView2 fallback label, and the turn's bubble, which a
  failure now ends as failed (the COM branch ended it as a plain answer, the
  generic one not at all). `PdfRenderer`'s trace lines take `TraceLog.Code`.
  All on the host side; `chat.js` is untouched.
- Files: `Services/ApiErrors.cs`, both controllers, `TaskPane/Chat/ExportBridge.cs`,
  a page copy of a tool result, `Services/Export/PdfRenderer.cs`, `LogContentTests`,
  `ApiErrorsTests`.
- Blocked by: none.

### Phase 2: the Inbox controller by feature (moves only, Size: S)
Verified when: build and tests green; members byte-identical (re-split
and compared); each file one feature.
- `InboxCopilotController.Replies.cs`: Reply on a listed email, the reply
  draft card, its buttons (`ReplyToListedAsync`, `RunReplyDraftAsync`,
  `HandleDraftAction`, the kept drafts).
- `InboxCopilotController.Schedule.cs`: the meeting setup card and its
  search (`ShowScheduleSetupCardAsync`, `RunScheduleSearchFromCardAsync`).
- Blocked by: Phase 1.

### Phase 3: the compose controller by feature (moves only, Size: S)
Verified when: as Phase 2; `ComposePromptTests`, `DraftCoachingTests`
and `CustomApiChatServiceTests` read the controller with its parts.
- `ChatController.Review.cs`: Review and Apply selected.
- `ChatController.Drafts.cs`: the chips' drafts, their buttons, Insert,
  and the edits to the email (`RunDraftAsync`, `HandleDraftAction`,
  `MarkDraft`, `InsertAnswer`, `ChangeEmail`, `OnUi`).
- Blocked by: Phase 1.

### Phase 4: one turn gate for both panes (Size: M, if approved)
Verified when: build and tests green; the gate, the token and the
composer's on/off are written once; Stop, Dispose and the busy checks
still reach the running turn.
- A small `PaneTurn` in `TaskPane/Chat/` (in flight, its token, begin
  with the composer off, end with it on), used by every turn of both
  panes; the controllers' `_turnInFlight` and `_activeCts` go.
- Blocked by: Phases 2 and 3.

### Phase 5: docs (Size: XS)
- CLAUDE.md: the controllers' parts, `ApiErrors.Unexpected`, `PaneTurn`.
- Blocked by: Phases 1-4.

## Decision log
| Decision | Chosen option | Why |
| --- | --- | --- |
| How to split a controller | `partial` files by feature | The features share the pane's turn, store and chats; a bridge would take about nine delegates (the cards' precedent) |
| Text for an unexpected error | `ApiErrors.Unexpected` = "Jameel Copilot ran into a problem. Try again."; type and code to the trace log | CLAUDE.md: errors shown come from ApiErrors (owner, 2026-11-20) |
| Split the compose controller too | Yes: Phases 2 and 3 | Same hard-rule-1 break in both panes (owner, 2026-11-20) |
| One turn gate | Yes, Phase 4, last, behaviour unchanged | Six copies of the same steps (owner, 2026-11-20) |
| The composer goes off in its own step, not in TryBegin | `ComposerOffAsync()` where each turn had it | The chat turns show the user line first, cards after: one begin would reorder the page's scripts, and Phase 4 changes no behaviour (2026-11-20) |
| Draft, Review and Reply take the gate after reading Outlook | `TryBegin()` there, returning when another turn began meanwhile | The early check alone let a second click run a second turn whose token the first turn disposed; the gate now holds what the early check promised (found at pickup, 2026-11-20) |
| Summarize / Learn my style under the rewrite prompt | Out of this plan; its own change with Probe-Language | A prompt change needs the real model (owner, 2026-11-20) |

## Not yet specified
- Phase 4: fog until Phases 2-3 land (which fields Stop, Dispose and the
  selection debounce read); researched at its pickup.
- Follow-up, outside this plan (a behaviour change; found in Phase 4's
  review, there before it): a PDF export started while a turn runs gets
  that turn's token. The turn's end disposes it, and the export's
  `ct.Register` then throws on .NET Framework (the user sees "export
  failed"); Stop on the chat also cancels the export. The export wants a
  token of its own.

## Always / Never
- Always: moves are byte-identical; behaviour changes only in Phase 1 (and
  Phase 4 must change none); guards keep their meaning when they move.
- Never: prompt text, the page (`chat.js`), the installer, Outlook COM code.

## Progress
| Phase | Status |
| --- | --- |
| 1 Errors from ApiErrors | done, widened after review: every path to the user, and the log; 1379 green |
| 2 Inbox by feature | done: main 930 -> 679; Replies 160, Schedule 128; 53 members byte-identical; 1379 green |
| 3 Compose by feature | done: main 715 -> 464; Review 98, Drafts 194; 46 members byte-identical; three guards read the parts; 1379 green |
| 4 One turn gate | done: `PaneTurn` (TryBegin, ComposerOffAsync, EndAsync, Stop, Token); six copies, the two flags and four Stop/Dispose/export reads go; scripts keep their order; 1389 green, both new tests fail under a mutant |
| 5 Docs | done: CLAUDE.md names the controllers' parts, PaneTurn, PageToolResult, the fixed error texts and TraceLog.Failure |
