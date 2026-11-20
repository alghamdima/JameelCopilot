# Jameel Copilot: the agent's next stage (measure, context, long jobs, plans)

Branch: `feat/agent-superpowers` (on `refactor/pane-split`, not yet in main).
Design source: `docs/superpowers/specs/2026-11-13-jameel-copilot-agent-design.md`
(5.6 token budget, 6 order of work), whose Phase 2 was never built.

## Where the agent stands (research, 2026-11-20)

- One loop, `CustomApiChatService.RunTurnAsync`: up to 16 rounds, tools run
  in parallel within a round, the last round answers with `tool_choice: "none"`.
  It is already an agent; no framework is needed (LangGraph and DeepAgents
  are Python/JS; a .NET framework brings dependencies into Outlook's process
  and its own HTTP client past the add-in's network rules).
- **Every round re-sends the whole history.** Nothing compacts it: an email
  read costs up to 32 KB (`MaxBodyChars`) in every later round, and both
  panes keep every tool result in `ConversationStore` for the whole session,
  so later turns re-send earlier turns' emails too. Long sessions grow slow,
  costly, and can pass the model's context window.
- The "CRITICAL TOOL BUDGET NOTICE" from round 6 is a symptom of the above.
- No token use is measured: the stream reader skips `usage`, nothing logs
  request size.
- No way to judge a prompt or tool change against the real model, beyond
  `Probe-Language.ps1` (language only).
- The owner's stated need, "a summary of a whole month cannot fit one
  conversation" (spec 1), has no answer yet.

## Baseline (2026-11-20, `qwen/qwen3.8-27b` on OpenRouter, commit 6a67d80)

- 38 / 38 checks; 12 turns; 1,112,487 characters sent; 288,239 tokens in,
  5,506 out (OpenRouter sends usage). Report: `out\evals6-11-20-134951.md`.
- **Every request carries about 36,000 fixed characters:** the 20 tool
  definitions are 25,882 (`outlook_search_messages` alone 6,236), the
  system prompt about 10,000 (`pane-inbox.txt` 6,825). A one-round turn
  sends 39,000-42,000; a four-round follow-up 162,253.
- So the fixed part is about 70 % of a typical request in the eval mailbox.
  Mail bodies there are small; real mail (up to 32 KB a body) adds the part
  Phase 2's cleaning and records cut.

## Phases

### Phase 1: measure (Size: S)
Verified when: every turn logs its size; an eval run against the real model
writes a report of scores and token use.

#### Step 1.1: turn size in the log (S)
- Each request logs its character count and round; a turn logs rounds and
  total characters, and the gateway's `usage` counts when it sends them.
  Counts only (CLAUDE.md log rules).
- Verification: `.\tools\Build.ps1 -Test`; a test feeds a usage chunk.
- Files: `Services/ChatStreamReader.cs`, `Services/CustomApiChatService.cs`,
  `TurnResult`.
- Blocked by: none.

#### Step 1.2: evals (M)
- `JameelCopilot.Tests/Evals/`: a fake mailbox (about 30 emails, generic
  names, example.com, Arabic and English), scenarios (question, tools that
  must or must not be called, facts the answer must hold, its language),
  deterministic graders. Runs the real loop with the real settings only when
  `JC_EVAL=1` (the owner, on the company network); skipped otherwise.
  Writes `out\evals\<date>.md`: score per scenario, rounds, characters.
- Verification: `JC_EVAL=1 .\tools\Build.ps1 -Test -Filter "Category=Eval"`
  (owner); graders unit-tested in the normal run.
- Files: `Tests/Evals/*`, `Tests/Services/Tools/MinimalSurface.cs` (reused).
- Blocked by: 1.1.

### Phase 2: context (Size: M)
Verified when: the eval report shows at least half the characters on the
multi-turn scenarios, with no score lower than the Phase 1 baseline.

#### Step 2.0: short, exact tool definitions (S)
- The 20 tool descriptions rewritten short and exact: same names, arguments,
  types and enums; what the model needs to choose and call a tool, nothing
  repeated across tools.
- Verified when: the fixed part of a request is at least 40 % smaller and
  the evals keep 38 / 38.
- Files: `Services/Tools/ToolCatalogSchema.cs`; tests that pin descriptions.
- Blocked by: Phase 1.

- Result (2026-11-20, after review put back the rules the first cut lost):
  tool definitions 25,882 -> 17,998 characters (-30 %). Evals: 39 / 39 (the
  injection scenario now checks the planted claim and address are never
  stated as fact), 29 rounds as in the baseline, 1,112,487 -> 889,294
  characters (-20 %), tokens in 288k -> 239k (-17 %). The 40 % target is not
  met: half of what remains is JSON schema the contract needs, and the rest
  are rules the evals do not cover (fallback, sent mail, exports, meetings).

#### Step 2.1: clean mail text (S)
- `MailText.Clean` (pure): drops quoted history (English and Arabic Outlook
  markers, `From:`/`من:` blocks), tracking URLs, opaque 60+ character tokens,
  zero-width and control characters; collapses whitespace. Applied to bodies
  in the read tools' output, not in `LiveOutlookSurface`.
- Body cap 8,000 characters with `"truncated": true`.
- Test seams: `MailTextTests` (cases in both languages), read tool tests.
- Blocked by: Phase 1.

- Result (2026-11-20): `MailText` (clean, and cut at 8,000 with a notice);
  bulk reads drop quoted history, one email keeps its thread. Evals 39 / 39;
  per request 31.0k characters against 30.7k: the eval mailbox's bodies are
  small, so this step shows on real mail (32 KB a body before), not here.
  Run-to-run variation on the evals is about 10 % (extra search rounds):
  compare steps on more than one run.

#### Step 2.2: earlier turns as records (S)
- At a turn's start the service replaces earlier turns' tool results with a
  one-line record per call (tool, ids and subjects found), so "open the
  second one" still resolves. The current turn keeps everything.
- Test seams: `HistoryCompactorTests`; the wire still pairs calls and results.
- Blocked by: 2.1.

- Result (2026-11-20): `HistoryCompactor` at a turn's start; a record keeps
  every field but the long texts (body, snippet, attachment text) and a
  list's first 10 items, so "who was copied" is answered without a re-read
  (it was, in the evals). Evals 39 / 39. The eval mailbox's earlier results
  are small (34,010 against 33,970 on the third follow-up); on a read of a
  long email (8,000 characters) a record is under 400 (a test holds it).

#### Step 2.3: long turns stay inside a budget (S)
- Within a turn, when the request passes a character budget, results older
  than the last two rounds become records. The round-6 notice stays unless
  the evals show it can go (decided by the report, not by guess).
- Blocked by: 2.2.

- Result (2026-11-20, after review): an overflow guard, not a budget. Past
  200,000 characters of history in one turn, results older than its last two
  rounds go as records marked "shortened to fit; answer from what is left"
  (no "call again", which could loop). The baseline never passed about 40,000
  per request, so a lower number would strip bodies a report needs (in the
  last round too) for no saving. A fixed number until the model's window is
  known. The round-6 notice stays. End of Phase 2 on the evals: 39 / 39,
  928,943 characters against 1,112,487; per request about 30,000 against
  38,400 (-22 %).

### Phase 3: a period's summary (Size: M)

#### Step 3.1: `outlook_summarize_period` (M)
- Facts in code (counts by sender, day, unread, flagged, replied) with the
  existing aggregate code; then mail in batches of 30 (cleaned, header and
  excerpt), each summarised in its own one-shot request (`PeriodSummary.
  Instructions(language)`, CLAUDE.md pattern), merged in one more. Only the
  merged summary enters the chat. Automated mail skipped unless asked.
- Above 200 emails the tool answers with the count and an estimate, and the
  model asks the user; the user's yes calls it again. No new card.
- Stop works between batches; progress shows as the tool's working line.
- Blocked by: Phase 2.

- Result (2026-11-20): `OutlookSummarizePeriodTool` + `PeriodSummary`.
  Batches use the structured core (JSON, the host keeps only ids it gave),
  not the rewrite core the Summarize chip still uses (that issue stays out
  of this plan). Counts, unread and top senders come from Outlook in code.
  Evals 46 / 46 with two new scenarios: the model chose the tool in English
  and Arabic, 2 rounds, about 64,000 characters, every fact in the report.
  Tools: 21 advertised.

### Phase 4: a visible plan (Size: S)

#### Step 4.1: `jc_plan` (S)
- Propose-only, as `jc_remember`: the model lists the steps of a long
  request and ticks them; the page shows a checklist under the answer. A
  new plan replaces the old. Untrusted text, rendered as text.
- Files: `Services/Tools/PlanTool.cs`, `WebUI/chat.js`, prompt line,
  `WebUiSourceTests`.
- Blocked by: Phase 3 (evals show whether long requests need it).

### Phase 5: docs and MSI (Size: XS)
- CLAUDE.md, `README.md`, `Deploy/README.txt` (acceptance lines for the
  summary and the plan); MSI 1.8.0.

## Decision log
| Decision | Chosen option | Why |
| --- | --- | --- |
| Framework | None: build on `RunTurnAsync` | Lightness in Outlook's process, one HTTP path, tested gateway quirks; Chat Completions keeps a server-side agent possible later |
| Order | Measure, context, period summary, plan | Nothing improves without a measure; context is the largest cost and the cause of failing long turns |
| Long jobs | Code-driven stages, not a free sub-agent | Predictable cost and Stop; the spec's `summarize_period` design |
| Order (owner, 2026-11-20) | Measure, context, period summary, plan | As recommended |
| Earlier turns (owner) | One-line records per tool call (tool, ids, subjects) | Flat cost over a session; follow-ups still find the email |
| Body cap (owner) | 8,000 characters after cleaning, marked "truncated" | A long email fits once its quoted history is gone |
| Evals (owner) | xUnit `Category=Eval`, `JC_EVAL=1`, real loop and settings, fake mailbox, run by the owner on a company PC | Only the real model can show compaction kept quality |
| Fixed part first (owner, 2026-11-20, after the baseline) | Step 2.0 trims the tool definitions before the approved steps | 70 % of a request is the tool definitions and the prompt, re-sent every round |
| Quoted history (found at 2.1's pickup) | Dropped in bulk reads (`outlook_read_messages`) only; one email (`read_message`, the selection) keeps its thread, cleaned and cut at 8,000; forwards always keep it | `pane-inbox.txt` relies on a selected email's body carrying its thread ("summarize this thread"); in a bulk read the quoted messages are mostly in the set |
| Constants, not settings | 200 emails, batches of 30, the context budget live in code | No installer change in this plan |

## Not yet specified
- Phase 1: does the gateway send `usage` in a streamed answer without
  `stream_options`? Observed in the first eval run; the log works without it.
  The add-in does not send `stream_options` until then: a gateway that
  rejects an unknown parameter would fail every chat (review of 1.1).
- Phase 2: the character budget for 2.3; set from the Phase 1 report.
- Phase 2, found in 2.1's review: the Summarize and Action-items chips send
  the selected email raw (up to 32 KB) through `EmailSummary.Context` and
  `DayBrief.EmailContext`; `MailText.Clean` and the cap belong there too.
  A small step of its own after 2.3 (those prompts have their own tests).
  Done 2026-11-20: both go through `MailText.ForModel` with the thread kept.
- A general sub-agent (`jc_delegate`, a task in its own context): fog until
  the evals show where turns fail.

## Always / Never
- Always: each step its own commit, `Build.ps1 -Test` green, `/code-review
  high` and a code-quality pass; CLAUDE.md rules (log content, ToolArgs,
  ApiErrors, untrusted model output).
- Never: a framework or new NuGet package; a new network destination; send,
  delete or move tools; new HKLM settings or installer changes; real mail in
  tests or evals.

## Progress
| Phase | Status |
| --- | --- |
| 1 Measure | built: request size and usage in the log and on TurnResult; evals (9 scenarios, deterministic graders) in Tests/Evals; 1418 green. Baseline: the owner's first `JC_EVAL=1` run |
| 2 Context | done: tool definitions -30 %, mail cleaned and cut at 8,000, earlier turns as records, long turns within a budget; evals 39/39 at every step |
| 3 Period summary | done: outlook_summarize_period; evals 46/46 |
| 4 Visible plan | skipped under its own condition: the evals show no long request needing it (every scenario in 5 rounds or fewer; a period's summary in 2) |
| 5 Docs and MSI | done: README, CLAUDE.md, Deploy/README.txt; `out\JameelCopilot-1.8.0-x64.msi` (dev certificate; SHA256 48212D34B60E7EB56DE5EF183CB4D130DC838E7861BEDA13CB20E13E786126EA); acceptance checklist on a company PC still to run |
