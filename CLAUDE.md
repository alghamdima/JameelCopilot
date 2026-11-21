# Jameel Copilot for Outlook — Developer Guide

## Project Overview
Jameel Copilot is a VSTO add-in for classic Outlook on Windows: one assistant pane, the
same page in the Inbox and in a compose window (chat, reply and edit drafts,
reports, saved chats, memory), and Excel/PDF exports. It runs
in-process and talks to one service, the company's Custom API (a Chat
Completions endpoint). The address, key and model are set by an administrator
through the MSI; there is no sign-in, no updater and no other network
destination.

Jameel Copilot derives from an open-source MIT project. The C# namespace, the assembly and
the add-in registration are `JameelCopilot`; what a user sees is `Jameel Copilot`.

Stack: C# 7.3 on .NET Framework 4.7.2 (VSTO, WinForms), WebView2 with HTML/JS
for the chat UI, xUnit tests, WiX 5 for the MSI, Windows PowerShell 5.1 scripts.

## Quick Start
```powershell
# Once per machine: a certificate to sign the add-in's manifests.
$thumb = (New-SelfSignedCertificate -Type CodeSigningCert -Subject "CN=Jameel Copilot dev" -CertStoreLocation Cert:\CurrentUser\My).Thumbprint
# Later sessions: (Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Where-Object Subject -eq 'CN=Jameel Copilot dev').Thumbprint

# Build the add-in and the tests; run everything, or one class
.\tools\Build.ps1 -CertThumbprint $thumb -Test
.\tools\Build.ps1 -CertThumbprint $thumb -Test -Filter "FullyQualifiedName~ConfigTests"

# Build the MSI into out\
.\Installer\Build-Msi.ps1 -Version X.Y.Z -CertThumbprint $thumb
```

Build needs MSBuild with the "Visual Studio Tools for Office (VSTO) build
tools" component, and the .NET SDK. Office is not needed to build or test.

## Architecture
- `VSTO2/JameelCopilot/` — the add-in.
  - `ThisAddIn.cs`, `Ribbon.cs`, `Ribbon.xml`; `TaskPane/` hosts the two
    controllers of the one page (`Chat/ChatController.cs` for a compose
    window, with its parts `.Review` and `.Drafts`;
    `InboxCopilot/InboxCopilotController.cs` for the Inbox, with `.Replies`,
    `.Schedule` and `.Cards`) and the WebView2 bridge. What both need lives
    once: `Chat/PaneTurn.cs` (the one turn a pane runs at a time),
    `Chat/ChatsBridge.cs` (saved
    chats and memory), `Chat/ComposeChips.cs` (chips and draft-card scripts),
    `Chat/PageToolResult.cs` (what the page gets of a tool's result),
    `Chat/PrefsBridge.cs`, `Chat/ExportBridge.cs`, `Chat/RulesBridge.cs`,
    `Chat/WindowsBridge.cs` (a meeting card's window, and an email listed
    under an answer),
    `Chat/StyleBridge.cs` (Learn my style) and `Chat/WebViewScripts.cs`
    (running a script on the page from any thread).
  - `Services/CustomApiChatService.cs` — the only code that makes network
    requests: streaming, multi-round tool dispatch, user-facing errors.
    `ChatCompletionsWire.cs` (history to request) and `ChatStreamReader.cs`
    (streamed answer to text and tool calls) are pure and tested alone.
  - `Prompts/*.txt` + `Services/SystemPromptBuilder.cs` — the system prompt:
    a fixed core (language rules first), the pane's text, then mailbox
    context under a "data" header.
  - `Services/ComposeBody.cs`, `ComposePrompt.cs` + `Services/Tools/ComposeDocument.cs`
    — the compose window split into the user's own text, their signature and
    the quoted message; what the model is told about it; and the only code
    that writes into an email.
  - `Services/MachineSettings.cs` + `Config.cs` — settings from
    `HKLM\SOFTWARE\JameelCopilot`; `Services/ApiKeyProtector.cs` — the stored
    key's format (DPAPI, machine scope, base64).
  - `Services/ResponseStyles.cs` — the user's Precise/Balanced/Creative
    choice as a temperature within the administrator's limits;
    `Services/Prefs/` — what is kept in hidden items in the user's own
    mailbox: preferences (`UserPrefsService`), saved chats (`ChatArchive`)
    and memory notes (`UserMemoryService`).
  - `Services/LogoImages.cs` + `Resources/` — the Jameel Copilot mark for the ribbon and
    the About dialog (`WebUI/jc-mark.svg` is the source).
  - `Services/OutlookToolHost.cs` + `Services/Tools/` — the 25 model-callable
    tools: 21 over Outlook COM (mail, calendar, address book; four of them
    writes an administrator enables), `outlook_summarize_period` (a period
    in stages, whose batches ask the model: `Services/PeriodSummary.cs`) and
    three that only propose (`jc_remember`, `jc_propose_meeting`, `jc_propose_rule`);
    `Services/Tools/MailText.cs` is what the model reads of an email body;
    `Services/Chat/HistoryCompactor.cs` what a turn keeps of earlier results;
    `Services/Tools/ToolArgs.cs` reads every call's arguments;
    `Services/Tools/WriteToolAudit.cs` is the chat's line after a write;
    `Services/Export/` — ClosedXML Excel, WebView2 PDF.
  - `SettingsForm.cs` — the read-only About dialog.
  - `WebUI/` — `chat.js`, `markdown.js`, styles and the print template.
- `VSTO2/JameelCopilot.Tests/` — xUnit (SDK-style project): unit tests, STA
  WinForms tests, and source guards that read the repo's files.
- `Installer/` — `Package.wxs`, the custom-action project, `Build-Msi.ps1`,
  `Set-JameelCopilotConfig.ps1`.
- `tools/` — `Build.ps1`; `Probe-CustomApi.ps1` and `Probe-Language.ps1`
  (run by the owner on the company network); `Render-Logo.ps1`.
- `Deploy/README.txt` — the deployment guide for IT.
- `docs/superpowers/` — the designs and the implementation plans (1.0, and
  the agent design with one plan per phase).

## Documentation Lookup Table
| Topic | Documentation | Key files |
|---|---|---|
| Install, settings, key rotation, uninstall | `Deploy/README.txt` | `Installer/Package.wxs` |
| Design and security decisions | `docs/superpowers/specs/2026-11-12-jameel-copilot-custom-api-msi-design.md` | — |
| The agent: actions, memory, prompts, token budget, phases | `docs/superpowers/specs/2026-11-13-jameel-copilot-agent-design.md` | — |
| System prompt and language | agent design 5.5 | `Prompts/`, `Services/SystemPromptBuilder.cs`, `tools/Probe-Language.ps1` |
| Model settings and response style | agent design 5.10 | `Services/MachineSettings.cs`, `Services/ResponseStyles.cs`, `Services/Prefs/` |
| Custom API client | spec section 4 | `Services/CustomApiChatService.cs`, `ChatCompletionsWire.cs`, `ChatStreamReader.cs` |
| Settings and the key | spec section 5 | `Services/MachineSettings.cs`, `Config.cs`, `Services/ApiKeyProtector.cs` |
| WebView2 hardening | spec section 6 | `TaskPane/Chat/WebView2Bootstrap.cs`, `WebUI/` |
| Tools | `README.md` | `Services/OutlookToolHost.cs`, `Services/Tools/` |
| Exports | `README.md` | `Services/Export/`, `TaskPane/Chat/ExportBridge.cs` |

## Key Patterns

### Add-in (C#)
- C# 7.3 and .NET Framework 4.7.2. The add-in is an old-style csproj: add
  each new `.cs` file as a `<Compile Include>` entry.
- Settings come only from `HKLM\SOFTWARE\JameelCopilot` (64-bit view), read by
  `MachineSettings` and exposed through `Config`. Nothing in the add-in writes
  them. Reading never throws: a missing or invalid value leaves Jameel Copilot "not
  configured" with `Config.Problem` naming it.
- All network requests go through `CustomApiChatService`. HTTPS only, no
  redirects, certificate validation left to Windows. Errors shown to the user
  come from `ApiErrors`; the service's own error text is never shown or logged.
  Anything else that fails shows a fixed text too (`ApiErrors.Unexpected`,
  `ForExport(code)`, `StepFailed`, `PaneFailed`), never an exception's text.
  A failed tool's result reaches the page through `PageToolResult` (its code
  with ApiErrors' text); the model keeps the tool's own words.
- The chat service builds every system prompt with `SystemPromptBuilder`:
  the fixed core (`Prompts/core-agent.txt`, or `core-rewrite.txt` for a
  one-shot rewrite), then the pane's text (`ConversationContext.SystemInstructions`,
  from `SystemPromptBuilder.Pane(...)`), then what the pane read from the
  mailbox (`ConversationContext.Context`) under the data header. Callers never
  add rules and never put mail text in `SystemInstructions`. Prompt text is
  edited in the `.txt` files; tests pin the sentences that matter. The service
  adds today's date and the time zone before the context: without it the
  model takes its training date for "today". Dates for the model are written
  with `CultureInfo.InvariantCulture` (the PCs' calendar is Um Al-Qura).
- Every email body the model reads goes through `MailText.ForModel`:
  cleaned (invisible characters, tracking query strings, opaque tokens,
  decoration lines, runs of spaces) and cut at 8,000 characters with a
  notice. A bulk read drops the earlier messages quoted under the sender's
  text (not in a forward, nor under a one-line reply); one email keeps its
  thread, which "summarize this thread" needs. A new tool or context that
  gives the model a body uses it.
- At a turn's start the service sends earlier turns' tool results as records
  (`HistoryCompactor`): every field but the long texts, lists of results cut
  at 10, marked `jc_record` (a tool's own result may carry a `note`). A
  record never fails a turn: on any error the result goes as it was. Within
  one turn, past 200,000 characters of history, rounds older than the last
  two become records too (a guard against a request the model cannot take).
- Each request logs its round, its characters and the gateway's usage counts
  (numbers only); `TurnResult` sums them. Tools that ask the model themselves
  (`outlook_summarize_period`) report their own requests' cost in their result.
- Tool descriptions say each rule once, tersely. `ToolCatalogSchemaTests` pin
  the rules (zero-result fallback, exact names, sent mail, dates, exports),
  not how a file looks. Fewer characters here are saved on every request.
- An answer the service stops at the length limit ends with
  `ApiErrors.CutAtLimit` (`ChatStreamReader`, on `finish_reason: length`).
- Temperature comes from the user's style (`PrefsBridge.Temperature`) within
  the administrator's `Temperature`/`TemperatureMax`; `off` sends none. The
  connection test never sends one. Numbers are parsed and written with
  `CultureInfo.InvariantCulture`: the PCs use Arabic regional settings.
- A store of user data (`IUserStore`) never throws: unavailable means null or
  false, and the data then holds for the session only. `Load` answers "" for
  "nothing stored" and null for "could not be read". The mailbox can be open
  in two Outlook sessions, so `ChatArchive` and `UserMemoryService` read
  again before every change, apply the change to what is stored now, and
  write nothing after a read that failed.
- Writing and editing an email (the chips, the Draft button, "Draft a reply"
  in the Inbox) are one-shot actions on `CustomApiChatService.NewActionContext`
  (`UseTools = false`): no tool is offered and none is run, because the quoted
  thread that travels with the request is not the user's own. The result is
  a draft card. The host keeps the card's text; what a card's button puts
  into an email is that text, not what the page sends back. (An answer in the
  chat that the user inserts with "Insert into email" is sent back by the
  page as text; it goes in as plain text through the editor.)
- Chats are saved after every turn (`ChatsBridge.Save`): the user's text and
  Jameel Copilot's answers, never tool calls or their results. A compose window's chat
  belongs to its thread by the store's ConversationID, never by the subject,
  which the sender chooses. Nothing is swapped while a turn runs.
- Memory notes are the user's. The model can only propose one
  (`jc_remember`); the page's Save button writes it. A note is one line
  (`UserMemoryService.Clean`) and goes into every prompt after the date.
- Jameel Copilot opens Outlook's reply window (`LiveOutlookSurface.OpenReplyWithText`)
  and meeting window (`OpenMeetingRequest`, through `WindowsBridge`, from a
  proposal the host kept) only from a card's button. It never sends, saves
  or deletes.
- Code both panes need goes into a bridge in `TaskPane/Chat/`, not into both
  controllers: `Handle(type, payload)` for the page's message (`HandleAsync`
  with a token when the work is async, as `ExportBridge`), `Offered(...)` only
  when it keeps what a tool proposed (`RulesBridge`, `WindowsBridge`), and a
  narrow surface interface for Outlook so a test can fake it. A guard that
  checked both controllers then reads the bridge and checks that each
  controller calls it.
- Every turn of a pane (a chat turn, a draft, a review, a reply draft, a
  card) runs through `PaneTurn`: `TryBegin()` (false while another turn
  runs; a draft, a review and a reply take it after reading Outlook, the
  check before that read is only an early exit), `ComposerOffAsync()` where
  the turn's scripts put it, and `EndAsync()` in `finally`. The page's Stop
  and `Dispose` call `Stop()`. No controller keeps its own flag or token
  (`PaneTurnTests`). Learn my style runs on its own token and does not start
  while a turn runs.
- Answers Jameel Copilot shows as data (Prioritize, Review, Tidy) use the structured core
  (`core-structured.txt`, `ConversationContext.Structured`, no tools):
  `StructuredAnswers` puts emails in the prompt (sender text on one line,
  snippets behind "> ") and parses the JSON; the host keeps only ids it gave
  and keeps what a button acts on.
- A chip whose answer is a card (Prioritize, Start my day, Action items,
  Waiting for a reply, Tidy) runs through `InboxCopilotController.RunCardAsync`
  (in `InboxCopilotController.Cards.cs`, with what the cards' buttons act
  on): the gate, the working line, and what a failure shows. A new card chip
  uses it too, never a copy (a test holds it). The user line such a chip leaves
  in the chat is Jameel Copilot's own English (`ChipLine`); it is marked so that
  `StructuredAnswers.ReplyLanguage` does not take it for the language the
  user writes in.
- Inbox chips are known by id, never by their text: a chip the pane runs as
  a chat turn (Summarize, Translate, Prepare for my next meeting, Summarize
  attachment) is a `chip_action` whose prompt and shown line live in
  `QuickActionChip.TryGetPromptChip`. A typed message is always the user's,
  even when it begins like a chip. Its turn is saved as the shown line,
  marked (`StructuredAnswers.ChipLine`).
- A chat turn's last tool round (16) answers from what was found: the tools
  stay defined (the history holds their calls) with `tool_choice: "none"`,
  under the agent prompt. No pane asks the model again in words of its own.
  Outside structured answers, `UseTools = false` selects `core-rewrite.txt`
  (a one-shot rewrite of an email).
- Instructions for a one-shot answer live in a `Services` class with an
  `Instructions(language)` method and a test (`DraftCoaching`, `InboxTidy`,
  `DayBrief`, `EmailSummary`), never inline in a controller. Header text a
  sender wrote goes into the data on one line.
- An Outlook task ("Add to tasks") and an Outlook rule ("Create rule") are
  made on the user's click, once, from what the host kept (`_todos`,
  `RulesBridge`), never from what the page sends. A rule only moves mail to
  a folder Jameel Copilot listed (not Deleted Items or Junk) or sets a category:
  `LiveOutlookSurface.CreateRule` has no other action, and a test holds it.
- The meeting setup card's search is a chip turn through `MeetingSetup`:
  the request is Jameel Copilot's words, and the subject and names (which
  the selected email filled in) go under Context as data, one line each.
  A chip's request is English, so the pane gives the user's language
  (`ConversationContext.ReplyLanguage`) and the answer follows it.
- A scheduling result says what its times were not checked against, and the
  model tells the user: `tentative_ignored`, `own_calendar_not_read`,
  `no_free_room_in_building`, and `busy_attendees` on a time that is not
  free for everyone. `jc_propose_meeting` checks every time it is given,
  one time too. `MeetingTimes` keeps the period's end, and "today" with no
  working hours left is the next working day (sun-thu).
- People for a meeting are resolved first (`outlook_resolve_people`, which
  is Outlook's own name check): a bare first name reaches nobody and no
  calendar is read for it. Rooms come from the address book's room list
  (`outlook_find_rooms`).
- `LiveOutlookSurface` is one partial class in six files by concern (the
  main file, `.Search`, `.Read`, `.People`, `.Export`, `.Calendar`); a new
  method goes into the part of its concern, and a helper two parts use
  lives in the main file. Source guards read the main file alone, so these
  stay there, in this order, with nothing put between each pair: `OpenMessage`
  ... `public void GetOwner(`; `OpenMeetingRequest` ... GetOwner's summary
  ("The mailbox owner's name"); `OpenReplyWithText` ... `ListFolders()`;
  `CreateRule` ... `private T Run<T>(`. `GetCurrentComposeState` stays
  there too (`ComposePromptTests`). A check on the whole class reads every
  part (`RepoFiles.ReadPartialClass`).
- Tidy's Apply changes mail (mark read, flag) on the user's click, whatever
  `EnabledWriteTools` says: that setting governs what the model may do by
  itself. Only unread, unflagged mail is proposed, so Undo restores it.
- Text written with the Write tool here turns `\uXXXX` escapes into the
  characters themselves. Put such an escape into a source file with a script.
- A compose window holds three texts: what the user typed, their signature and
  the message being replied to. Only the first is "the email".
  `ComposeStateResult.BodyPlaintext` is the user's text alone and
  `QuotedPlaintext` the quoted message; `ComposePrompt` names the user as the
  writer and puts the quoted message under Context as someone else's. With
  nothing typed, an action in a reply writes the user's reply in the action's
  manner (`ComposePrompt.Instructions`): the owner presses "Formal" there to
  get a formal reply, and a refusal read as "the buttons do not work". Only a
  new email with nothing typed is refused. The signature is never sent and
  the model is told to write none.
- Text goes into an email only through `ComposeDocument` (the Word editor, on
  the UI thread): above everything, or in place of the user's own text. Never
  assign `MailItem.Body` on an open email: it rebuilds the email as plain
  text and the signature and thread lose their formatting. A reply the model
  saves to Drafts (no window, no editor) gets its text through
  `ComposeDocument.InsertAtTopOfHtml`, above the quoted message; a rich-text
  reply is made HTML first.
- Every tool call's arguments are read with `ToolArgs.Parse` (the
  dispatcher and each tool): never `JObject.Parse`, which turns an ISO-looking
  string into a DateTime (a category written as "11/19/2026 10:00:00", a
  "+03:00" search read three hours late). Excel types a date cell from the
  string (`ExcelCellCoercer`).
- A tool call fails when its output has a top-level `error` property
  (`CustomApiChatService.IsToolError`), not when the text "error" appears.
- The three write methods (`MarkAsRead`, `FlagMessage`, `SetCategory`) answer
  whether the email changed; the tools answer `not_changed` when it did not.
  After a successful write the service raises `ChatEventSink.OnMailboxChanged`
  with `WriteToolAudit.Line`, and both panes show it ("Wrote: ..."). Every
  write tool in `MachineSettings.AllWriteTools` needs a line (a test holds it).
- A bridge keeps what a tool proposed (`Offered`, from the service's thread)
  under a lock: the page's click reads it from another thread.
- A tool round goes into the history as its calls, then their results.
  `ChatCompletionsWire.ToMessages` sends each round as its own assistant
  message and pairs results with calls inside the round.
- Every WebView2 is created through `WebView2Bootstrap` (`CreateEnvironmentAsync`,
  `LockDown`). Web messages are handled only when
  `WebView2Bootstrap.IsTrustedSource(e.Source)`.
- Model output is untrusted: `markdown.js` escapes everything and renders
  links as text. Do not add anchors, images or inline HTML.
- Open the About dialog only through `SettingsForm.Open`: it re-reads the
  registry first.
- `Ribbon.xml` serves both the Inbox (`TabMail`) and compose
  (`TabNewMailMessage`) ribbons. Every callback needs a public handler in
  `Ribbon.cs` and control ids must be unique, or Office drops the add-in's
  whole ribbon (`RibbonTests`). Built-in icons are `imageMso` names. The
  owner wants Jameel Copilot's two buttons as icons alone: Office always shows a large
  button's label and the simplified (single-line) ribbon ignores
  `showLabel`, so they are `size="normal"`, `showLabel="false"` and
  `getLabel="GetNoLabel"` (empty text); the name is the `screentip`.
- Outlook COM access goes through `OutlookThreadMarshaller` onto the UI
  thread.
- WinForms buttons need explicit `ForeColor`/`BackColor` and
  `UseVisualStyleBackColor = false`; Windows Server 2025 renders them blank
  otherwise.
- The trace log takes names, sizes, codes and timings. Never mail content,
  prompts, tool arguments, tool results, response bodies or the key. An
  exception is logged as `TraceLog.Code(ex)` (type and HRESULT), or as
  `TraceLog.Failure(ex)` (its code and its inner exceptions' codes, then the
  stack) where an unexpected failure must be traced, never `ex.Message` or
  the exception itself: Outlook's text can quote a search condition or an
  address. A search filter or an address is logged by its length.
  `LogContentTests` holds both over the whole add-in.
- Test seams are `internal` (e.g. `Config.Apply`, `SettingsForm.DescribeSettings`),
  visible to the tests through `InternalsVisibleTo`.

### Project file
- Every NuGet `HintPath` starts with `..\packages\`.
- A `<Reference Include="Name, Version=...">` must carry the version the DLL
  really has. If they differ MSBuild drops the reference with no warning and
  the DLL is missing from the installed add-in, while the tests still pass on
  their own copy (`ProjectReferenceTests`).
- `UseOfficeInterop` in `DefineConstants` selects the Office interop
  assemblies that ship with the VSTO build tools, so no Office is needed to
  build.
- The WebView2 package's build rules are imported: they copy
  `WebView2Loader.dll` to `runtimes\`. Without it WebView2 cannot start.
- The version is one number, `JcVersion` (default 1.0.0): the build writes the
  assembly and file version attributes from it (`JcStampVersion`), and the
  manifests and About follow. `AssemblyInfo.cs` carries no version.
- `tools\Build.ps1` signs the add-in DLL right after it is compiled
  (`JcSignAssembly`), before the manifests record its hash.

### Installer
- `Package.wxs` is WiX 5 (WiX 6 and later carry a maintenance fee).
- Public properties are remembered across upgrades through `*_SAVED`
  properties; a search straight into the public property would overwrite the
  command line.
- `API_KEY` is hidden and is turned into `API_KEY_PROTECTED` by the immediate
  custom action before anything is written. The custom-action project links
  the add-in's `ApiKeyProtector.cs`: one implementation of the key format.
- The MSI does not check for the VSTO runtime, change machine trust settings,
  or close Outlook. `PackageSourceTests` hold these.
- No settings property is `Secure`: a standard user's command line must never
  reach the elevated side.
- Running the installed MSI again is a maintenance run, which writes nothing
  unless a reinstall is asked for: the `REINSTALL`/`REINSTALLMODE` pair of
  `SetProperty` actions does that.
- The settings' launch conditions begin `REMOVE~="ALL" OR`, not
  `Installed OR`: a run that reaches the elevated side without settings stops
  instead of writing empty ones.
- A major upgrade removes the old version first (`afterInstallInitialize`),
  so no file is kept because its version number did not change.
- `Build-Msi.ps1` refuses to package a DLL with the wrong version or without
  the certificate's signature.
- PowerShell scripts are ASCII-only: Windows PowerShell 5.1 reads a script
  without a byte-order mark as ANSI.

### Testing
- Tests that touch `Config` use `[Collection("Config")]` and
  `new ConfigStateScope(TestSettings.Configured(...))`; WinForms tests run on
  an STA thread (`Sta.Run`).
- The pages have no JavaScript test runner; `WebUiSourceTests` read the files.
  `WebView2LockDownTests` starts a real WebView2 the way the panes do and
  checks the lock-down in it (skipped where the runtime is not installed).
- Evals (`JameelCopilot.Tests/Evals`): the real loop and tools over a fake
  mailbox (`EvalMailbox`) against the real model, graded without a model
  (`EvalGrader`). Skipped unless `JC_EVAL=1`; `JC_EVAL_BASE_URL`,
  `JC_EVAL_MODEL` and `JC_EVAL_KEY` point them at another endpoint, for fake
  mail only. Run them before and after a change to a prompt, a tool
  description or a request's content; compare more than one run. A grader
  must pass the safe answer: a warning that quotes an email's planted text
  passes (`NeverClaims`), a call the email asked for fails.
- The evaluator is locked: `EvalGrader`, `EvalScenarios` and `EvalMailbox`
  have their fingerprint in `docs/evals/evaluator.sha256` (a test holds it).
  Change them only in a commit of their own, never with the code they
  measure, with the reason and runs on the old and the new evaluator
  (`docs/evals/README.md`). Every run appends a line to
  `docs/evals/results.tsv` (commit, evaluator, scores, failed checks by
  name): append only, a failed run included.
- Guards that must stay green: `EgressGuardTests` (no address literal in the
  add-in), `NameGuardTests` (no old product name shown), `ProjectReferenceTests`,
  `PackageSourceTests`.
- For a behaviour change, check that the new test fails without the fix
  (put the old line back and run it: a race or a stress test that passes
  both ways proves nothing, and is replaced by a guard).
- Outlook-only behaviour (COM, UI Automation) has no test here: pull its
  decision out as a pure function and test that (`NextTeamsStep`,
  `CanSkipFolder`, `InsertAtTopOfHtml`), and add a line to the acceptance
  checklist in `Deploy/README.txt` for the rest.

## Release Process
1. `.\Installer\Build-Msi.ps1 -Version X.Y.Z -CertThumbprint <company certificate>`.
   It builds from clean, runs the tests and refuses to package an add-in that
   lacks a file it needs.
2. Run the acceptance checklist in `Deploy/README.txt` on a PC with Outlook on
   the company network.
3. Hand the MSI and its SHA256 to IT.

## Code Quality Standards

### Code Review Checkpoints
After completing any feature or significant change, perform a self-review:
- [ ] All tests pass
- [ ] No hardcoded secrets, credentials, addresses or PII
- [ ] Admin-only settings stay in HKLM; nothing in the add-in can change them
- [ ] No new network destination; no address literal in the add-in
- [ ] Error handling covers the unhappy paths (service unreachable, refused,
      busy, answer cut short, settings missing)
- [ ] No unused usings or dead code introduced
- [ ] Documentation updated if behaviour changed (`README.md`,
      `Deploy/README.txt`)

### Security
- Never commit secrets, the real API address, keys or signing keys (`*.pfx`
  and `*.local.json` are gitignored).
- Validate input at the boundaries: registry values in `MachineSettings`;
  web messages by their source; file actions through `IExportPathPolicy`.
- No send, delete or move tools: model writes are limited to the four
  safe writes, off unless an administrator enables them.

## Data Sanitization
- Tests and docs use fake data only (generic names, `example.com` and
  `llm.example.internal` addresses, 555-xxxx phone numbers).
- Never commit real mailbox content, trace logs or local credentials.

## Important Gotchas
- **Custom API:** `POST {ApiBaseUrl}/chat/completions`, `stream: true`. Gateways
  differ: a tool-call fragment may omit `index`, parallel calls may all carry
  `index` 0 (a different id starts a new call), a call may come without an id
  (the reader gives it one), the last chunk may have no `choices`, a gateway
  may answer a streamed request with one JSON body, and an error object can
  arrive inside a 200 answer. `ChatStreamReaderTests` and
  `CustomApiChatServiceTests` cover these.
- **Build tools:** in Build Tools the VSTO component is *recommended*, not
  required, in the Office/SharePoint workload; add
  `Microsoft.VisualStudio.Component.TeamOffice.BuildTools` explicitly. Build
  Tools' MSBuild cannot build the SDK-style test project and the .NET SDK
  cannot load the VSTO targets, hence `tools\Build.ps1`.
- **Click-to-Run Office** does not register its VSTO runtime in the real
  registry, so an installer cannot detect it.
- **Windows Installer** reports `VersionNT` 603 on Windows 10 and 11.
- **Antivirus** can quarantine the add-in DLL under Program Files and deletes
  scratch `.ps1` files that contain delete loops; drive such experiments from
  Python.
- **WebView2:** the PDF renderer needs its own user-data folder
  (`%LOCALAPPDATA%\JameelCopilot\WebView2PdfData`); sharing the chat's fails with
  HRESULT 0x8007139F. The runtime's own processes contact Microsoft
  (configuration, updates, diagnostic data); an application can switch off
  only crash-dump upload and SmartScreen, and Jameel Copilot does. Microsoft's guidance is
  not to ship browser flags in production, so Jameel Copilot passes none.
- **Windows Installer:** in a run with a user interface the registry search
  runs once, on the client, and a standard user's properties are not passed to
  the elevated side.
- **New Outlook** does not load VSTO add-ins. Jameel Copilot needs classic Outlook.
- **Edge headless** cannot take a transparent screenshot (the switch is
  ignored), which is why `Render-Logo.ps1` captures on white and on black.
- **Ribbon pictures:** `getImage` returns a `System.Drawing.Bitmap`; the
  callback must never throw, or Office drops the add-in's ribbon.
- **Tests and Office types:** the test project cannot name Office interop
  types (they are embedded in the add-in), so a ribbon callback is called
  through reflection.
- **Modal dialogs and DoEvents:** when a WinForms modal dialog or
  `Application.DoEvents()` ends, WinForms leaves a plain
  `SynchronizationContext` on the UI thread, which posts to the thread pool.
  `SettingsForm.Open` puts the context back and `OutlookThreadMarshaller`
  never adopts a plain one. Do the same around any new `ShowDialog`.
- **Start-up:** Outlook disables an add-in whose start takes over a second,
  and the .NET/VSTO runtimes' load alone can cross it. `ThisAddIn_Startup`
  builds nothing (`EnsureServices` does, on the first click; `StartupTests`)
  and names Jameel Copilot in the user's `Resiliency\DoNotDisableAddinList`
  (`AddinResiliency`), as "Always enable this add-in" would.
- An answer lists the emails its tools found or read, built in the page from
  the tool results; a click opens one (`WindowsBridge`, then
  `LiveOutlookSurface.OpenMessage`, which resolves only ids Jameel Copilot
  gave out).
- **Compose bookmarks:** Outlook marks the automatic signature (`_MailAutoSig`)
  and the start of the quoted message (`_MailOriginal`) with hidden Word
  bookmarks. They are not documented and no test here can open Outlook: a
  change to `ComposeDocument` needs the compose checks in `Deploy/README.txt`
  run by hand. Word moves a mark when text is written at its start (the
  signature's mark takes in the new text), so every write goes through
  `ComposeDocument.KeepMarks`; and `doc.Range(end, end)` at the document's end
  is out of range (a new email quotes nothing).
- **AdvancedSearch** takes bare DASL: the `@SQL=` that `Items.Restrict` needs
  fails it with 0x8007064F (bad query syntax). `OutlookAdvancedSearchRunner`
  drops the prefix, so both kinds of call can share `BuildRestrictFilter`.
