# Evals: the locked evaluator and the results log

The evals run Jameel Copilot's real loop and tools over a fake mailbox against
the real model, and grade the answers without a model
(`VSTO2/JameelCopilot.Tests/Evals`, how to run them in `README.md`).

## Locked: the evaluator

`EvalGrader.cs`, `EvalScenarios.cs` and `EvalMailbox.cs` are the yardstick.
Their SHA-256 is in `evaluator.sha256`; `EvalGraderTests` fails the build when
they change without it, and every results line carries its first 12 characters.

A run is compared only with runs of the same evaluator. To change it:

1. Change the evaluator in a commit of its own, never with the code it
   measures, and say why (a check that failed a correct answer, a scenario
   the agent should meet).
2. Run the evals on the commit before it and on it, with the code under test
   unchanged, so both evaluators measure the same agent.
3. Put the new fingerprint in `evaluator.sha256` in that commit. A changed
   scenario starts a new baseline.

## Append-only: `results.tsv`

Each run appends one line: when, the commit (`+dirty` with uncommitted
changes in `VSTO2`), the evaluator, the model, checks passed, rounds,
characters sent, tokens, and every failed check by name. Lines are never
edited or removed, a failed run included; a correction is a new line.
The first eight lines were filled from this session's reports on 2026-11-20,
before the log existed: their evaluator is unknown (`-`) and their note says
which step they measured.

Compare runs of one evaluator and one model, on more than one run each:
about 10 % varies from run to run.
