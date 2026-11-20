# Jameel Copilot: one admin page for the key, the address and the model

Request (owner, 2026-11-20): a web page for an administrator (a local
username and password) that controls the key, the AI service address and the
model of every installed add-in, in one place. No usage tracking, no blocking,
no metering.

## Where it stands today (research)

- Every setting is read through one seam, `Config.Current` (`MachineSettings`,
  from `HKLM\SOFTWARE\JameelCopilot`, written by the MSI). Changing the key or
  the model today means a new MSI run on every PC.
- The key is used in one place: the `Bearer` header in `CustomApiChatService`.
  It is stored per PC with DPAPI in machine scope, so any user of that PC can
  decrypt it: the key is only as secret as the least careful PC.
- One `HttpClient` (`BuildDefaultHttpClient`): HTTPS, no redirects.
- Rules this touches: one network destination (`EgressGuardTests`, spec 4),
  admin settings only from HKLM, nothing in the add-in writes them.

## The two designs

### A. Config server: the add-in fetches the key, address and model
```
Admin page -> server stores {address, model, key}
Add-in -> GET https://<server>/config (Windows login) -> cache -> Custom API with the key
```
- Every PC receives the real key. Anyone who can call the config endpoint
  (every domain user) can copy it and use the AI service outside Jameel Copilot.
- Two destinations for the add-in. A server outage is survivable (cache).
- A changed key reaches PCs on their next refresh (minutes), or on a 401.

### B. Gateway: the add-in talks only to the server; the server holds the key (recommended)
```
Admin page -> server stores {address, model, key}
Add-in -> POST https://<server>/v1/chat/completions (Windows login, no key)
       -> server adds the key and the model -> Custom API -> stream back unchanged
```
- The key never leaves the server: no PC holds it, no user can copy it.
  Changing it, or the model, or the address, applies to the next request.
- Still one destination for the add-in (the server). The client gets simpler:
  no key on PCs, no `API_KEY` in the MSI, no DPAPI for it.
- A pure pass-through: it records no request, counts nothing, blocks no one.
  It logs only its own errors (codes and times, never content).
- Cost: it is in the path of every answer, so it must stream without
  buffering and stay up. Built on YARP (Microsoft's reverse proxy for
  ASP.NET Core), which streams Server-Sent Events as they arrive.

## Decided so far (owner, 2026-11-20)
- The gateway (design B): the key stays on the server.
- Hosting: Docker on Linux, behind the company's existing HTTPS proxy.
- No admin change log.
- PCs are configured through SCCM (the MSI).
- The owner asked whether JameelAI can host it. Research says it already is
  the gateway (below), so design C replaces building a new server.

### D. LiteLLM as the gateway (recommended, 2026-11-20)
The owner: JameelAI takes its models from another server running LiteLLM.
LiteLLM is itself the gateway this plan needs, one hop closer to the model
and built to pass requests through unchanged (docs.litellm.ai, read
2026-11-20):
- Admin UI login: `UI_USERNAME` / `UI_PASSWORD`.
- Virtual keys (need `DATABASE_URL` and a master key), restricted to models
  with `"models": [...]`; service account keys; issued and deleted in the UI.
- Model names in `model_list` (and per-key `aliases`): `jameel-copilot`
  points at the real model; changing it changes every PC's model.
- The provider's real key lives in `model_list` / LiteLLM only.
- No budgets or rate limits unless set (no blocking). `disable_spend_logs:
  true` stops writing each transaction (global: check JameelAI does not rely
  on it). Jameel Copilot sends the Windows user name in `user`
  (`CustomApiChatService` -> `ChatCompletionsWire`), which LiteLLM can log
  per user; `overwrite_user_with_key_hash` changes only what goes to the
  provider. To track no one: stop sending `user` in the add-in (one line,
  with a test), or disable spend logs.
- JameelAI is left out of the add-in's path: one hop fewer, and no chat
  pipeline (system prompts, filters) between Jameel Copilot and the model.

Open facts (the owner knows them): is Jameel Copilot's current API address
already this LiteLLM? Does that LiteLLM have a database (virtual keys)?

### C. JameelAI as the gateway (superseded by D)
JameelAI (`C:\Users\pc\JameelAI`, FastAPI + Svelte, Docker) already has:
- An OpenAI-compatible endpoint: `POST /api/chat/completions`, the shape
  Jameel Copilot calls (`{ApiBaseUrl}/chat/completions` with ApiBaseUrl =
  `https://<jameelai>/api`).
- API keys (`sk-...`, `ENABLE_API_KEYS`), which can be restricted to chosen
  endpoints (`ENABLE_API_KEYS_ENDPOINT_RESTRICTIONS`).
- Provider connections (address and key) set centrally by the admin.
- Model aliases (`base_model_id`: "actual upstream model for proxied
  requests"): a model "jameel-copilot" whose real model the admin switches.
- No record of API calls: messages are written only for a saved chat
  (`is_saved_chat_id`); a call without `chat_id` is not saved (to confirm by
  a real call, Phase 1).

```
JameelAI admin -> connection {Custom API address, key}; alias jameel-copilot -> real model
SCCM -> MSI: API_BASE_URL=https://<jameelai>/api, MODEL=jameel-copilot, API_KEY_FILE=<sk- key of a service account>
Add-in -> POST https://<jameelai>/api/chat/completions (sk- key) -> JameelAI adds the provider key -> Custom API
```
- The provider key stays in JameelAI. PCs hold only a JameelAI key for one
  service account, restricted to the chat endpoint, revocable from JameelAI.
- Changing the provider key, address or real model: in JameelAI, effective
  at the next request, no SCCM run. Rotating the PC key: a second service
  account, rolled out by SCCM, then the old one removed (no outage).
- No code change in the add-in: it already takes address, model and key
  from the MSI.

## Phases (design C)

### Phase 1: prove JameelAI carries Jameel Copilot unchanged (Size: S)
Verified when: the evals run through JameelAI score as they do straight to
the model (46/46 on evaluator bcbd5c9953db), with streaming, tool calls and
the last round's `tool_choice: "none"`; and no chat or message row is
written for those calls.
- Owner (in JameelAI admin): a service account, its API key, endpoint
  restriction to `/api/chat/completions`, an alias model `jameel-copilot`
  with no system prompt, knowledge, tools or filters, visible to that account.
- Run: `JC_EVAL_BASE_URL=https://<jameelai>/api`, `JC_EVAL_MODEL=jameel-copilot`,
  `JC_EVAL_KEY=<sk- key>`. Results appended to `docs/evals/results.tsv`.
- Check the JameelAI database for chats or messages from that account.
- Blocked by: the owner's JameelAI setup and its address reachable from the PC running the evals.

### Phase 2: whatever Phase 1 shows (Size: fog)
- If all passes: no code. If JameelAI changes the request (adds a system
  prompt, drops `tools` or `tool_choice`, reshapes the stream), the fix goes
  into JameelAI or the alias's settings, measured again by the evals.

### Phase 3: deployment guide (Size: S)
- `Deploy/README.txt`: the JameelAI admin steps, the SCCM install command,
  how to change the model or the provider key (JameelAI only), how to rotate
  the PC key without an outage, and acceptance lines.
- A dedicated "Jameel Copilot" page in JameelAI only if the owner wants one
  after seeing these steps (fog until then).

## Progress
| Phase | Status |
| --- | --- |
| Design | C recommended; awaiting the owner's approval and JameelAI's address |
