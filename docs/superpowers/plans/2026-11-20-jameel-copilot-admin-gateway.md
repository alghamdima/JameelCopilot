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

## Phases (design B; replanned if A is chosen)

### Phase 1: the gateway passes a chat through (Size: M)
Verified when: a streamed chat through the gateway equals one sent straight
to the Custom API, with the key and the model set by the gateway.
- 1.1 `Server/JameelCopilot.Gateway` (ASP.NET Core, .NET 10, YARP):
  `/v1/chat/completions` behind Windows authentication (Negotiate); adds
  `Authorization: Bearer <key>`, sets `model`, forwards, streams back. No
  redirects, HTTPS only, no body logged. Tests with a fake upstream.
- 1.2 `/v1/jc/info` (Windows auth): the model name, for About. Never the key.

### Phase 2: the admin page (Size: M)
Verified when: the administrator logs in, changes the model or the key, and
the next chat uses it; a wrong password is refused.
- 2.1 Login: one local administrator, password stored as a PBKDF2 hash,
  session cookie (HttpOnly, Secure, SameSite=Strict), anti-forgery tokens,
  a short delay after failed logins. Change password on the page.
- 2.2 Settings: address (https only), model, key (write-only: the page shows
  only its last 4 characters), Test connection. Stored in one file on the
  server, encrypted with DPAPI (machine scope).
- 2.3 A change log of the admin's own actions (who, when, which field; never
  the value), if the owner wants it.

### Phase 3: the add-in uses the gateway (Size: S)
Verified when: with `AUTH=windows` the add-in sends no key and its chat works
through the gateway; with the key mode it works as today.
- `MachineSettings`: `Auth` = `key` (today, default) or `windows`; in
  windows mode no key is required. `HttpClientHandler.UseDefaultCredentials`.
  About shows the model from `/v1/jc/info`. MSI property `AUTH`.
- Tests: the request carries no `Authorization` header in windows mode;
  settings validation; egress guards unchanged.

### Phase 4: deploy and verify (Size: S)
- `Deploy/README.txt`: install the gateway on IIS (or as a service), its
  TLS certificate, the Kerberos SPN, the admin's first password, the MSI
  command for windows mode, and acceptance lines.
- Evals run through the gateway (fake mail only); results in
  `docs/evals/results.tsv`.

## Decision log
| Decision | Chosen option | Why |
| --- | --- | --- |
| (pending) Gateway or config server | B recommended | Only B keeps the key off PCs; the request is to control the key |

## Not yet specified
- Whether the PCs and the server are in one Windows domain (decides Windows login).
- Where the server runs (IIS on a Windows Server is assumed).
- Phase 4: the SPN and certificate steps depend on the company's IT; written
  as instructions, done by IT.

## Always / Never
- Always: HTTPS only; no request or mail content stored or logged by the
  gateway; the key never sent to a PC or shown in full on the page; the
  current key mode keeps working.
- Never: usage tracking, quotas, metering, per-user blocking, analytics; a
  second AI provider; changes to the agent's prompts or tools.

## Progress
| Phase | Status |
| --- | --- |
| Design | awaiting the owner's decisions |
