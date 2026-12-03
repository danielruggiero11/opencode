# Browser- and shim-based provider findings

Reference material for the `cdp-web`, `cdp` and `servicenow`
providers. These are root causes that were expensive to find and are not
obvious from the code. Read on demand; do not inline into `AGENTS.md`.

## ServiceNow GenAI Controller

### Appended language instruction

The Controller appends `"Generate the response in language English. Do not
return any translation."` to every prompt. Models sometimes treat it as a real
task and derail. `servicenow/index.ts` passes `SN_PREAMBLE` (an
`<environment_notes>` block) through the shim `preamble` option to mark the line
as fixed platform boilerplate.

### Template engine strips balanced braces

The Controller's `setup_and_execute` capability renders `userprompt` through a
Jinja-style engine (`{{ }}`, `{% %}`, `{# #}`) **before the model sees it**, so
balanced constructs in file content resolve to empty. Reading or editing
Jinja/Handlebars templates then fails because the model's `oldString` never
matches disk.

This is the Controller's capability layer — not the Read tool, not the shim, not
model hallucination. The user cannot change the capability.

Fix: `shim/braces.ts` `deTemplateBraces` inserts a zero-width space between each
marker's two characters on the way out, so the engine no longer tokenizes them;
`stripZeroWidth` removes zero-width characters from the response on the way in.
Robust to the model dropping the marker. Wired through the shim `escapeBraces`
option; kill switch `SN_ESCAPE_BRACES=0`.

### Shell quoting is PowerShell

The bash tool executes through PowerShell on Windows hosts. PowerShell's escape
character is a backtick, so `\"` ends the string early and fails **silently** as
a different string. `SN_PREAMBLE` carries a shell/quoting block: prefer writing
a `.py`/`.js` file, otherwise single-quote the outer string, never `\"`. This is
model behavior, not an opencode bug — the tool passes the command faithfully.

## Tool-call parsing on text-shim providers

Providers that transport tool calls as plain text (ServiceNow,
`cdp`, `cdp-web` DOM path) receive JSON that the chat pipeline has mangled.

- `shim/repair.ts` holds the shared repair ladder: `repairJsonLines`
  (path-aware backslash repair) then `reconstructToolCalls` (field extraction and
  re-encode). `shim/parse.ts` applies it before giving up.
- `edit` and `write` are the tools that break, because they alone carry Windows
  paths plus multi-line code bodies.
- Unrecoverable or truncated calls are dropped and surfaced as text rather than
  emitted invalid. Emitting invalid calls previously produced misleading
  `Missing key at ["content"]` errors.
- Reconstruction is shape-driven (`"key":` boundaries), not character-driven,
  because character-level quote repair is undecidable.
- Claude-family models sometimes ignore the JSON format and emit their native XML
  tool calls (`invoke`/`parameter` blocks, optionally `antml:`-prefixed inside a
  `function_calls` wrapper). `shim/parse.ts` executes those as a fallback. The
  XML has no call id, so one is generated, and parameter values are typed
  against the tool's input schema (string properties stay raw text, others are
  JSON-decoded). The prompt also tells the model not to use XML.
- The model also emits a fused variant with the tool name in the tag
  (`invoke_grep` ... `/invoke_grep`, observed live on `servicenow55`). Because
  it is a malformed guess, it executes only when the block starts its own line,
  names a tool offered on that request, and uses only that tool's parameter
  names. Any invoke block inside a ``` fence is treated as a quoted example and
  stays text. An XML-shaped reply that still matches nothing logs
  `service=shim XML tool call intended but unrecoverable` instead of ending the
  turn silently.
- Core fails a step that starts the same tool id twice (`Duplicate tool input
  start`), and the model sometimes reuses its short ids in one reply (observed
  live: `g1, g2, g1`). `parseResponse` gives a repeat a unique `_N` suffix and
  logs `service=shim renamed ... duplicate tool call id(s)`.
- A valid call with the wrong `type` but a real `name` (observed live:
  `{"type":"subagent","name":"subagent",...}`) is rejected with feedback, not
  dropped. `shim/parse.ts` emits it with `rejected: true` and a non-JSON
  diagnostic as its `input`; core's AI SDK bridge fails it as malformed
  (`tool-input-error`), returns the diagnostic to the model, and continues the
  turn so the model can reissue it. Each rejection logs `service=shim rejected`.
  `shim/prompt.ts` replays a non-JSON input as a string so the retry step does
  not throw. A non-`tool_call` `type` with no `name` is still treated as the
  tool name and executed.
- Leading prose ends at the first line that opens a JSON object or invoke block,
  not at the first `{`, so inline JSON snippets in a report are not cut off.
- Regression coverage: `test/shim-parse-repair.test.ts` in this package.

The WebSocket path does not need repair — SignalR frames carry properly escaped
JSON, so it uses the clean parser directly.

## M365 Copilot (`cdp-web`)

### HTML markup is sanitized in both directions

`edit`/`write` on files containing markup (`<script>`, JSX, XML) failed on both
web engines. Copilot's chat pipeline strips raw tags from text sent **in** and
from the model's response **out**, so `oldString` never matched. Proven from raw
WS frames.

The fix is a three-part round trip:

1. **Encode out** — `html-escape.ts` `escapeHtmlPayload` entity-escapes tool
   result values. Entities are not tags, so the sanitizer passes them through.
   Toggle with `CDP_WEB_HTML_ESCAPE=0`.
2. **Instruct** — a markup-encoding block in the preamble plus a per-result
   reminder appended only when escaping changed the payload.
3. **Decode in, to a fixed point** — Copilot double-escapes (`&lt;` becomes
   `&amp;lt;`). `driver-ws.ts` `decodeHtmlEntities` loops to a fixed point
   (bounded at 5) so any residual depth collapses. A single pass leaves one
   level and reproduces the mismatch.

Known limitation: a file whose literal content is an HTML entity is
over-decoded.

### Word Online engine

A `-word` model-id suffix drives the Copilot pane embedded in a Word Online
parking doc, routing through Word's token allocation. Requires a `wordUrl`.

- `client.ts` `defaultSessionId` routes driver calls into the Copilot OOPIF; the
  `""` sentinel forces top frame, and the m365 engine never sets it, so that
  path stays byte-identical.
- `driver-ws.ts` `enableWsCapture(client, {allSessions})` enables Network on
  every attached and late frame so the Chathub socket inside the OOPIF is seen.
- **Persona fix**: the Word surface pins `gpts: [{id:"WordDraftingAgent"}]` and
  `localPluginAllowedHost:"document"` on the outgoing `type:4 target:"chat"`
  invocation — a service-layer agent persona that sits under our prompt and
  refuses agentic work. `installEnvelopeRewrite()` monkeypatches
  `WebSocket.prototype.send` inside the OOPIF to rewrite every outgoing chat
  invocation: `gpts` to `bizchat-as-gpt-scenario`, drop
  `localPluginAllowedHost`, force `tone:"Claude_Opus"`.
- **Surface masquerade** (default ON; `CDP_WORD_MASK_SURFACE=0` opts out): the
  envelope also identifies the *host* as Word (`source:"word"`,
  `clientInfo.{clientPlatform:"web", clientAppName:"MetaOS",
  clientEntrypoint:"word"}`). The backend appears to derive a fallback
  surface-persona from that cluster, which resurfaces on some turns as a
  "different environment" refusal that resending instructions cannot beat. The
  rewrite restages it as general chat — `source:"officeweb"`,
  `clientPlatform:"mcmcopilot-web"`, `clientAppName:"Office"`,
  `clientEntrypoint:"mcmcopilot-officeweb"`, plus `ProductCategory:"Chat"` and
  `productEntryPoint:"ChatPanel"` — on both `clientInfo` and
  `message.clientInfo`. Billing is believed to follow the connection's access
  token (Word allocation) rather than this `source` string; unverified, so check
  token spend if the allocation matters.
- The patch stores its config on `window.__cdpEnvWordCfg` and re-reads it per
  send, with a `VERSION` guard and a saved `__cdpEnvWordOrigSend`. Word tabs are
  never closed and a prototype patch survives new chats and opencode restarts, so
  a baked-in literal behind a boolean guard would pin a stale flag forever.
  `stale-needs-reload` means a pre-versioned patch wrapped `send` without saving
  the original — reload the tab.
- **Tab affinity**: `affinity.ts` persists `sid` to `targetId`; CDP target ids
  are browser-lifetime stable, so records survive a restart. `resumeInPlace`
  makes a resumed session continue the pane's current conversation instead of
  clicking New Chat, which previously wiped whatever the user had navigated to.
  On resume only the newest user turn is sent, since the pane already holds the
  preamble and prior turns.
- Word conversations are ephemeral — there is no CDP handle to reopen a specific
  one, so recovery is manual. Document-backed recovery was dropped for this
  reason.

### SignalR frames

- Delimiter is `\x1e`.
- Type 1 = streaming update (`target: "update"`, `messages[].text`), type 2 =
  invocation complete, type 3 = done, type 6 = keepalive.
- Completion: `isLastUpdate: true` on a type 1 starts a 2s settle timer that new
  bot text frames reset; a type 2 frame resolves immediately. The settle buffer
  prevents premature resolution when Copilot streams commentary and tool calls
  as separate segments.
- Skip bot messages with `messageType` of Progress, Suggestion,
  HintInvocation, or ReferencesListComplete; skip `contentOrigin` of
  EarlyProgress, SuggestionsProviderService, or ExtensibleHintGenerator.
- Arm capture **before** `sendPrompt` (`beginResponseCapture`). Capture used to
  start after send plus the conversation-id wait, and a fast reply could
  complete inside that window and be discarded, hanging until the idle timeout.

### UI selectors

Two UI variants co-exist:

- **New** — temporary chat is a standalone toggle (`button[aria-label="Temporary
  chat"]`, `aria-pressed`); new chat is a sidebar link (`a[aria-label="New
  chat"]`); no `data-testid` attributes.
- **Legacy** — split button (`[data-testid="newChatSplitButton"]`) then dropdown
  then `[data-testid="newPrivateChatButton"]`.

Model selection is nested: top-level radio items are Auto / Quick response /
Think deeper; provider submenus (`role="menuitem"`) are GPT and Claude; Opus and
Sonnet are radio items inside the Claude submenu. Only those two appear under
Claude. `expandProviderSubmenu()` handles the nesting.

In Word, "New temporary chat" has no standalone button — it is a menuitem inside
the `#moreButton` flyout (aria-label "Open Copilot chats and more"), and the
trigger toggles, so never click it blindly.

**Do not drive the flyout off `aria-expanded`.** The attribute is accurate (it is
not stale — verified live), but it is the wrong signal, because "expanded" does
not mean "the rows you want are rendered":

- Clicking a **family** row does *not* close the flyout, it opens a submenu —
  and even `Auto` has children (`Quick Response` / `Think Deeper`). So on arrival
  the flyout may already be open, parked on some submenu.
- Only **leaf** selection closes the flyout.
- After a close+reopen the rows need well over 900 ms to re-render, so
  `aria-expanded === "true"` plus a fixed sleep yields spurious `not-found`.

Gate on the **count of visible `[role="option"]` rows** instead
(`wordOpenPicker` / `wordShutPicker` / `wordWaitLeaf` in `driver-word.ts`), and
wait for the specific row before clicking it.

The Word pane's model picker is a *different control* from the M365 one above:
neither `#gptModeSwitcher` nor `[data-testid="overflow-menu-button"]` exists, so
`setEffort()` / `clickRadioItem()` cannot drive it. It is a Fluent
CapabilityPicker nested in the same `#moreButton` flyout, and **every row is
`role="option"`, not `menuitem`/`menuitemradio`** — role-filtered scans miss it
entirely and wrongly conclude the picker is absent. Verified live (Oct 6 2026):

```
[role="menu"]
  div#m365-menurNN role=option aria-haspopup=menu   -> "Auto" | "Claude" | "GPT"
    (submenu) div role=option aria-selected=true|false
                -> "Claude Opus 5.5" | "Claude Sonnet 5"
```

`wordSelectModel()` drives it in four phases: wait for `#moreButton` to exist
*and be laid out*, open the picker, click the family row, wait for and click the
leaf, then **verify** via `aria-selected` — retrying the whole pass up to 3
times. Match the family row on its **first line only** (once its submenu opens,
that row's `innerText` becomes `"Claude\nClaude Opus 5.5"`) and match the leaf by
prefix so the vendor's version suffix can drift.

The verification phase is not optional. A click against a still-booting pane
reports success and silently leaves the pane on **Auto**, and an Auto turn does
not tool-call. The readiness wait matters for the same reason: `#moreButton` can
be present at `0x0` before ribbon layout, and `.click()` on a zero-box node
no-ops while returning success. Only leaf rows carry `aria-selected`, and nothing
exposes the active model before the submenu is open, so there is no cheap
"already correct, skip" check — verification requires reopening the picker.

It is called from the Word init branch after the new/temp-chat click (which
re-renders the pane and resets the picker) and before `installEnvelopeRewrite`.
It stays **inside** the `isInitial || !session.initialized` guard deliberately:
the selection belongs to the pane's current conversation and does not drift
between turns, the verified path costs seconds plus visible menu flashes, and the
two cases that genuinely reset the picker (new/temp chat, lost frame →
`initialized = false`) both re-enter that block anyway. Non-fatal: on any miss it
logs and proceeds with whatever the pane had selected. This is belt-and-braces
with the `tone:"Claude_Opus"` stamp, which on its own does not reliably enable
tool calling.

### Debugging a Word turn that loses tool calling

Use `word-record.mjs arm` (temp dir) — it wraps `WebSocket.send` *outside*
opencode's rewrite, so dumped envelopes are **pre-rewrite** (what Word intended),
and `window.__cdpEnvRewriteCount` reports whether the rewrite itself fired. Arm
via `Page.addScriptToEvaluateOnNewDocument` and persist captures to
`localStorage`: a one-shot `Runtime.evaluate` recorder dies whenever opencode
creates a new tab (it does so when the current one is dirty) or a new chat
re-renders the pane, which previously meant failing turns captured nothing.

Ruled out as causes (do not re-investigate without new evidence):

- Frame/realm loss — composer session id is stable across New-chat and
  model-select clicks, the marker survives, and the `send` prototype patch
  survives.
- Rewrite not installed or matcher not matching — observed live with
  `__cdpEnvRewrite` present and `__cdpEnvRewriteCount` at 15.
- The model-picker selectors themselves.

Still open: local plugin / canvas-tool registration
(`EnableLocalPluginSynchronization`) may complete on a warm pane but not a
freshly opened one, and the new-chat click may reset a server-side conversation
property that the warm case already holds. Diffing a cold-pane envelope against a
warm one is the way in.

### Word drops into chat-assistant mode (UNRESOLVED)

A Word turn sometimes returns prose with no tool call, and from that point the
conversation stays degraded — later turns deny having tools at all. **Root cause
is not known.** This section records what the evidence rules out, so the same
dead ends are not re-walked.

Two runs in the same directory (`OneDrive\Scripts\converge`), same
`opus-word-temp`, same new TEMPORARY chat, same verified Opus, zero attachments
on turn 1, same `in=1391` on turn 1 — i.e. identical up to and including the
first send:

| log | turn 1 | outcome |
| --- | --- | --- |
| `2026-10-07T024945` try 1 | `in=1391 out=601` | no tool call at all |
| `2026-10-07T024945` try 2 | `in=1391 out=43` | tool call; failed on turn 2 (`in=2877 out=581`), denial on turn 3 (`in=10`) |
| `2026-10-07T124932` | `in=1669 out=43` | 32 tool calls over 30+ turns, ~45k cumulative, never failed |

Identical bytes in, `out=601` (prose) vs `out=43` (tool call) minutes apart.
User-reported failure points range from turn 1 to ~30k to ~150k tokens, so the
fault is **probabilistic per turn**, not a state established at turn 1. A
pre-opened (warm) pane has also failed at least once.

Ruled out — do not re-investigate:

- **Contract/preamble decay.** The working run tool-called correctly on deltas as
  small as `in=13` at 30+ turns deep. Nothing had decayed.
- **`in=` size as a symptom.** A small `in=` on a continuation turn is *normal*
  (the server holds history). `in=13` appears all over the working run.
- **Delta framing / `formatDeltaMessages` skipping the `assistant` role.** The
  working run uses the identical framing on tool-result-only deltas.
- **`reminderTokenInterval`.** Keyed on cumulative tokens, but the failure has no
  relationship to token count. Cannot fire usefully.
- **The resume path (`resumedExisting`).** Every failing run above was a fresh
  temp chat; that branch never executed.
- **Model selection and the envelope rewrite.** `wordSelectModel: verified
  "Claude Opus" selected` and a climbing `__cdpEnvRewriteCount` were true on
  every failing turn. The model-picker race was a real but **orthogonal** bug.
- **Pane warmth** as a cause (it may still be a probability shifter, untested).

Also known: re-asserting the instructions mid-conversation does **not** recover
it. Pointing the model at its own successful tool call two turns earlier does not
recover it either. So a reactive "re-send the contract and retry the turn" fix
will not work — the degradation is sticky and server-side. The only recovery
shape consistent with the evidence is a fresh chat with replayed context, which
is a substantial change and undesigned.

Open questions: whether `out=` magnitude reliably separates drift-prose from a
legitimate prose answer (needed for any detection), and whether failures near
~150k are a *second*, genuinely context-window-related mode that should not be
conflated with the early random ones.

### Word tab discovery

`findWordTabs` ranks candidates (`wordTabScore`) instead of returning an
unordered filter, because `findUsableTab` takes the **first free** candidate and
`/json` order is arbitrary. Binding a tab with no Copilot pane costs a full
`resolveCopilotFrame` timeout.

Two traps, both encoded in the scorer:

- `/_layouts/15/doc2.aspx` is the **shared** SharePoint Office viewer. Word,
  Excel and PowerPoint use the same path and the same `action=edit`, differing
  only in the `/:w:/` vs `/:x:/` vs `/:p:/` segment and the file extension. A
  path-only match scores a spreadsheet exactly like a document, so sibling Office
  types are rejected first and positive Word evidence (`.docx`/`.docm`, `/:w:/`,
  `word.cloud.microsoft`, `wordeditorframe.aspx`) is required.
- A bare `sharepoint.com` substring match is far too broad — the OneDrive file
  list and site home pages match while hosting no Copilot pane. `sharepoint.com`
  alone is no longer sufficient.

`officeapps.live.com` also serves oauth/token endpoints, so it only counts when
the URL names a document or is under `/we/`. Mode preference is
`action=edit` (100) > unknown (50) > `view`/`default`/`embedview` (20): several
tabs can point at the same document, and a stale read-only one is not reliably
drivable.

### Mid-session reauth without a redirect

Copilot can invalidate auth with no URL change: the composer stays mounted and
enabled, the URL stays on `/chat`, but a `[role="alertdialog"]` overlay blocks
the page. An embedded `login.microsoftonline.com/savedusers?...idpflag=proxy`
iframe is corroboration only — **not** a standalone trigger, since silent SSO
also uses it. After Continue is clicked a login popup opens as a separate
browser target (type `"page"`, URL containing `login.microsoftonline.com` or
`login.live.com`); auth is complete only once that target disappears from
`/json/list`.

If the user closes the tab opencode was driving, re-bind via `ensureBoundSession`
rather than re-resolving the frame on a dead client.

### Operational notes

- Copilot's input limit is 128K characters; tool results are truncated to fit
  (100K budget, 80K per single result).
- `task` is stripped from the advertised tools for subagents **and** hard-blocked
  at the emit loop, since a model that saw it on an earlier turn can still emit
  one. Subagent detection is by prompt signature, not the `temporary` flag.
- Token accounting is cumulative per session: CDP sends only a delta each turn
  because Copilot keeps history server-side. Totals are persisted so a resume
  after restart does not restart the counter at zero.
- Port 9224 for web, 9223 for the desktop app.

## Python venv for spawned commands

Setting `PYTHON_VENV=<venv root>` makes every bash-tool command run with the
venv's `Scripts`/`bin` prepended to `PATH` and `VIRTUAL_ENV` set
(`packages/core/src/tool/bash.ts` `venvEnv()`). Inert when unset. A spawned shell
does not inherit an interactive `activate`, which only mutates the interactive
session's PATH.

**Windows PATH casing matters.** A native Windows launch inherits `Path`, and the
spawner merges `{ ...process.env, ...ourEnv }`. Hardcoding the key as `PATH`
produced **both** `Path` and `PATH` in the child environment, where
`CreateProcess` resolved the collision ambiguously — the system `Path` won and
the venv prepend was silently ignored. `venvEnv()` writes to the exact existing
key casing so there is only ever one PATH entry.

`PYTHON_VENV` may arrive unexpanded because Windows stores it as `REG_EXPAND_SZ`,
so `%VAR%` and `$VAR` tokens are expanded before use.
