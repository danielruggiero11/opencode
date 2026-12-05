# ServiceNow Provider

`index.ts` is a thin transport for the ServiceNow Now Assist (OneExtend) API. It owns
only the HTTP call, response unwrapping, and retry policy. Prompt serialization,
tool-call parsing, and streaming are owned by the shared shim in `../shim/`.

## Instance setup — single source of truth

Do **not** document instance configuration here. The authoritative runbook is:

```
C:\Users\drugg\OneDrive - ServiceNow\Projects\ServiceNow MCP\docs\runbooks\turnkey-opencode-setup.md
```

It covers the four phases required to stand up a fresh instance (unlock the model,
create the skill in AI Skill Kit by hand, configure capability timeout and token
properties, raise the transaction quota), the record chain across releases, the schema
drift between Yokohama-era and current instances, and the known limitations.

If instance behavior changes, update the runbook — not this file.

Two details worth knowing without opening it, because they explain failures that look
like client bugs:

- **There are two independent timeout ceilings**, both currently `900` s:
  `one_api_service_plan_feature.timeout_sec` (capability) and the `sysrule_quota`
  catch-all `max_duration` (platform transaction). Whichever is lower wins.
- **A skill can have more than one plan-feature record.** Match the `planId` in the error
  payload against `one_api_service_plan_feature.service_plan` to find the one that
  actually fired; raising a same-named sibling record does nothing.
- **The two ceilings report differently.** A quota kill arrives as a top-level rejection
  indistinguishable from an ACL failure. A capability timeout arrives as a *populated*
  capability with `An execution timed out with timeout of N MILLISECONDS` and a null
  `result.message`. Both are separated by message match in `isTimeout` and routed into the
  retry ladder.

## Boundaries

- `index.ts` builds a `ShimTransport` and hands it to `ShimLanguageModel` from
  `../shim/model`. It never constructs AI SDK parts or parses tool calls itself.
- `../shim/prompt.ts` owns the system prompt, including the `<tool_use_instructions>`
  block and the turn-ending semantics that stop the model narrating an action without
  emitting the call.
- `../shim/parse.ts` extracts tool calls from raw model text and captures any leading
  prose via `leadingProse`.
- `../shim/model.ts` emits that leading prose as a text part before tool-call parts in
  both `doGenerate` and `doStream`.

## "My tools aren't working" (Dec 2-3 2026)

Symptom: the model asks the user "Tools not responding" even though every tool works.
Cause: the model wrote its calls in Claude's native XML format, which expects each result
right after the call. Nothing comes back mid-reply here, so it kept writing past its calls,
saw no results, and concluded the tools were broken, all in ONE reply (one held 154 calls
and three such questions). The calls then ran afterwards, against results it never saw.

Two fixes were built:

1. **Prompt rule (ON).** `../shim/prompt.ts` now says there is no streaming or
   mid-response execution, results arrive in the next message, so stop writing after the
   calls and never conclude tools are broken.
2. **Runaway XML trim (BUILT BUT OFF).** `firstInvokeGroup` in `../shim/parse.ts` keeps
   only the first group of XML calls and drops everything after it. The prompt rule
   alone did NOT stop the symptom (still seen Dec 4 2026), but the trim stays off: the
   first batch of a 104-call reply may be only a few calls, so cutting could discard
   most of the model's useful work. Under investigation; raw reply text is not stored
   anywhere yet, which is what's needed to decide where a cut belongs. Turn it on with
   `SHIM_TRIM_RUNAWAY_XML=1` in the environment that runs opencode.

While off, each reply it would cut logs, in `personal-providers.log`:

```
ERROR service=shim would trim (SHIM_TRIM_RUNAWAY_XML off) runaway XML reply: first group has N of M call(s)
```

A group ends at a closing `</function_calls>` tag or at any prose between two calls. The
first version only cut on prose and missed the worst case: on Dec 4 2026 a 104-call reply
had no prose at all, just batch after batch, and asked "Tools not responding" at call #70.

With `SHIM_TRIM_RUNAWAY_XML=1` the line reads `trimmed runaway XML reply` and only the
first group runs. The session DB stores calls already split into parts, not the raw
reply, so it cannot show where batches or `</function_calls>` tags were.

**Raw reply capture (ON, logging only).** Every reply that contains XML calls is saved
unsplit to `<log dir>/shim-raw/<timestamp>-xml-<N>-calls.txt` (beside
`personal-providers.log`), and its `recovered N XML invoke tool call(s)` line ends with
`(raw: <path>)`. Only the newest 100 files are kept; nothing is saved under `bun test`.
Use these to count batches and find where the model first says tools are broken, before
deciding whether and where a trim should cut. Remove `Log.capture` from `../shim/parse.ts`
once the investigation is done.

`../shim/` is shared with the `cdp` and `cdp-web` providers, so changes there affect them too.
The unrelated `../cdp/model.ts` contains a stale copy of an older tool-use block; it is
not on this path and is intentionally divergent.

## Request shape

```ts
{ mode: "sync", executionRequests: [{ capabilityId, payload: { userprompt } }] }
```

No max-tokens field is sent. Any output limit in `opencode.jsonc` is local-only and never
reaches the platform; the real ceiling is the skill's output-token setting. `mode: "sync"`
means the request blocks a ServiceNow transaction thread for the whole generation, which
is the root of the timeout behavior.

## Response handling

Three failure classes, deliberately treated differently:

1. **Top-level rejection** — `result.status === "error"` or empty `capabilities`. Thrown
   immediately as a non-retryable `APICallError` (403). Covers permission/ACL errors and
   invalid capability IDs.
2. **Platform timeout** — same shape as class 1, separated only by a message containing
   `maximum execution time exceeded` or `Transaction cancelled`. Returns `"timeout"` and
   enters the retry ladder. Safe to retry: the transaction was killed mid-generation, so
   nothing was produced and there is no partial write.
3. **Context overflow** — capability error containing `exceeds limit` or
   `DATA_PRIVACY_API_ERROR`. Non-retryable `APICallError` (413). Input is too large; no
   retry helps.
4. **Transient / empty** — any other failing capability status, or an empty/`{}`
   response. Returns `"retry"` or `"empty"` and enters the retry ladder.

Thinking is a free sibling channel: the transport returns
`{ text: cap.response, thinking: cap.thinking_response }`. Only `text` is scanned for
tool calls. Thinking is re-emitted as a `reasoning` part and never replayed into history
by `buildPrompt`.

No `finishReason` is surfaced, so a truncated response is indistinguishable from a normal
completion.

## Retry ladder

Three attempts, engaged by classes 2 and 4 above. The prompt and backoff for each retry
depend on why the previous attempt failed:

| previous failure | prompt | backoff |
| --- | --- | --- |
| `timeout` (incl. hung request) | unchanged | 5 s, then 10 s |
| `retry` / `empty` | + constrained suffix | 3 s |

### Hung requests (`requestTimeoutMs`, OFF by default)

Some requests hang: no reply ever comes. By default core's 300 s `headerTimeout`
(`DEFAULT_TIMEOUT_MS` in `packages/core/src/provider.ts`) catches them and core's own
retry resends; in the Dec 2 2026 log all 9 such hangs recovered that way.

`requestTimeoutMs` (provider or model option in `opencode.jsonc`) is an optional
provider-side cutoff. When set, an attempt with no response headers in time logs `no
response within request timeout, treating as hung` and is retried as a `timeout`. A user
abort is never retried.

Do NOT set it low. A 2-minute default was tried and reverted: across 963 successful
replies (Dec 2-3 2026) the median was 10 s but 15 took over 2 min and the longest 4m43s.
A hung request and a slow real one look identical until they finish (`mode: "sync"`
sends nothing early), so any cutoff under ~5 min kills real answers. Note the longest
real reply is already close to core's 300 s; if real replies start hitting it, raise
`headerTimeout`, accepting that hangs then stall longer.

The constrained suffix ("limit your output tokens and give me just the next action")
targets output-size failures. It is the wrong remedy for a timeout — the request was
killed mid-generation, not rejected for size — and it lengthens the input, so timeouts
replay the original prompt verbatim with a longer, escalating backoff.

### `constrainRetryPrompt`

The suffix is per-instance, gated by the `constrainRetryPrompt` provider option in
`opencode.jsonc` (overridable per model, like `capabilityId`). It is an **opt-out**:
omitting it keeps the suffix, and only an explicit `false` disables it.

When `false`, `retry` / `empty` resend the prompt verbatim — the retry ladder, attempt
count, and backoff are unchanged, so the auto-resend still happens. Yokohama-era
instances needed the nudge; current instances do not and behave better without it.

Note the asymmetry this creates: with the suffix off, attempts 2 and 3 are byte-identical
to attempt 1, so a genuine output-size failure has no mitigation left and will simply
exhaust the ladder.

If all three attempts fail, the thrown error message branches on the last failure so a
timeout is not misreported as an output-size problem.

## Request timing logs

Every transport call gets a short `requestId`, and each attempt writes timing lines to
`personal-providers.log` (`service=servicenow`): `attempt start`, `response headers`
(`headersMs` is effectively generation time, since `mode: "sync"` holds headers until
the model finishes), and `attempt finished` or `attempt failed` (with `aborted` when the
user stopped the step). `retrying` and `all retry attempts exhausted` carry the same
`requestId`. If a session stalls with no `attempt start` line, the delay is upstream of
the transport, not in the Controller.
