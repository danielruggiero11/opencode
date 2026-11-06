# OpenCode ServiceNow Provider — Instance Setup

Single source of truth for standing up the opencode ServiceNow provider on a fresh instance.

Full automation is **not** achievable on current releases. The process is three phases:
**script → manual UI → script**.

---

## What the provider calls

```
POST {instanceURL}/api/now/oneextend/scripted/setup_and_execute
Auth: Basic (username:password)
Body: {"mode":"sync","executionRequests":[{"capabilityId":"<cap sys_id>","payload":{"userprompt":"..."}}]}
```

Response text is at `result.capabilities[<capabilityId>].response`.

The provider needs exactly four things: `instanceURL`, `username`, `password`, `capabilityId`.

---

## Phase 1 — Script: unlock the model (Global scope)

Run `scripts/unlock_opus_in_skill_kit.js` in **All > Scripts - Background** (scope: Global).

This is the critical automated piece. Premium models (all Opus tiers) ship with
`usage_mode=restricted` on `sys_generative_ai_model_config`, which hides them from the
AI Skill Kit model picker. The script sets:

| Field | Value |
|---|---|
| `usage_mode` | `none` |
| `availability_at_instance` | `true` |
| `max_tokens` | bump (e.g. `400000`+) |

Use `setWorkflow(false)` on the update — business rules will otherwise revert
`usage_mode` back to `restricted`.

---

## Phase 2 — Manual: create the skill in AI Skill Kit

This cannot be scripted (see "Why the manual step is unavoidable" below).

Navigate to **Now Assist Admin > Skill Kit** (or search "AI Skill Kit") and create a new skill:

1. **Select the model** — the Opus model unlocked in Phase 1.
2. **Prompt type: API Passthrough.**
3. **Finalize the prompt** — the passthrough prompt must be saved/finalized before publishing.
4. **Set output tokens.** Defaults to **500**, which silently truncates every response.
   Raise it (e.g. `100000`). Also raise max request tokens (e.g. `899750`).
   This must be done here in the UI — the underlying table is not writable from
   Global scope or REST (see below).
5. **Security scoping / restrict access — add `snc_internal`.** Without this role on the
   skill's access config, external invocation is blocked by ACL enforcement
   (`skillAclInvocationMode: ENFORCE_ACL_STRICT_MODE`).
6. **Publish the skill.**
7. **Activate the skill** in **AI Admin** (separate from publishing — both are required).

Skipping publish + activate produces a call that passes ACL checks but returns
`status: error`, `errorCode: 100004`, with an empty error string. That error means
"not published/activated," not a model failure.

Note the capability `sys_id` from the record URL — that is the `capabilityId`.

---

## Phase 3 — Script: timeouts and properties (Global scope)

Run `scripts/configure_manual_skill.js` in **Scripts - Background** (scope: Global),
with `CAP_ID` set to the capability sys_id from Phase 2.

| Setting | Table / Location | Value | Why |
|---|---|---|---|
| `timeout_sec` | `one_api_service_plan_feature` | `300` | Default 60s kills long generations. Read live per-execution — no restart needed. |
| `sn_generative_ai.custom.skill.cap.max_token` | `sys_properties` | `999750` | Default `1000` is far too low for custom skills. |

Timeout lookup chain:
`sys_one_extend_capability` → `one_api_feature` (name = capability sys_id) →
`one_api_feature_provider` → `one_api_service_plan_feature.timeout_sec`.

On UI-created skills the `one_api_feature.name` may not equal the capability sys_id;
the script falls back to matching `one_api_feature_provider.name` on `APIPassthrough*`.

---

## Verify

```powershell
$inst = 'https://INSTANCE.service-now.com'
$cred = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes('admin:PASSWORD'))
$body = '{"mode":"sync","executionRequests":[{"capabilityId":"CAP_SYS_ID","payload":{"userprompt":"Say hello in one sentence."}}]}'

Invoke-RestMethod -Uri "$inst/api/now/oneextend/scripted/setup_and_execute" `
  -Method Post -ContentType 'application/json' `
  -Headers @{Authorization="Basic $cred"} `
  -Body $body | ConvertTo-Json -Depth 100
```

Expect `result.status = completed` and
`result.capabilities.<capId>.status = success` with a `response` string.

---

## opencode config

In `~/.config/opencode/opencode.jsonc`. Keep multiple ServiceNow instances as
**separate provider keys** — do not overwrite a known-good one.

```jsonc
"servicenow-demo": {
  "name": "ServiceNow Demo (Opus 5)",
  "npm": "@opencode-ai/servicenow-provider",
  "options": {
    "instanceURL": "https://INSTANCE.service-now.com",
    "username": "admin",
    "password": "PASSWORD",
    "capabilityId": "CAP_SYS_ID"
  },
  "models": {
    "claude-opus-5": {
      "name": "Claude Opus 5 (via Now Assist)",
      "limit": { "context": 128000, "output": 100000 }
    }
  }
}
```

### What `limit.output` actually does

It is **never sent to ServiceNow**. `provider/servicenow/index.ts` builds only
`{capabilityId, payload:{userprompt}}` and ignores `maxOutputTokens` entirely.
The real output ceiling is the skill's output-token setting from Phase 2.

It still affects two local behaviours:

- `session/overflow.ts:16-19` — auto-compaction threshold is `limit.context - maxOutputTokens`.
- `provider/transform.ts:871,877,1087` — thinking budget derives from `limit.output`
  (Anthropic-native providers only; not this one).

Relevant chain if you need it: `provider/transform.ts:1240`
(`min(limit.output, outputTokenMax)`) → `session/llm/request.ts:129` →
`session/llm/native-request.ts:140` (`maxTokens`).

### Truncation is silent

opencode maps `finishReason` in `session/llm/ai-sdk.ts:21-115`. A `length` finish is
recorded but **not retried and not errored** — you get partial text. The ServiceNow
provider doesn't surface a `finishReason` at all, so a truncated skill response is
indistinguishable from a normal completion. This is why the 500-token default in
Phase 2 is dangerous.

---

## Why the manual step is unavoidable

### The prompt-config table no longer exists

On Yokohama-era instances the model + token config lived in
`sn_nowassist_skill_prompt_config`. On current releases that table is **gone**, confirmed
three ways:

- `GlideRecord('sn_nowassist_skill_prompt_config').isValid()` → `false`
- absent from `sys_db_object` (only `sn_nowassist_skill_config*` variants exist)
- REST returns `"Invalid table sn_nowassist_skill_prompt_config"`

A script-created capability without that config fails at execution with
`"Plan invalid or not created"` — OneExtend cannot build an execution plan.

The replacement table was not identified. Candidate references to
`sn_nowassist_skill_config` worth investigating if this is revisited:
`sn_ns_skill_config_detail`, `sn_nowassist_m2m_prompt_header`,
`sn_ns_config_m2m_skill`, `sn_nowassist_skill_config_type`.

### Approach B (direct LLM invocation) is dead on current releases

The documented workaround was a Scripted REST API wrapping
`GlideGenerativeAIController`. A probe running **inside** the `sn_generative_ai` scope
(confirmed via `gs.getCurrentScopeName()`) found every candidate class undefined:

```
GlideGenerativeAIConfig       undefined
GlideGenerativeAIController   undefined
GenerativeAIConfig/Controller undefined
GlideLLMConfig/Controller     undefined
GlideGenAIConfig/Controller   undefined
GlideGenerativeAIRequest/Response undefined
matchingGlobals: []
```

Scope was never the problem — the API is not present in this build. Do not retry this
path without first re-probing.

Caveat: the same probe reported `OneExtendUtil` as `undefined` even though it exists as
a Script Include. Scoped Rhino resolves Script Includes lazily, so `typeof` is
unreliable for those. It *is* reliable for `Glide*` Java classes, which are injected
into the scope's global object.

Also note: `sys_ws_definition` records created from Global scope get namespace `snc`,
not the app scope. Setting `sys_scope` explicitly is required — the Background Scripts
scope selector alone is not sufficient, and the platform-level scope picker does not
change background-script execution scope.

---

## Record chain (current releases)

What the UI creates. Table 4 from the old runbook (`sn_nowassist_skill_prompt_config`)
no longer exists.

| # | Table | Key fields | Notes |
|---|---|---|---|
| 1 | `sn_nowassist_skill_family` | `name` | Grouping |
| 2 | `sys_one_extend_capability` | `name`, `type=skill`, `external=true`, `active=true` | sys_id = `capabilityId` |
| 3 | `sn_nowassist_skill_config` | `skill_id` (document_id → capability), `skill_table=sys_one_extend_capability`, `state`, `skill_family` | Uses `skill_id`, **not** `capability` |
| 4 | *(unknown)* | model ref, output/request token limits | Replaced the removed prompt-config table |
| 5 | `one_api_feature` | `name` | Feature record |
| 6 | `one_api_feature_provider` | `name`, `feature`, `active` | `feature_service` / `feature_service_factory` on newer releases |
| 7 | `one_api_service_plan_feature` | `feature`, `service_plan`, `timeout_sec`, `active` | Timeout lives here |

### Schema drift between releases

**Yokohama-era (e.g. pulsecheck):**
- `sn_nowassist_skill_config` had a `capability` reference field
- also had `prompt_display`, `api_passthrough_model`, `max_response_tokens`, `max_token`
- `one_api_feature_provider` had a `provider` reference
- `one_api_feature.name` was human-readable

**Current (e.g. democrmfalectriau164090):**
- `sn_nowassist_skill_config` uses `skill_id` + `skill_table`
- none of the prompt/token fields exist on `skill_config`
- `sn_nowassist_skill_prompt_config` removed entirely
- `one_api_feature_provider` uses `feature_service` (script include) + `feature_service_factory`

Any script touching these must guard with `isValidField()` / `isValid()`.

---

## Scripts

| Script | Purpose | Scope |
|---|---|---|
| `scripts/unlock_opus_in_skill_kit.js` | **Phase 1.** Unlock premium models. | Global |
| `scripts/configure_manual_skill.js` | **Phase 3.** Timeout + token limits + properties for a UI-created skill. | Global |
| `scripts/increase_skill_timeout.js` | Bump `timeout_sec` on `APIPassthrough*` skills. | Global |
| `scripts/setup_opencode_provider.js` | Full-automation attempt. **Fails** at the prompt-config step. Kept for reference only. | Global |
| `scripts/cleanup_orphaned_records.js` | Delete records from failed setup attempts. | Global |
| `scripts/diagnose_skill.js` | Dump skill records, compare against working OOB skills. | Global |
| `scripts/explore_skill_schema.js` | Schema exploration. | Global |
| `scripts/create_opus_direct_api.js` | Approach B. **Non-functional on current releases.** | — |

Deleting a `sn_nowassist_skill_config` record is blocked by business rule
*"Abort deletion of skill config"* — REST delete fails; use a background script.

---

## Instance notes

| Instance | Status |
|---|---|
| `pulsecheck.service-now.com` | Yokohama-era. Original working setup. Credentials expired (401). |
| `democrmfalectriau164090.service-now.com` | Current release. Working via UI-created skill `Opus5Passthrough` (cap `20fcb4362b130b90a4a3ff886e91bf1d`, skillConfigId `30fcf4362b130b90a4a3ff886e91bfce`). Models available: Opus 4.6/4.7/4.8/5, Sonnet 4.5/4.6/5, Fable 5, Haiku 4.5. |

### Outstanding cleanup on democrmfalectriau164090

Dead Approach-B REST API records:
- `sys_ws_definition` `7f32bccb2b5b0f90a4a3ff886e91bf62` + `sys_ws_operation` `8c42b80f2b5b0f90a4a3ff886e91bf2e` (namespace `sn_generative_ai`; operation script was overwritten with a diagnostic probe)
- `sys_ws_definition` `2e9feccb2b1b0f90a4a3ff886e91bf7c` + `sys_ws_operation` `2e9f2ccf2b1b0f90a4a3ff886e91bfb6` (namespace `snc`)

Orphans from the failed full-automation attempt (need a background script, REST delete is blocked):
- `sys_one_extend_capability` `2c75e8cb2b570f90a4a3ff886e91bf42`
- `sn_nowassist_skill_config` `2475e8cb2b570f90a4a3ff886e91bf56`

---

## Known limitations

1. **Data Privacy scanner caps input at ~128K tokens** regardless of model capacity.
   Not fixable at config level. See [token-limits-data-privacy.md](token-limits-data-privacy.md).
   These properties were tested and did **not** help:
   `sn_generative_ai.genAI_privacy_handshake`, `privacy_sdh_support_genAI`,
   `identity.agent.role_masking.enabled`.
2. **Silent truncation** — no `finishReason` surfaced by the provider.
3. **No streaming** — OneExtend is synchronous; the provider simulates streaming.
4. **`usage_mode` reverts** unless updated with `setWorkflow(false)`.
5. **Schema drift** across releases; always guard field access.
