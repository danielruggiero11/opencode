import type { JSONSchema7 } from "@ai-sdk/provider"
import { stripZeroWidth } from "./braces"
import { repairJsonLines, reconstructToolCalls } from "./repair"
import { Log } from "../log"

// Parse failures used to be completely silent: an unrecoverable call was
// dropped and surfaced as prose with nothing written anywhere, so the only
// evidence was the user seeing raw JSON in the TUI. Log at ERROR (matching the
// cdp-web convention) so `service=shim` is greppable regardless of level.
const log = Log.create({ service: "shim" })

// Response parsing for the text-based tool-calling shim.
//
// The underlying providers (ServiceNow Now Assist, cdp, ...) are
// text-in / text-out. The model is instructed via the system prompt to emit a
// JSON object when it wants to call a tool. This module detects and extracts
// those tool calls from the raw text response.

// Parsed result of a model response — supports multiple tool calls.
// `rejected` marks a call emitted only so core fails it back to the model; its
// `input` is a diagnostic, not JSON.
export type ToolCall = { readonly name: string; readonly id: string; readonly input: string; readonly rejected?: boolean }
export type ParsedResponse =
  | { readonly type: "text"; readonly text: string; readonly thinking?: string }
  | {
      readonly type: "tool_calls"
      readonly calls: readonly ToolCall[]
      readonly thinking?: string
      // Prose the model emitted before its first tool call. Preserved so a
      // response that both reports findings and acts does not lose the report.
      readonly text?: string
    }

// Tool input schemas by tool name. Optional: without them, XML invoke
// parameters are typed heuristically instead of against the schema.
export type ToolSchemas = Readonly<Record<string, JSONSchema7>>

// Attempts to parse a string as a single tool-call JSON object. Handles
// markdown code fences and both the canonical and the tool-name-as-type formats.
function trySingleToolCall(s: string): ToolCall | null {
  // Strip markdown code fences e.g. ```json\n{...}\n```
  const fenceMatch = s.match(/^```(?:json)?\s*\n?([\s\S]*?)\n?```\s*$/)
  const candidate = fenceMatch ? fenceMatch[1].trim() : s.trim()
  try {
    const parsed = JSON.parse(candidate) as Record<string, unknown>
    // Canonical shape: {"type":"tool_call","name":"<tool>","id":"...","input":{...}}
    if (
      parsed.type === "tool_call" &&
      typeof parsed.name === "string" &&
      typeof parsed.id === "string"
    ) {
      return { name: parsed.name, id: parsed.id, input: JSON.stringify(parsed.input ?? {}) }
    }
    // Wrong `type` with a real `name`, e.g. {"type":"subagent","name":"subagent",...}.
    // Dropping it as prose ended the turn silently, so emit it with a non-JSON
    // input instead: core fails it as malformed and returns this text to the
    // model as the tool error, giving it a step to reissue the call.
    if (
      typeof parsed.type === "string" &&
      parsed.type !== "tool_call" &&
      typeof parsed.name === "string" &&
      "input" in parsed
    ) {
      const id = typeof parsed.id === "string" ? parsed.id : `call_${parsed.name}`
      return {
        name: parsed.name,
        id,
        input: `Invalid tool call format: "type" was ${JSON.stringify(parsed.type)} but must be "tool_call", so this call was not executed. Reissue it with "type":"tool_call" and everything else unchanged. Original call: ${candidate}`,
        rejected: true,
      }
    }
    // Tool-name-as-type variant (seen from text-shim models):
    // {"type":"<toolName>","id":"...","input":{...}} — the tool name is in `type`, there is
    // no canonical `name`. Upstream drops this as plain text so the call never fires. Accept
    // a non-"tool_call" string `type` carrying an `input` field as the tool call.
    if (
      typeof parsed.type === "string" &&
      parsed.type !== "tool_call" &&
      typeof parsed.name !== "string" &&
      "input" in parsed
    ) {
      const id = typeof parsed.id === "string" ? parsed.id : `call_${parsed.type}`
      return { name: parsed.type, id, input: JSON.stringify(parsed.input ?? {}) }
    }
  } catch {
    // not valid JSON
  }
  return null
}

// `repair` is internal: stage 1 below re-enters this function with the repaired
// text and must NOT re-run the ladder, or an unrecoverable payload logs once per
// level of recursion and reports the same failure several times.
export function parseResponse(raw: string, thinking?: string, schemas?: ToolSchemas): ParsedResponse {
  const parsed = parseRaw(raw, thinking, schemas, true)
  return parsed.type === "tool_calls" ? { ...parsed, calls: uniqueIds(parsed.calls) } : parsed
}

// Core dies on a repeated tool id within one step (`Duplicate tool input
// start`), and the model reuses its short ids (observed live: `g1, g2, g1`). A
// repeat gets a `_N` suffix that collides with no other id in the reply.
function uniqueIds(calls: readonly ToolCall[]) {
  const taken = new Set(calls.map((call) => call.id))
  const seen = new Set<string>()
  const result = calls.map((call) => {
    if (!seen.has(call.id)) {
      seen.add(call.id)
      return call
    }
    let n = 2
    while (taken.has(`${call.id}_${n}`)) n++
    const id = `${call.id}_${n}`
    taken.add(id)
    seen.add(id)
    return { ...call, id }
  })
  const renamed = result.filter((call, i) => call.id !== calls[i].id)
  if (renamed.length > 0)
    log.error(`renamed ${renamed.length} duplicate tool call id(s): ${renamed.map((c) => `${c.name}=${c.id}`).join(", ")}`)
  return result
}

function parseRaw(raw: string, thinking: string | undefined, schemas: ToolSchemas | undefined, repair: boolean): ParsedResponse {
  // Defensive: ensure raw is always a string even if upstream typing is bypassed
  if (typeof raw !== "string") {
    raw = raw != null ? JSON.stringify(raw) : ""
  }

  // Zero-width chars MUST be stripped before any JSON.parse. deTemplateBraces
  // (braces.ts) inserts U+200B between doubled braces on the way out, so a tool
  // call ends `}<ZWSP>}`. Brace counting is unaffected (ZWSP is neither brace nor
  // quote) but JSON permits only space/tab/LF/CR as whitespace, so JSON.parse
  // rejects the balanced slice and every structured path misses — silently
  // demoting a complete call into the `_truncated` fallback below. Every shim
  // provider funnels through here, so this is the one correct chokepoint.
  raw = stripZeroWidth(raw)

  // Try the full response as a single tool call first
  const fromFull = trySingleToolCall(raw)
  if (fromFull) return { type: "tool_calls", calls: logRejected([fromFull]), thinking }

  // Collect all tool calls found across lines
  const calls: ToolCall[] = []
  const lines = raw.split("\n")
  let i = 0
  while (i < lines.length) {
    const trimmed = lines[i].trim()
    if (!trimmed.startsWith("{")) {
      i++
      continue
    }

    // Single-line attempt
    const result = trySingleToolCall(trimmed)
    if (result) {
      calls.push(result)
      i++
      continue
    }

    // Multi-line recovery: if this line looks like the start of a tool call,
    // try joining subsequent lines to form valid JSON
    if (trimmed.startsWith('{"type":"tool_call"') || trimmed.startsWith('{ "type": "tool_call"')) {
      let accumulated = trimmed
      let found = false
      for (let j = i + 1; j < lines.length; j++) {
        accumulated += "\n" + lines[j]
        const multi = trySingleToolCall(accumulated)
        if (multi) {
          calls.push(multi)
          i = j + 1
          found = true
          break
        }
      }
      if (found) continue

      // Last-resort recovery for a genuinely truncated tool call. Two rules,
      // both learned from a real failure where three complete `write` calls
      // were silently destroyed here:
      //  1. Bound `input` by brace balance, never a greedy `[\s\S]*` run to
      //     end-of-text — that swallows any following tool call on the turn.
      //  2. Emit ONLY when `input` parses. Previously an unparseable input was
      //     replaced with `{_truncated, _raw}`, which still emitted the call and
      //     then failed tool validation as `Missing key at ["content"]` —
      //     blaming the model for what was a parser bug, with the real payload
      //     discarded into a 500-char `_raw`. An unrecoverable call is dropped
      //     so the response falls through and surfaces as text instead.
      const nameMatch = accumulated.match(/"name"\s*:\s*"([^"]+)"/)
      const idMatch = accumulated.match(/"id"\s*:\s*"([^"]+)"/)
      const inputKeyIdx = accumulated.search(/"input"\s*:\s*\{/)
      // No `input` key at all is legitimate: a tool invoked with no arguments.
      const inputStr =
        inputKeyIdx < 0 ? "{}" : extractBalancedJson(accumulated, accumulated.indexOf("{", inputKeyIdx))
      if (nameMatch && idMatch && inputStr) {
        calls.push({ name: nameMatch[1], id: idMatch[1], input: inputStr })
      }
      i++
      continue
    }
    i++
  }

  // Also try embedded extraction — handles multiple JSON objects on a single
  // line (e.g. two tool calls separated by space with no newline between them).
  const embeddedCalls = extractEmbeddedToolCalls(raw)
  if (embeddedCalls.length > calls.length)
    return { type: "tool_calls", calls: logRejected(embeddedCalls), thinking, text: leadingProse(raw) }
  if (calls.length > 0) return { type: "tool_calls", calls: logRejected(calls), thinking, text: leadingProse(raw) }

  // Claude-family models sometimes fall back to their native XML tool-call
  // syntax despite the JSON instructions. Those blocks are unambiguous, so they
  // execute instead of surfacing as prose.
  const invoked = extractInvokeCalls(raw, schemas)
  if (invoked.length > 0) {
    const group = firstInvokeGroup(raw, invoked)
    const trim = process.env["SHIM_TRIM_RUNAWAY_XML"] === "1"
    if (group.length < invoked.length)
      log.error(
        `${trim ? "trimmed" : "would trim (SHIM_TRIM_RUNAWAY_XML off)"} runaway XML reply: first group has ${group.length} of ${invoked.length} call(s)`,
      )
    const calls = (trim ? group : invoked).map((block) => block.call)
    // Saves the unsplit reply so batch boundaries can be inspected later; the
    // session DB only keeps the calls after they are split apart.
    const saved = Log.capture(`xml-${invoked.length}-calls`, raw)
    log.error(
      `recovered ${calls.length} XML invoke tool call(s): ${calls.map((c) => c.name).join(", ")}${saved ? ` (raw: ${saved})` : ""}`,
    )
    return { type: "tool_calls", calls, thinking, text: leadingProse(raw) }
  }

  // An XML-shaped call that matched no accepted form used to end the turn as
  // prose with nothing logged. It still surfaces as text, but leaves a trace.
  if (repair && /^[ \t]*<(?:antml:)?parameter\s+name="/m.test(raw))
    log.error(`XML tool call intended but unrecoverable, surfacing as text (${raw.length} chars): ${raw.slice(0, 400)}`)

  // Nothing parsed as-is. Only escalate when the model clearly INTENDED a tool
  // call: the marker AND a `name` field, which every real call carries. Prose
  // that merely mentions `{"type":"tool_call"}` while discussing the protocol
  // must stay prose — otherwise it burns repair work and logs a false alarm.
  const intended = repair && /\{\s*"type"\s*:\s*"tool_call"/.test(raw) && /"name"\s*:\s*"/.test(raw)
  if (!intended) return { type: "text", text: raw, thinking }

  // Stage 1 — textual backslash repair. Fixes single-backslash Windows paths
  // ("C:\Users\x\p.py"), the dominant `edit`/`write` failure on Windows, while
  // leaving genuine escapes intact. Re-entered with `repair: false` so a failure
  // here falls through to stage 2 instead of re-running the whole ladder.
  const repaired = repairJsonLines(raw)
  if (repaired !== raw) {
    const afterRepair = parseRaw(repaired, thinking, schemas, false)
    if (afterRepair.type === "tool_calls") {
      log.error(`recovered ${afterRepair.calls.length} tool call(s) via backslash repair: ${afterRepair.calls.map((c) => c.name).join(", ")}`)
      return afterRepair
    }
  }

  // Stage 2 — field reconstruction. Re-encodes each value with JSON.stringify,
  // so raw newlines and unescaped quotes inside a code body become valid JSON
  // instead of being discarded.
  const rebuilt = reconstructToolCalls(raw)
  if (rebuilt.length > 0) {
    log.error(`recovered ${rebuilt.length} tool call(s) via field reconstruction: ${rebuilt.map((c) => c.name).join(", ")}`)
    return { type: "tool_calls", calls: rebuilt, thinking, text: leadingProse(raw) }
  }

  // Unrecoverable. Log the payload so the next occurrence is diagnosable from
  // the log alone instead of requiring the user to paste the rendered prose.
  log.error(`tool call intended but unrecoverable, surfacing as text (${raw.length} chars): ${raw.slice(0, 400)}`)
  return { type: "text", text: raw, thinking }
}

function logRejected(calls: ToolCall[]) {
  const rejected = calls.filter((c) => c.rejected)
  if (rejected.length > 0)
    log.error(`rejected ${rejected.length} tool call(s) with a non-"tool_call" type: ${rejected.map((c) => c.name).join(", ")}`)
  return calls
}

// Returns the prose that precedes the first tool call, or undefined when the
// response starts with one. The boundary is the first line that opens a JSON
// object or an XML invoke block: an inline brace in prose (a `{"type":...}`
// snippet in backticks) used to cut the report off mid-sentence. Only the
// leading span is captured; text between or after calls is discarded.
function leadingProse(raw: string): string | undefined {
  const lineStart = raw.search(/^[ \t]*(?:\{|<(?:antml:)?(?:function_calls\b|invoke(?:_|\b)))/m)
  const idx = lineStart >= 0 ? lineStart : raw.search(/\{\s*"type"\s*:\s*"/)
  if (idx <= 0) return undefined
  const prose = raw.slice(0, idx).trim()
  return prose.length > 0 ? prose : undefined
}

// Scans the full text for JSON objects that look like tool calls but are
// preceded by non-JSON preamble text. Uses indexOf to locate candidate start
// positions and attempts to parse balanced JSON from each.
function extractEmbeddedToolCalls(raw: string): ToolCall[] {
  const calls: ToolCall[] = []
  // Look for canonical and variant patterns anywhere in the text
  const markers = ['{"type":"tool_call"', '{ "type": "tool_call"', '{"type":"']
  for (const marker of markers) {
    let searchFrom = 0
    while (true) {
      const idx = raw.indexOf(marker, searchFrom)
      if (idx < 0) break
      // Extract a balanced JSON object starting at idx
      const jsonStr = extractBalancedJson(raw, idx)
      if (jsonStr) {
        const result = trySingleToolCall(jsonStr)
        if (result) {
          calls.push(result)
          searchFrom = idx + jsonStr.length
          continue
        }
      }
      searchFrom = idx + 1
    }
    // If we found calls with this marker, don't try less specific ones
    if (calls.length > 0) break
  }
  return calls
}

const INVOKE = /<(?:antml:)?invoke\s+name="([^"]+)"\s*>([\s\S]*?)<\/(?:antml:)?invoke>/g
// Observed live on servicenow/claude-opus-5-5: the tool name fused into the tag,
// `<invoke_grep>`...`</invoke_grep>`, with well-formed parameter children.
const FUSED_INVOKE = /^[ \t]*<invoke_([\w.-]+)>([\s\S]*?)<\/invoke_\1>/gm
const PARAMETER = /<(?:antml:)?parameter\s+name="([^"]+)"\s*>([\s\S]*?)<\/(?:antml:)?parameter>/g

// Extracts Claude's native XML tool calls: invoke blocks, with or without a
// function_calls wrapper or an antml: prefix, plus the fused `<invoke_NAME>`
// variant. The XML carries no call id, so one is generated. Blocks inside a
// code fence are quoted examples, not calls. The fused shape is a malformed
// guess, so it also has to start its own line, name a tool offered on this
// request, and use only that tool's parameter names.
type InvokeBlock = { readonly call: ToolCall; readonly start: number; readonly end: number }

function extractInvokeCalls(raw: string, schemas?: ToolSchemas): InvokeBlock[] {
  const blocks = [
    ...[...raw.matchAll(INVOKE)].map((m) => ({
      index: m.index,
      end: m.index + m[0].length,
      name: m[1],
      body: m[2],
      fused: false,
    })),
    ...[...raw.matchAll(FUSED_INVOKE)].map((m) => ({
      index: m.index,
      end: m.index + m[0].length,
      name: m[1],
      body: m[2],
      fused: true,
    })),
  ]
  return blocks
    .filter((block) => !insideFence(raw, block.index))
    .sort((a, b) => a.index - b.index)
    .flatMap((block) => {
      const properties = schemas?.[block.name]?.properties
      const parameters = [...block.body.matchAll(PARAMETER)]
      if (block.fused && (!properties || !parameters.every((parameter) => parameter[1] in properties))) return []
      const input = Object.fromEntries(
        parameters.map((parameter) => {
          const property = properties?.[parameter[1]]
          return [parameter[1], typeParameter(parameter[2], typeof property === "object" ? property : undefined)]
        }),
      )
      return [
        {
          call: { name: block.name, id: `invoke_${crypto.randomUUID().slice(0, 8)}`, input: JSON.stringify(input) },
          start: block.index,
          end: block.end,
        },
      ]
    })
}

// RUNAWAY XML TRIM — BUILT BUT OFF BY DEFAULT (enable with SHIM_TRIM_RUNAWAY_XML=1).
//
// Observed Dec 2-3 2026 on servicenow/claude-opus-5-5: in native XML format the
// model expects each result to appear right after its call, so in this
// text-only setup it keeps writing past the call, sees no result, and in the
// SAME reply concludes "my tools aren't working" (one reply held 154 calls and
// three such questions). All of it ran afterwards, planned against results the
// model never saw.
//
// This keeps only the first contiguous group of invoke blocks so the model gets
// real results next step. A group ends at a closing function_calls tag (the
// model's own "now wait for results" marker) or at any prose between two
// blocks. The closing tag matters: on Dec 4 2026 a 104-call reply had no prose
// at all, just batch after batch, yet asked "Tools not responding" at call #70. It is OFF: the
// prompt rule alone did not stop the symptom, but in that 104-call reply the
// first batch may have been only a handful of calls, so trimming could throw
// away most of the model's useful work. Kept off until we can see raw replies
// and decide where a cut belongs. While off it logs "would trim ... first group
// has N of M" so the cost of turning it on is visible.
export function firstInvokeGroup<Block extends { readonly start: number; readonly end: number }>(
  raw: string,
  blocks: readonly Block[],
): Block[] {
  const breaks = (from: number, to: number) => {
    const between = raw.slice(from, to)
    return (
      /<\/(?:antml:)?function_calls>/.test(between) || between.replace(/<(?:antml:)?function_calls>/g, "").trim() !== ""
    )
  }
  const stop = blocks.findIndex((block, i) => i > 0 && breaks(blocks[i - 1].end, block.start))
  return stop < 0 ? [...blocks] : blocks.slice(0, stop)
}

function insideFence(raw: string, index: number) {
  return (raw.slice(0, index).match(/^[ \t]*```/gm)?.length ?? 0) % 2 === 1
}

// XML parameters arrive as text. Claude's convention is that string values are
// literal and everything else is JSON, so the schema decides: a string-typed
// property keeps the raw text (file content of "42" or "true" stays a string),
// anything else is decoded when it parses. Without a schema, only values that
// look like a JSON object, array or literal are decoded.
function typeParameter(value: string, schema: JSONSchema7 | undefined): unknown {
  const type = schema?.type
  if (type === "string" || (Array.isArray(type) && type.includes("string"))) return value
  if (!schema && !/^\s*(?:[{[]|(?:true|false|null|-?\d+(?:\.\d+)?)\s*$)/.test(value)) return value
  try {
    return JSON.parse(value)
  } catch {
    return value
  }
}

// Extracts a balanced JSON object starting at position `start` in `text`.
// Returns the substring if it parses as valid JSON, otherwise null.
function extractBalancedJson(text: string, start: number): string | null {
  if (text[start] !== "{") return null
  let depth = 0
  let inString = false
  let escape = false
  for (let i = start; i < text.length; i++) {
    const ch = text[i]
    if (escape) { escape = false; continue }
    if (ch === "\\" && inString) { escape = true; continue }
    if (ch === '"' && !escape) { inString = !inString; continue }
    if (inString) continue
    if (ch === "{") depth++
    else if (ch === "}") {
      depth--
      if (depth === 0) {
        const candidate = text.slice(start, i + 1)
        try {
          JSON.parse(candidate)
          return candidate
        } catch {
          return null
        }
      }
    }
  }
  return null
}
