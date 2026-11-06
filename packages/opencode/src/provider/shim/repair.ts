// Repair of malformed tool-call JSON emitted by text-in / text-out backends.
//
// The shim asks the model to emit a JSON object to call a tool. Models reliably
// get the SHAPE right and the ESCAPING wrong, and the three failure modes below
// were all observed live on `edit`/`write` calls (the only tools whose input
// carries both a Windows `filePath` and a multi-line code body):
//
//   D) single backslashes in a Windows path — "C:\Users\x\p.py". `\U`, `\x`
//      and `\p` are not valid JSON escapes, so JSON.parse rejects the object.
//   B) real newline characters inside a string value instead of `\n`. JSON
//      forbids raw control characters in strings.
//   C) unescaped `"` inside a string value — e.g. a Python line containing
//      jsonify({"error": ...}). Every quote after the first desyncs the parse.
//
// Any one of these demotes a complete, well-formed-in-intent tool call into
// plain text, which opencode then renders as prose. Two strategies live here:
//
//   1. `repairJsonLines` — textual backslash repair, conservative enough to run
//      before the normal parse. Fixes D only.
//   2. `reconstructToolCalls` — last resort. Extracts fields by key with a
//      right-greedy boundary and RE-ENCODES each value with JSON.stringify, so
//      the output is valid by construction. Fixes B, C and D together.
//
// Shared by every shim provider (ServiceNow, Power Automate, cdp, cdp-web).

/** Valid JSON string escape follow-characters. */
const VALID_JSON_ESCAPE = new Set(['"', "\\", "/", "b", "f", "n", "r", "t", "u"])

/** True when a string value looks like it carries a Windows path. */
function looksLikeWindowsPath(value: string): boolean {
  return /[A-Za-z]:\\/.test(value) || /\\\\[A-Za-z0-9]/.test(value)
}

/**
 * Repair backslashes within a single JSON string value's raw inner text.
 *
 * Context-aware, decided per VALUE rather than per character — this is how a
 * human reads it: you see "C:\" and know the whole token is a path, so every
 * backslash in it is a literal separator, even `\t` in "...\log\test.txt".
 * Outside path context only INVALID escapes are literalized, so a genuine `\n`
 * in a bash command still works.
 */
function repairValueBackslashes(value: string): string {
  const isPath = looksLikeWindowsPath(value)
  let out = ""
  for (let k = 0; k < value.length; k++) {
    if (value[k] !== "\\") {
      out += value[k]
      continue
    }
    const next = value[k + 1]
    // Always preserve an already-escaped backslash or quote.
    if (next === "\\" || next === '"') {
      out += value[k] + next
      k++
      continue
    }
    // Path context: this backslash is a literal separator — double it.
    if (isPath) {
      out += "\\\\"
      continue
    }
    // Genuine escape in a non-path value — keep as-is.
    if (next !== undefined && VALID_JSON_ESCAPE.has(next)) {
      out += value[k] + next
      k++
      continue
    }
    // Invalid escape (\d, \s, trailing \) — literalize.
    out += "\\\\"
  }
  return out
}

/** Fix unescaped backslashes inside the string values of one JSON block. */
function repairBackslashes(json: string): string {
  // Fast out: nothing to repair if there are no backslashes at all.
  if (json.indexOf("\\") < 0) return json

  let result = ""
  let i = 0
  while (i < json.length) {
    if (json[i] !== '"') {
      result += json[i]
      i++
      continue
    }
    // Opening quote — scan the raw inner text up to the unescaped closing quote,
    // consuming backslash-escaped pairs so an escaped quote (\") doesn't end it.
    let j = i + 1
    let value = ""
    while (j < json.length) {
      if (json[j] === "\\") {
        value += json[j] + (json[j + 1] ?? "")
        j += 2
        continue
      }
      if (json[j] === '"') break
      value += json[j]
      j++
    }
    result += '"' + repairValueBackslashes(value) + '"'
    i = j + 1
  }
  return result
}

/**
 * Apply backslash repair only to JSON blocks within a response.
 *
 * A JSON block starts at a line beginning with `{` and continues until brace
 * depth returns to zero (handles multi-line tool calls). Prose lines pass
 * through unchanged, so quotes and apostrophes in English text cannot corrupt
 * the inString state machine.
 */
export function repairJsonLines(text: string): string {
  const lines = text.split("\n")
  const result: string[] = []
  let changed = false
  let i = 0
  while (i < lines.length) {
    if (!lines[i].trimStart().startsWith("{")) {
      result.push(lines[i])
      i++
      continue
    }
    // Collect the full JSON block (may span multiple lines).
    let block = lines[i]
    let depth = 0
    let inStr = false
    let end = i
    const scan = (text: string) => {
      for (let k = 0; k < text.length; k++) {
        const ch = text[k]
        if (ch === '"' && text[k - 1] !== "\\") inStr = !inStr
        if (inStr) continue
        if (ch === "{") depth++
        else if (ch === "}") depth--
      }
    }
    scan(lines[i])
    while (depth > 0 && end + 1 < lines.length) {
      end++
      block += "\n" + lines[end]
      scan(lines[end])
    }
    const repaired = repairBackslashes(block)
    if (repaired !== block) changed = true
    result.push(repaired)
    i = end + 1
  }
  return changed ? result.join("\n") : text
}

// Decode the escapes a model actually meant inside a raw string value. Unknown
// escapes keep their backslash (`\U` in a Windows path stays `\U`) because the
// model meant a literal separator, not an escape.
function decodeValue(raw: string): string {
  let out = ""
  for (let i = 0; i < raw.length; i++) {
    if (raw[i] !== "\\") {
      out += raw[i]
      continue
    }
    const next = raw[i + 1]
    if (next === undefined) {
      out += "\\"
      continue
    }
    if (next === "n") out += "\n"
    else if (next === "t") out += "\t"
    else if (next === "r") out += "\r"
    else if (next === "b") out += "\b"
    else if (next === "f") out += "\f"
    else if (next === '"' || next === "\\" || next === "/") out += next
    else if (next === "u" && /^[0-9a-fA-F]{4}$/.test(raw.slice(i + 2, i + 6))) {
      out += String.fromCharCode(parseInt(raw.slice(i + 2, i + 6), 16))
      i += 4
    } else {
      // Unknown escape — the backslash was a literal character.
      out += "\\" + next
    }
    i++
  }
  return out
}

// A string field inside the `input` object. The value is matched lazily, but a
// candidate closing quote only counts when followed by the next `"key":` or the
// end of the object — so an unescaped `"` mid-value cannot terminate it. The
// `(?:\\.|[\s\S])*?` body consumes `\"` as a unit so a genuine escaped quote is
// never mistaken for the close either.
const STRING_FIELD =
  /"([A-Za-z_$][\w$]*)"\s*:\s*"((?:\\.|[\s\S])*?)"(?=\s*,\s*"[A-Za-z_$][\w$]*"\s*:|\s*$)/g

// Numbers, booleans and null carry no escaping hazard, so a plain match is safe.
const LITERAL_FIELD = /"([A-Za-z_$][\w$]*)"\s*:\s*(true|false|null|-?\d+(?:\.\d+)?)(?=\s*[,}]|\s*$)/g

/**
 * Last-resort recovery: rebuild tool calls from a response whose JSON cannot be
 * parsed at all. Fields are extracted by key and RE-ENCODED with
 * JSON.stringify, so raw newlines, unescaped quotes and single backslashes in
 * the model's output all become valid JSON rather than being discarded.
 *
 * Deliberately shape-driven rather than character-driven: character-level quote
 * repair is undecidable (a `"` followed by `:` is ambiguous between a closing
 * key quote and a nested dict key), whereas the `"key":` boundary is not.
 */
export function reconstructToolCalls(raw: string): Array<{ name: string; id: string; input: string }> {
  const calls: Array<{ name: string; id: string; input: string }> = []
  const marker = /\{\s*"type"\s*:\s*"tool_call"/g
  for (const match of raw.matchAll(marker)) {
    const start = match.index
    // The call runs to the next tool-call marker, or to end of text.
    marker.lastIndex = start + match[0].length
    const nextMarker = raw.slice(marker.lastIndex).search(/\{\s*"type"\s*:\s*"tool_call"/)
    const slice = nextMarker < 0 ? raw.slice(start) : raw.slice(start, marker.lastIndex + nextMarker)

    const name = slice.match(/"name"\s*:\s*"([^"\\]+)"/)?.[1]
    const id = slice.match(/"id"\s*:\s*"([^"\\]+)"/)?.[1]
    if (!name || !id) continue

    const inputKey = slice.search(/"input"\s*:\s*\{/)
    // No `input` key at all is legitimate: a tool invoked with no arguments.
    if (inputKey < 0) {
      calls.push({ name, id, input: "{}" })
      continue
    }
    // Bound the input object by its own braces, then trim the trailing braces
    // (and any zero-width sentinel) so the last field's `\s*$` lookahead lands.
    const open = slice.indexOf("{", inputKey)
    const close = slice.lastIndexOf("}")
    if (close <= open) continue
    const inner = slice.slice(open + 1, close).replace(/[\s\u200B\u200C\u200D\uFEFF}]+$/, "")

    const input: Record<string, string | number | boolean | null> = {}
    for (const field of inner.matchAll(STRING_FIELD)) input[field[1]] = decodeValue(field[2])
    for (const field of inner.matchAll(LITERAL_FIELD)) {
      if (field[1] in input) continue
      input[field[1]] = field[2] === "true" ? true : field[2] === "false" ? false : field[2] === "null" ? null : Number(field[2])
    }
    if (Object.keys(input).length === 0) continue
    calls.push({ name, id, input: JSON.stringify(input) })
  }
  return calls
}
