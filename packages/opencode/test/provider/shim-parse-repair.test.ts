// Regression suite for tool-call recovery on the text-based shim path.
//
// Every case here was observed live on `servicenow/claude-opus` as a COMPLETE,
// correctly-shaped tool call that opencode rendered as plain prose. The model
// gets the shape right and the escaping wrong; before the repair ladder the
// shim parser dropped those silently, while `cdp-web` recovered some of them
// because the repair logic lived only in the Copilot-specific wrapper.
//
// The assertions deliberately check the recovered VALUES, not merely that a
// tool call came back — a repair that returns a call with a corrupted path or a
// mangled code body is worse than returning prose, because it would apply a
// silently wrong edit to the user's file.
import { describe, expect, test } from "bun:test"
import { parseResponse } from "../../src/provider/shim/parse"

// Parse and return the first tool call's decoded input, or null when the
// response surfaced as text.
function firstInput(raw: string): Record<string, unknown> | null {
  const parsed = parseResponse(raw)
  if (parsed.type !== "tool_calls") return null
  return JSON.parse(parsed.calls[0].input)
}

const EDIT = { filePath: "C:\\x\\p.py", oldString: "a\nb", newString: "a\nc" }

describe("shim tool-call repair", () => {
  test("A — a correctly escaped call parses with no repair", () => {
    const raw =
      '{"type":"tool_call","name":"edit","id":"d4","input":{"filePath":"C:\\\\x\\\\p.py","oldString":"a\\nb","newString":"a\\nc"}}'
    expect(firstInput(raw)).toEqual(EDIT)
  })

  // JSON forbids raw control characters in strings, so a model that emits a
  // real newline instead of `\n` produces an unparseable object.
  test("B — real newlines inside string values are recovered", () => {
    const raw =
      '{"type":"tool_call","name":"edit","id":"d4","input":{"filePath":"C:\\\\x\\\\p.py","oldString":"a\nb","newString":"a\nc"}}'
    expect(firstInput(raw)).toEqual(EDIT)
  })

  // A Python/JS body containing its own quotes — jsonify({"error": ...}) — is
  // the single most common real-world `edit` payload that breaks naive parsing.
  test("C — unescaped inner quotes in a code body are recovered", () => {
    const raw =
      '{"type":"tool_call","name":"edit","id":"d4","input":{"filePath":"C:\\\\x\\\\p.py","oldString":"x","newString":"return jsonify({"error": "off"}), 404"}}'
    expect(firstInput(raw)).toEqual({
      filePath: "C:\\x\\p.py",
      oldString: "x",
      newString: 'return jsonify({"error": "off"}), 404',
    })
  })

  // `\U`, `\x` and `\p` are not valid JSON escapes. This is the case that made
  // the bug Windows-specific and `edit`/`write`-specific: those are the only
  // tools whose input carries a `filePath`.
  test("D — single-backslash Windows paths are recovered", () => {
    const raw =
      '{"type":"tool_call","name":"edit","id":"d4","input":{"filePath":"C:\\Users\\x\\p.py","oldString":"a","newString":"b"}}'
    expect(firstInput(raw)).toEqual({ filePath: "C:\\Users\\x\\p.py", oldString: "a", newString: "b" })
  })

  test("two malformed calls in one turn do not bleed together", () => {
    const raw =
      '{"type":"tool_call","name":"edit","id":"c1","input":{"filePath":"C:\\a\\x.py","oldString":"p","newString":"q"}}\n' +
      '{"type":"tool_call","name":"edit","id":"c2","input":{"filePath":"C:\\b\\y.py","oldString":"r","newString":"s"}}'
    const parsed = parseResponse(raw)
    expect(parsed.type).toBe("tool_calls")
    if (parsed.type !== "tool_calls") return
    expect(parsed.calls.map((c) => c.id)).toEqual(["c1", "c2"])
    expect(JSON.parse(parsed.calls[0].input).filePath).toBe("C:\\a\\x.py")
    expect(JSON.parse(parsed.calls[1].input).filePath).toBe("C:\\b\\y.py")
  })

  // The repair ladder must not become a phantom-call generator. Prose that
  // discusses the protocol lacks a `name` field, which is the escalation gate.
  test("prose mentioning the tool_call marker stays text", () => {
    const raw = 'I considered emitting {"type":"tool_call"} but here is my analysis instead.'
    expect(parseResponse(raw).type).toBe("text")
  })

  // A call cut off mid-payload has no recoverable `input`. Emitting it anyway
  // would fail tool validation as a misleading "missing key", blaming the model
  // for a parser problem — so it is dropped and surfaces as text.
  test("a genuinely truncated call is dropped, not emitted invalid", () => {
    const raw = '{"type":"tool_call","name":"write","id":"f","input":{"filePath":"C:\\\\x.md","content":"abc'
    expect(parseResponse(raw).type).toBe("text")
  })

  test("a no-argument tool call still parses", () => {
    expect(firstInput('{"type":"tool_call","name":"todowrite","id":"g","input":{}}')).toEqual({})
  })

  // Non-path values must keep genuine escapes: a bash command with a real `\n`
  // must not have its backslash literalized into `\\n`.
  test("genuine escapes in non-path values survive repair", () => {
    const raw =
      '{"type":"tool_call","name":"bash","id":"h","input":{"command":"echo a\\nb","description":"two lines"}}'
    expect(firstInput(raw)).toEqual({ command: "echo a\nb", description: "two lines" })
  })

  // Leading commentary is preserved rather than discarded when the model both
  // explains itself and acts in the same turn.
  test("leading prose is preserved alongside a repaired call", () => {
    const raw =
      'Updating the route now.\n{"type":"tool_call","name":"edit","id":"i","input":{"filePath":"C:\\a\\b.py","oldString":"x","newString":"y"}}'
    const parsed = parseResponse(raw)
    expect(parsed.type).toBe("tool_calls")
    if (parsed.type !== "tool_calls") return
    expect(parsed.text).toBe("Updating the route now.")
  })
})
