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
import { parseResponse } from "../src/shim/parse"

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

  // Observed live on servicenow/claude-opus-5-5: nine valid-JSON subagent calls
  // with `type` set to the tool name. They used to surface as prose and end the
  // turn silently; now each is emitted with a non-JSON input so core fails it
  // back to the model as malformed and the model can reissue it.
  test("a wrong type with a real name is rejected with feedback, not dropped", () => {
    const raw =
      '{"type":"subagent","name":"subagent","id":"sa1","input":{"agent":"general","description":"Trim Attic CLAUDE.md","prompt":"Repo: C:\\\\Users\\\\drugg\\\\Attic\\\\ Python: \\"$env:python_venv\\\\Scripts\\\\python.exe\\"."}}\n' +
      '{"type":"subagent","name":"subagent","id":"sa2","input":{"agent":"general","description":"Trim Lumen","prompt":"x"}}'
    const parsed = parseResponse(raw)
    expect(parsed.type).toBe("tool_calls")
    if (parsed.type !== "tool_calls") return
    expect(parsed.calls.map((c) => [c.name, c.id, c.rejected])).toEqual([
      ["subagent", "sa1", true],
      ["subagent", "sa2", true],
    ])
    expect(() => JSON.parse(parsed.calls[0].input)).toThrow()
    expect(parsed.calls[0].input).toContain('must be "tool_call"')
    expect(parsed.calls[0].input).toContain("Trim Attic CLAUDE.md")
  })

  test("tool name in type with no name field still executes", () => {
    expect(firstInput('{"type":"read","id":"r","input":{"path":"a.ts"}}')).toEqual({ path: "a.ts" })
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

  // An inline JSON snippet in prose used to be treated as the start of the
  // first call, cutting the report off mid-sentence.
  test("an inline brace in prose does not truncate the leading text", () => {
    const raw =
      'The parser only recognizes `{"type":"tool_call"}` lines.\n{"type":"tool_call","name":"read","id":"r","input":{"path":"a.ts"}}'
    const parsed = parseResponse(raw)
    expect(parsed.type).toBe("tool_calls")
    if (parsed.type !== "tool_calls") return
    expect(parsed.text).toBe('The parser only recognizes `{"type":"tool_call"}` lines.')
  })
})

// Tags are assembled at runtime so this file never contains a literal invoke
// block that a shim-provider session could mistake for a call while editing it.
const open = (tag: string, name: string) => `<${tag} name="${name}">`
const close = (tag: string) => `</${tag}>`
const invoke = (name: string, params: Record<string, string>, prefix = "") =>
  open(prefix + "invoke", name) +
  "\n" +
  Object.entries(params)
    .map(([k, v]) => open(prefix + "parameter", k) + v + close(prefix + "parameter"))
    .join("\n") +
  "\n" +
  close(prefix + "invoke")

describe("shim XML invoke fallback", () => {
  // The exact output observed live on servicenow/claude-opus-5-5.
  test("bare invoke blocks become tool calls", () => {
    const raw =
      invoke("read", { path: "C:\\Users\\drugg\\OneDrive\\Scripts\\Dispatch\\CLAUDE.md" }) +
      "\n" +
      invoke("shell", {
        command: "git log -1 --format='%H%n%an <%ae>%n%cn <%ce>%n%cd' --date=iso origin/personal",
        workdir: "C:\\Users\\drugg\\Documents\\GitHub\\opencode",
      })
    const parsed = parseResponse(raw)
    expect(parsed.type).toBe("tool_calls")
    if (parsed.type !== "tool_calls") return
    expect(parsed.calls.map((c) => c.name)).toEqual(["read", "shell"])
    expect(JSON.parse(parsed.calls[0].input)).toEqual({ path: "C:\\Users\\drugg\\OneDrive\\Scripts\\Dispatch\\CLAUDE.md" })
    expect(JSON.parse(parsed.calls[1].input)).toEqual({
      command: "git log -1 --format='%H%n%an <%ae>%n%cn <%ce>%n%cd' --date=iso origin/personal",
      workdir: "C:\\Users\\drugg\\Documents\\GitHub\\opencode",
    })
    expect(new Set(parsed.calls.map((c) => c.id)).size).toBe(2)
  })

  test("prefixed invokes inside a wrapper are recovered with leading prose", () => {
    const raw =
      "Checking the file.\n" +
      "<function_calls>\n" +
      invoke("read", { path: "a.ts" }, "antml:") +
      "\n</function_calls>"
    const parsed = parseResponse(raw)
    expect(parsed.type).toBe("tool_calls")
    if (parsed.type !== "tool_calls") return
    expect(parsed.text).toBe("Checking the file.")
    expect(JSON.parse(parsed.calls[0].input)).toEqual({ path: "a.ts" })
  })

  test("the schema decides parameter types", () => {
    const raw = invoke("write", { content: "42", limit: "5", options: '{"a":true}' })
    const parsed = parseResponse(raw, undefined, {
      write: {
        type: "object",
        properties: { content: { type: "string" }, limit: { type: "integer" }, options: { type: "object" } },
      },
    })
    expect(parsed.type).toBe("tool_calls")
    if (parsed.type !== "tool_calls") return
    expect(JSON.parse(parsed.calls[0].input)).toEqual({ content: "42", limit: 5, options: { a: true } })
  })

  test("prose without invoke blocks stays text", () => {
    expect(parseResponse("The model used the invoke tag format here.").type).toBe("text")
  })
})
