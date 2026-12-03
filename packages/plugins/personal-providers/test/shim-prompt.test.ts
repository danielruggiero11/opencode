import { describe, expect, test } from "bun:test"
import { buildPrompt } from "../src/shim/prompt"

describe("shim prompt replay", () => {
  // A rejected call carries a diagnostic string as its input. Replaying it on
  // the retry step must not throw, or the model never gets to reissue the call.
  test("a non-JSON tool-call input is replayed as text", () => {
    const prompt = buildPrompt({
      prompt: [
        {
          role: "assistant",
          content: [{ type: "tool-call", toolCallId: "sa1", toolName: "subagent", input: "Invalid tool call format" }],
        },
      ],
    })
    expect(prompt).toContain('{"type":"tool_call","name":"subagent","id":"sa1","input":"Invalid tool call format"}')
  })

  // Observed Dec 2-3 2026: the model kept writing past its calls, saw no result,
  // and told the user its tools were broken in the same reply.
  test("the tool block says results only arrive after the reply", () => {
    const prompt = buildPrompt({
      prompt: [{ role: "user", content: [{ type: "text", text: "hi" }] }],
      tools: [{ type: "function", name: "read", inputSchema: { type: "object" } }],
    })
    expect(prompt).toContain("NO mid-response execution")
    expect(prompt).toContain("never conclude that tools are broken")
  })

  test("a JSON tool-call input is replayed as an object", () => {
    const prompt = buildPrompt({
      prompt: [
        { role: "assistant", content: [{ type: "tool-call", toolCallId: "r", toolName: "read", input: '{"path":"a.ts"}' }] },
      ],
    })
    expect(prompt).toContain('{"type":"tool_call","name":"read","id":"r","input":{"path":"a.ts"}}')
  })
})
