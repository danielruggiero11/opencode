import { describe, expect, test } from "bun:test"
import { parseResponse } from "../src/shim/parse"

const call = (name: string, id: string, input: Record<string, unknown>) =>
  JSON.stringify({ type: "tool_call", name, id, input })

const ids = (raw: string) => {
  const parsed = parseResponse(raw)
  return parsed.type === "tool_calls" ? parsed.calls.map((c) => c.id) : []
}

describe("shim tool call ids", () => {
  // Observed live on servicenow/claude-opus-5-5 (Lumen): core died with
  // "Duplicate tool input start: g1".
  test("a repeated id gets a unique suffix", () => {
    const raw = [
      call("grep", "g1", { pattern: "a" }),
      call("grep", "g2", { pattern: "b" }),
      call("grep", "g1", { pattern: "c" }),
    ].join("\n")
    expect(ids(raw)).toEqual(["g1", "g2", "g1_2"])
  })

  test("the suffix skips ids already used in the reply", () => {
    const raw = [
      call("read", "r1", { path: "a" }),
      call("read", "r1", { path: "b" }),
      call("read", "r1_2", { path: "c" }),
    ].join("\n")
    expect(ids(raw)).toEqual(["r1", "r1_3", "r1_2"])
  })

  test("unique ids are unchanged", () => {
    const raw = [call("read", "r1", { path: "a" }), call("grep", "g1", { pattern: "b" })].join("\n")
    expect(ids(raw)).toEqual(["r1", "g1"])
  })
})
