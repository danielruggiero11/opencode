import type { LanguageModelV3CallOptions } from "@ai-sdk/provider"

// Prompt serialization for the text-based tool-calling shim.
//
// Converts the AI SDK's structured prompt (system/user/assistant/tool messages
// plus tool definitions) into a single text string that a text-in / text-out
// backend (ServiceNow Now Assist, ...) can consume. The
// underlying model is Claude-family and follows JSON tool-call instructions
// reliably, so tools are described in a system-prompt block.

// Converts AI SDK tools into a system-prompt block that instructs the model to
// respond with a JSON tool call when it needs to invoke a tool.
function toolsBlock(options: LanguageModelV3CallOptions): string {
  const tools = options.tools
  if (!tools || tools.length === 0 || options.toolChoice?.type === "none") return ""

  const defs = tools
    .filter((t): t is typeof t & { type: "function" } => t.type === "function")
    .map((t) => ({
      name: t.name,
      description: t.description ?? "",
      input_schema: t.inputSchema,
    }))

  const requiredInstruction =
    options.toolChoice?.type === "required"
      ? "\nYou MUST call one of the available tools in your response."
      : options.toolChoice?.type === "tool"
        ? `\nYou MUST call the tool named "${options.toolChoice.toolName}".`
        : ""

  return `
<tool_use_instructions>
You have access to tools. To call a tool, emit a valid JSON object on its own line — no markdown fences:
{"type":"tool_call","name":"<tool_name>","id":"<unique_string>","input":<json_object>}

Rules:
- There is NO streaming and NO mid-response execution. Your tool calls run only after your ENTIRE response is finished, and their results arrive in the next message. You will never see a result inside the response that made the call. So stop writing immediately after your tool calls: do not describe, guess or react to their results, and never conclude that tools are broken because no result has appeared yet.
- A response that contains no tool call ENDS YOUR TURN. Control returns to the user and you will not be called again until they reply.
- Therefore never end a response by describing an action you have not taken. If you write "let me read X", "next I'll check Y", or "before wiring these in", the tool call for that action MUST be in the same response.
- If you have findings to report AND more work to do, include the tool call. Report once the work is actually finished.
- Prefer emitting only the raw JSON, with no surrounding prose. If you do include a brief summary, put each tool call on its own line after it — the call still executes.
- Never call tools with XML tags (function_calls, invoke, parameter). Only the JSON line format above is the tool-call format here.
- After tool results are provided you may call another tool or give your final text answer.
- Batch independent tool calls into a single response. Sequence calls that depend on an earlier result.
- To make multiple tool calls in one response, output each JSON object on its own line (one per line, no array wrapper):
{"type":"tool_call","name":"tool_a","id":"id_1","input":{...}}
{"type":"tool_call","name":"tool_b","id":"id_2","input":{...}}
{"type":"tool_call","name":"tool_c","id":"id_3","input":{...}}${requiredInstruction}

Available tools:
${JSON.stringify(defs, null, 2)}
</tool_use_instructions>`
}

// Builds the full prompt string the backend receives. Packs the system message,
// tool block, and full conversation history into one string.
//
// `preamble` (optional) is provider-specific text prepended ahead of everything
// else — used to explain backend quirks the model would otherwise misread (e.g.
// ServiceNow's GenAI Controller appending a fixed language instruction).
export function buildPrompt(options: LanguageModelV3CallOptions, opts?: { preamble?: string }): string {
  const sections: string[] = []
  const turns: string[] = []

  if (opts?.preamble) sections.push(opts.preamble)

  const toolBlock = toolsBlock(options)

  for (const msg of options.prompt) {
    if (msg.role === "system") {
      const text = typeof msg.content === "string" ? msg.content : ""
      if (text) sections.push(`<system>\n${text}${toolBlock ? "\n" + toolBlock : ""}\n</system>`)
      continue
    }

    if (msg.role === "user") {
      const text = Array.isArray(msg.content)
        ? msg.content
            .filter((p): p is { type: "text"; text: string } => p.type === "text")
            .map((p) => p.text)
            .join("")
        : String(msg.content)
      turns.push(`Human: ${text}`)
      continue
    }

    if (msg.role === "assistant") {
      const parts: string[] = []
      if (Array.isArray(msg.content)) {
        for (const p of msg.content) {
          if (p.type === "text") {
            parts.push((p as { type: "text"; text: string }).text)
          } else if (p.type === "tool-call") {
            const tc = p as { type: "tool-call"; toolCallId: string; toolName: string; input: unknown }
            // A rejected call carries a diagnostic string, not JSON; replay it as-is.
            const inputObj = typeof tc.input === "string" ? replayInput(tc.input) : tc.input
            parts.push(JSON.stringify({ type: "tool_call", name: tc.toolName, id: tc.toolCallId, input: inputObj }))
          }
        }
      }
      const text = parts.join("\n")
      if (text) turns.push(`Assistant: ${text}`)
      continue
    }

    // tool results — feed back to the model as the Human turn
    if (msg.role === "tool") {
      const results = Array.isArray(msg.content)
        ? (
            msg.content as Array<{
              type: string
              toolCallId?: string
              toolName?: string
              output?: { type: string; value: unknown } | unknown
              isError?: boolean
            }>
          )
            .map((p) => {
              const out = p.output as { type?: string; value?: unknown } | undefined
              const val =
                out?.type === "text" && typeof out.value === "string"
                  ? out.value
                  : out?.value !== undefined
                    ? JSON.stringify(out.value)
                    : JSON.stringify(out ?? p)
              const label = p.toolName ?? p.toolCallId ?? "tool"
              const status = p.isError ? "ERROR" : "OK"
              return `[${label} → ${status}]\n${val}`
            })
            .join("\n\n")
        : ""
      if (results) turns.push(`Human: [Tool Results]\n${results}`)
    }
  }

  // If there was no <system> block but we have tools, prepend the tool block
  if (sections.length === 0 && toolBlock) {
    sections.push(toolBlock)
  }

  if (turns.length > 0) sections.push(turns.join("\n\n"))
  return sections.join("\n\n")
}

function replayInput(input: string): unknown {
  try {
    return JSON.parse(input)
  } catch {
    return input
  }
}
