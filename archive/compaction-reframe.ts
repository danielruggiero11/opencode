// Reframes the compaction summary so the model stops treating it as an example
// of the response format it should produce.
//
// Core replays a compacted summary as a *conversation exchange*: a synthetic
// user turn reading literally "What did we do so far?" (message-v2.ts:240-245)
// followed by the summary as an assistant message (compaction.ts:378-404).
// From the model's seat that is a perfect one-shot exemplar in its own voice,
// with an explicit user request attached — so at the next ambiguous task seam
// it produces another status report, which ends the turn because a response
// with no tool call is terminal.
//
// This plugin rewrites that framing: the summary stops reading as "a response I
// gave to a request" and becomes "a dossier handed to me".
//
// Hook: experimental.chat.messages.transform (prompt.ts:1431) runs BEFORE
// MessageV2.toModelMessages (prompt.ts:1433), so parts are still raw — the
// compaction marker is a `compaction`-type part and the hardcoded question does
// not exist yet. Replacing the part means toModelMessages never emits it.
// filterCompacted (prompt.ts:1252) has already established the history
// boundary by this point, so removing the marker here is safe.

const FRAMING = [
  "The following is a summary of an earlier portion of this conversation that was compacted because the context window filled.",
  "It is reference material for continuing the work. It is not an example of the format, structure, or length I want from you, and it is not a response you should imitate.",
  "Resume the work described under Next Steps and keep going until it is complete. Do not produce a summary unless asked.",
].join(" ")

export const CompactionReframePlugin = async () => ({
  "experimental.chat.messages.transform": async (
    _input: {},
    output: { messages: Array<{ info: { role: string }; parts: Array<Record<string, unknown>> }> },
  ) => {
    for (const msg of output.messages) {
      if (msg.info.role !== "user") continue
      const index = msg.parts.findIndex((part) => part.type === "compaction")
      if (index === -1) continue
      const marker = msg.parts[index]
      msg.parts[index] = {
        id: marker.id,
        messageID: marker.messageID,
        sessionID: marker.sessionID,
        type: "text",
        text: FRAMING,
      }
    }
  },
})
