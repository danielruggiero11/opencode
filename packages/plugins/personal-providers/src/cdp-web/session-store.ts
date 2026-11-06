import fs from "node:fs/promises"
import path from "node:path"
import { Global } from "@opencode/util/global"

// Per-opencode-session persistence for the Copilot conversation ref and the
// cumulative token totals. In-tree this lived on Session.Info.metadata via a
// core patch; as an external plugin the provider owns it, keyed by the session
// ID the plugin forwards in the `x-opencode-session-id` request header.
export const SESSION_HEADER = "x-opencode-session-id"

const DIR = path.join(Global.Path.state, "cdp-web-sessions")

type ConversationRef = { id: string | null; title: string | null }
type TokenTotals = { input: number; output: number }
type Entry = { conversation?: ConversationRef; tokens?: TokenTotals }

export function sessionFromHeaders(headers: Record<string, string | undefined> | undefined) {
  if (!headers) return undefined
  const key = Object.keys(headers).find((name) => name.toLowerCase() === SESSION_HEADER)
  return key ? headers[key] || undefined : undefined
}

export async function loadRef(sid: string) {
  const ref = (await read(sid)).conversation
  return ref?.id ? ref : null
}

export async function saveRef(sid: string, ref: { id: string; title: string | null }) {
  await write(sid, { ...(await read(sid)), conversation: ref })
}

export async function loadTotals(sid: string) {
  const totals = (await read(sid)).tokens
  return totals && typeof totals.input === "number" && typeof totals.output === "number" ? totals : null
}

export async function saveTotals(sid: string, totals: TokenTotals) {
  await write(sid, { ...(await read(sid)), tokens: totals })
}

function file(sid: string) {
  return path.join(DIR, `${sid.replace(/[^A-Za-z0-9_-]/g, "_")}.json`)
}

async function read(sid: string): Promise<Entry> {
  return Bun.file(file(sid))
    .json()
    .catch(() => ({}))
}

async function write(sid: string, entry: Entry) {
  await fs.mkdir(DIR, { recursive: true })
  await Bun.write(file(sid), JSON.stringify(entry))
}

export * as SessionStore from "./session-store.js"
