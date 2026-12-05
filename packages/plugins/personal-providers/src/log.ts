import fs from "node:fs"
import path from "node:path"
import { Global } from "@opencode/util/global"

// Providers run inside the host process but outside its Effect logger, so they
// append to one shared file in the host's log directory. Lines keep the
// `service=<name>` shape so `grep service=cdp-web` works as it did in-tree.
const file = path.join(Global.Path.log, "personal-providers.log")

function format(value: unknown) {
  if (typeof value === "string") return value
  if (value instanceof Error) return value.stack ?? value.message
  try {
    return JSON.stringify(value)
  } catch {
    return String(value)
  }
}

function write(level: string, service: string, args: unknown[]) {
  const line = `${new Date().toISOString()} ${level} service=${service} ${args.map(format).join(" ")}\n`
  try {
    fs.mkdirSync(Global.Path.log, { recursive: true })
    fs.appendFileSync(file, line)
  } catch {}
  if (process.env.PERSONAL_PROVIDERS_LOG_PRINT === "1") process.stderr.write(line)
}

// Raw model replies saved for diagnosis, beside the log. Only the newest
// RAW_KEEP files are kept. Skipped under `bun test` so test fixtures do not
// mix with real replies.
const rawDir = path.join(Global.Path.log, "shim-raw")
const RAW_KEEP = 100

export function capture(name: string, text: string) {
  if (process.env.NODE_ENV === "test") return undefined
  const target = path.join(rawDir, `${new Date().toISOString().replace(/[:.]/g, "-")}-${name}.txt`)
  try {
    fs.mkdirSync(rawDir, { recursive: true })
    fs.writeFileSync(target, text)
    fs.readdirSync(rawDir)
      .sort()
      .slice(0, -RAW_KEEP)
      .forEach((old) => fs.rmSync(path.join(rawDir, old), { force: true }))
    return target
  } catch {
    return undefined
  }
}

export function create(input: { service: string }) {
  return {
    debug: (...args: unknown[]) => write("DEBUG", input.service, args),
    info: (...args: unknown[]) => write("INFO", input.service, args),
    warn: (...args: unknown[]) => write("WARN", input.service, args),
    error: (...args: unknown[]) => write("ERROR", input.service, args),
  }
}

// `print` mirrors the old core Log.init option used by the standalone sidecar.
export function init(input: { print?: boolean }) {
  if (input.print) process.env.PERSONAL_PROVIDERS_LOG_PRINT = "1"
}

export * as Log from "./log.js"
