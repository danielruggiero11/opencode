import path from "node:path"
import { Plugin } from "@opencode/plugin"
import { createCDP } from "./cdp/index"
import { createCDPWeb } from "./cdp-web/index"
import { releaseOwnClaims } from "./cdp-web/claims"
import { SESSION_HEADER } from "./cdp-web/session-store"
import { createPowerAutomate } from "./powerautomate/index"
import { createServiceNow } from "./servicenow/index"

// Config `npm` names (legacy `provider` entries migrate to `package`). The
// host's dynamic npm loader runs after external plugins, so claiming these here
// keeps it from trying to install them from the registry.
const factories: Record<string, (options: Record<string, any>) => unknown> = {
  "@opencode-ai/servicenow-provider": createServiceNow,
  "@opencode-ai/powerautomate-provider": createPowerAutomate,
  "@opencode-ai/cdp-provider": createCDP,
  "@opencode-ai/cdp-web-provider": createCDPWeb,
}

const CDP_WEB = "@opencode-ai/cdp-web-provider"

export default Plugin.define({
  id: "personal.providers",
  async setup(ctx) {
    await ctx.aisdk.hook("sdk", (evt) => {
      const factory = factories[evt.package]
      if (!factory || evt.sdk) return
      // `timeout` is a host-reserved setting (whole-request ms) and is stripped
      // from provider options; cdp-web means seconds, so hand it back verbatim.
      const timeout = evt.package === CDP_WEB ? evt.model.settings?.timeout : undefined
      evt.sdk = factory(timeout === undefined ? evt.options : { ...evt.options, timeout })
    })

    // One language model instance serves every session, so cdp-web reads the
    // session per call from this header to bind tabs and persist the Copilot
    // conversation ref.
    await ctx.session.hook("model.request", (evt) => {
      evt.headers[SESSION_HEADER] = evt.sessionID
    })

    await ctx.shell.hook("create.before", (evt) => {
      Object.assign(evt.env, venvEnv(evt.env))
    })

    // A clean exit frees this process's cdp-web tab claims immediately; crashes
    // still fall back to dead-PID + TTL cleanup in claims.ts.
    return () => releaseOwnClaims().catch(() => {})
  },
})

// PYTHON_VENV makes a venv ambient for every shell command: its bin/Scripts dir
// is prepended to PATH and VIRTUAL_ENV is set, as if activated. No-op if unset.
function venvEnv(env: Record<string, string | undefined>) {
  const raw = process.env.PYTHON_VENV
  if (!raw) return {}
  // The user var may be REG_EXPAND_SZ ("%userprofile%\\venv") and arrive
  // unexpanded, which would inject a bogus literal path.
  const root = raw
    .replace(/%([^%]+)%/g, (whole, name) => process.env[name] ?? whole)
    .replace(/\$\{?([A-Za-z_][A-Za-z0-9_]*)\}?/g, (whole, name) => process.env[name] ?? whole)
  const win = process.platform === "win32"
  const bin = path.join(root, win ? "Scripts" : "bin")
  // Windows inherits "Path", not "PATH". Writing a second, differently-cased key
  // leaves CreateProcess picking one ambiguously, so reuse the existing casing.
  const key = Object.keys(env).find((name) => name.toLowerCase() === "path") ?? "PATH"
  const current = env[key]
  return { VIRTUAL_ENV: root, [key]: current ? `${bin}${win ? ";" : ":"}${current}` : bin }
}
