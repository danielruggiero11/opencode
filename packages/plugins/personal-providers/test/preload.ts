import fs from "fs"
import os from "os"
import path from "path"

// Global.Path reads the XDG roots at import time, so without this the parser
// tests append their recovery lines to the real personal-providers.log and
// write cdp-web state into the real state directory.
const home = fs.mkdtempSync(path.join(os.tmpdir(), "oc-pp-"))
process.env.XDG_DATA_HOME = path.join(home, ".local", "share")
process.env.XDG_STATE_HOME = path.join(home, ".local", "state")
process.env.XDG_CACHE_HOME = path.join(home, ".cache")
process.env.XDG_CONFIG_HOME = path.join(home, ".config")

process.once("exit", () => {
  try {
    fs.rmSync(home, { recursive: true, force: true, maxRetries: 3, retryDelay: 25 })
  } catch {}
})
