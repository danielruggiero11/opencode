# Personal providers

ServiceNow, CDP and CDP-Web (M365 / Word Copilot) providers, loaded into
the `upgrade-v2` build as an external plugin. **There are no edits to core.** Upstream
upgrades only need this package to keep compiling against `@opencode/plugin`.

## Run

The plugin is always loaded from source, never compiled in. Any opencode binary that
starts with `OPENCODE_CONFIG` pointing at [`opencode.jsonc`](opencode.jsonc) reads
`./src/plugin.ts` from this folder on launch. That overlay only registers this package
as a plugin (`"plugins": ["./"]`). The provider entries stay in the shared
`~/.config/opencode/opencode.jsonc` in the legacy `provider`/`npm`/`options` shape, which
upstream migrates automatically.

| What changed | What to do |
|---|---|
| Anything in this package (pulled or edited) | Restart opencode. No rebuild. |
| opencode core (`packages/core`, `cli`, `tui`, server, ...) | Rebuild the exe |

There are two ways to launch it:

- **Compiled exe (normal use).** Set the user env var `OPENCODE_CONFIG` to this machine's
  path to `opencode.jsonc`, then run `opencode`. The path is machine-specific: on another
  computer it must match where that repo lives. Check it with
  `[Environment]::GetEnvironmentVariable('OPENCODE_CONFIG','User')`.
- **Source launcher (developing core).**
  `.\packages\plugins\personal-providers\script\opencode-upgrade.ps1 --standalone`.
  It sets `OPENCODE_CONFIG` for the session and runs core from source too. Use
  `--standalone` so the server inherits the overlay; the default background service is
  shared and does not see it.

To rebuild the exe (what Dispatch's Recompile does), run from `packages/cli`:
`$env:OPENCODE_CHANNEL='personal-edits'; bunx bun@1.4.4 run script/build.ts --single --skip-web-ui --skip-install`.
The channel pins the DB to `opencode-personal-edits.db`. The exe lands in
`dist/cli-windows-x64/bin`. Only needed for core changes, not for this plugin.

The launcher runs Bun **1.4.4** (`packageManager` in the root `package.json`) through
`bunx`. Under Bun 1.3.x, resolve errors are not `instanceof Error`, so upstream's plugin host
fails to load any local plugin directory.

## How it plugs in ([`src/plugin.ts`](src/plugin.ts))

| Hook | Purpose |
|---|---|
| `aisdk` `sdk` | Maps the three config package names to our `LanguageModelV3` factories. It runs before the host's npm loader, so nothing is fetched from the registry. It restores cdp-web's `timeout` (seconds), which the host otherwise reserves as a whole-request timeout in ms. |
| `session` `model.request` | Sends the session ID as `x-opencode-session-id`. One model instance serves every session, so cdp-web binds tabs per call and persists the Copilot conversation ref and token totals in `<state>/cdp-web-sessions/` ([`session-store.ts`](src/cdp-web/session-store.ts)). |
| `shell` `create.before` | Ambient `PYTHON_VENV`: puts the venv `Scripts`/`bin` on PATH, using the existing `Path` casing, and sets `VIRTUAL_ENV`. |
| setup cleanup | Releases this process's cdp-web tab claims on a clean exit. |

## Logs

Providers run outside the host's Effect logger and append to
`<xdgData>/opencode/log/personal-providers.log`. Lines keep the `service=<name>` shape
(`service=cdp-web`, `service=shim`, `service=servicenow`).

## Docs

- [`docs/providers/cdp-web.md`](docs/providers/cdp-web.md): root causes for ServiceNow
  template stripping, PowerShell quoting, tool-call JSON repair, Copilot HTML, the Word
  engine, SignalR, selectors and reauth. Read it before debugging these providers.
- [`src/servicenow/INSTANCE-SETUP.md`](src/servicenow/INSTANCE-SETUP.md),
  [`src/servicenow/AGENTS.md`](src/servicenow/AGENTS.md)

## Dropped from `personal-edits` (upstream covers them)

- Spawner exit/close hang fix and process drain: upstream settles on `close` and discards
  output from detached descendants 1s after exit (`util/src/cross-spawn-spawner.ts`).
- Shell tool and `!` command edits: rewritten upstream as tracked background shells.
- Lumen advertise-time deny filter: upstream hides wholly-denied tools (`core/src/tool.ts`).
- `compaction-reframe.ts` plugin: upstream replays summaries as a user-side
  `<conversation-checkpoint>`.

## Not ported

- The `opencode sidecar` subcommand. Run `bun run sidecar` from this package instead. A
  supervisor that expects the compiled subcommand, such as Lumen Lite, needs repointing.
