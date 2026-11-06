/**
 * driver-word.ts – Word Online Copilot bootstrap (engine="word").
 *
 * Word Online embeds the Copilot ("Chat with Copilot") pane in a nested
 * cross-origin OOPIF. These helpers open that pane on the top document, resolve
 * the Copilot frame's CDP sessionId, and drive frame-local actions that the
 * shared driver-dom functions don't cover (new chat). Once the frame is
 * resolved and set as the client's `defaultSessionId`, the SAME driver-dom
 * functions (checkComposer, sendPrompt, awaitResponse, extractResponseRaw) run
 * against the Copilot OOPIF unchanged — see model.ts.
 *
 * All selectors are identical to the m365/desktop BizChat component; the only
 * difference is that they resolve INSIDE the Copilot OOPIF rather than the top
 * document. Empirically proven Sep 4 2026 on a live Word tab (plan doc §
 * "Empirically Proven").
 */
import { CDPClient } from "./client"
import { Log } from "@opencode-ai/core/util/log"

const log = Log.create({ service: "cdp-web" })
function _fmt(a: unknown): string {
  if (typeof a === "string") return a
  if (a instanceof Error) return a.message
  try { return JSON.stringify(a) } catch { return String(a) }
}
function dlog(...args: unknown[]): void {
  log.error(args.map(_fmt).join(" "))
}

function sleep(ms: number): Promise<void> {
  return new Promise((r) => setTimeout(r, ms))
}

/** The BizChat composer id — present only inside the Copilot OOPIF once mounted. */
export const COPILOT_COMPOSER_ID = "m365-chat-editor-target-element"

/**
 * JS expression (truthy on match) used with client.waitForFrameSession to find
 * the Copilot OOPIF: the frame whose document holds the BizChat composer.
 *
 * Existence-only ON PURPOSE. Word preloads the taskpane
 * (`taskpane.html?preload=1`, `IsCopilotPreloaded:"true"`) with the composer
 * already in the DOM while the pane is still collapsed, so this matches a hidden
 * frame too — that is correct for *finding* the frame, and wrong for deciding
 * whether the pane is open. Use `wordPaneOpen()` for the latter.
 *
 * Do NOT try to detect collapse from in here. An element's `offsetParent` /
 * `getClientRects()` are computed within its OWN document, and the pane is
 * collapsed by the PARENT (the editor shrinks the containing iframe to width 0).
 * Verified live (Oct 6 2026): with the sidebar shut, a visibility-strict version
 * of this probe still returned true — in-document geometry cannot see an
 * ancestor iframe's box.
 */
export const COPILOT_FRAME_PROBE = `!!document.querySelector('#${COPILOT_COMPOSER_ID}')`

/**
 * JS expression (truthy on match) that finds the Word editor frame — the one
 * holding the "Chat with Copilot" ribbon entry point. IMPORTANT: this button is
 * NOT on the top SharePoint document; the Word editor is itself an OOPIF
 * (WacFrame_Word_0 → officeapps.live.com/we/wordeditorframe.aspx), so the button
 * lives inside that frame. We therefore search the attached frame sessions for
 * it, not the top document.
 */
export const WORD_SHELL_PROBE = `!!(document.querySelector('#CopilotDAB') || document.querySelector('[aria-label="Chat with Copilot"]'))`

/**
 * Dump every attached OOPIF session (type + url + whether it holds the shell
 * button or the Copilot composer) to the log. Invaluable when a selector or the
 * frame topology shifts — the next run shows exactly what frames exist.
 */
export async function dumpFrames(client: CDPClient): Promise<void> {
  const lines: string[] = []
  for (const [sid, info] of client.sessions) {
    const type = info?.type
    const url = (info?.url || "").slice(0, 90)
    let dab = "?"
    let composer = "?"
    if (type === "iframe" || type === "page" || type === "webview") {
      try {
        await client.send("Runtime.enable", undefined, sid)
        dab = (await client.evaluate(WORD_SHELL_PROBE, sid)) ? "DAB" : "-"
        composer = (await client.evaluate(COPILOT_FRAME_PROBE, sid)) ? "COMPOSER" : "-"
      } catch {
        dab = "err"
      }
    }
    lines.push(`  [${type}] ${dab} ${composer} ${url}`)
  }
  dlog(`[cdp-web word] attached frames (${client.sessions.size}):\n${lines.join("\n") || "  (none)"}`)
}

/**
 * Wait for the Word editor frame (holding the "Chat with Copilot" entry point)
 * to attach and finish loading. Word's SharePoint→WAC boot chain is slow and the
 * editor is a nested OOPIF, so we poll the attached frame sessions (not the top
 * document) up to timeoutMs. Returns the shell frame's sessionId, or null.
 */
export async function waitForWordShell(client: CDPClient, timeoutMs = 60_000): Promise<string | null> {
  const deadline = Date.now() + timeoutMs
  let dumped = false
  while (Date.now() < deadline) {
    const sid = await client.findFrameSession(WORD_SHELL_PROBE)
    if (sid) return sid
    // One diagnostic dump partway through so a failure is debuggable.
    if (!dumped && Date.now() > deadline - timeoutMs + 15_000) {
      await dumpFrames(client).catch(() => {})
      dumped = true
    }
    await sleep(1000)
  }
  await dumpFrames(client).catch(() => {})
  return null
}

/**
 * Is the Copilot side panel actually EXPANDED?
 *
 * Must be evaluated in the Word editor frame (`shellSid`), not the taskpane —
 * the pane is collapsed by the parent, and the taskpane's own document cannot
 * observe its host iframe's box.
 *
 * The signal is WIDTH, not visibility. Verified live with the sidebar shut
 * (Oct 6 2026): the taskpane iframe and both `WACTaskPaneContainer*` wrappers
 * all report `visible:true` with a box of `0x796` — full height, zero width.
 * Open is ~380 (`DefaultPaneWidth:"380"` in the host settings). So anything
 * narrower than a small threshold is collapsed.
 */
export async function wordPaneOpen(client: CDPClient, shellSid: string): Promise<boolean> {
  const w = await client.evaluate(
    `
    (() => {
      const f = [...document.querySelectorAll('iframe')]
        .find((el) => (el.src || '').includes('resources.office.net'));
      if (f) return Math.round(f.getBoundingClientRect().width);
      const c = document.querySelector('#TaskPaneContentAppForOfficePanel0')
        || document.querySelector('.WACTaskPaneContainer');
      return c ? Math.round(c.getBoundingClientRect().width) : 0;
    })()
  `,
    shellSid,
  )
  return typeof w === "number" && w > 80
}

/**
 * Open the BizChat "Chat with Copilot" side panel by clicking `#CopilotDAB`
 * INSIDE the Word editor frame (`shellSid`). We deliberately use `#CopilotDAB`
 * and IGNORE "Edit with Copilot" (`#CopilotDraftInDocument-Floatie") — the
 * parking doc exists only for Word's token allocation; we don't need
 * document-aware responses.
 *
 * IMPORTANT: wait for the button to be LAID OUT before clicking. Word defers
 * ribbon layout (`DeferRibbonToInteractivityReadyInMWeb` flight), so
 * `#CopilotDAB` exists in the DOM at `0x0` for a while after the frame is
 * otherwise ready. Verified live (Oct 6 2026): the same selector in the same
 * frame measured `0,0 0x0` on one pass and `1844,844 44x44` moments later — a
 * `.click()` on the zero-box node silently does nothing while still returning
 * success, which is exactly why the pane never expanded.
 *
 * Returns true only once the pane is actually expanded.
 */
export async function openCopilotPane(client: CDPClient, shellSid: string): Promise<boolean> {
  if (await wordPaneOpen(client, shellSid)) return true

  const deadline = Date.now() + 20_000
  while (Date.now() < deadline) {
    const state = await client.evaluate(
      `
      (() => {
        const btn = document.querySelector('#CopilotDAB')
          || document.querySelector('[aria-label="Chat with Copilot"]')
          || document.querySelector('#dabButton');
        if (!btn) return 'absent';
        const r = btn.getBoundingClientRect();
        if (r.width < 4 || r.height < 4) return 'unlaid';
        btn.click();
        return 'clicked';
      })()
    `,
      shellSid,
    )
    if (state === "clicked") {
      // Pane expansion is animated; poll rather than assume.
      for (let i = 0; i < 12; i++) {
        await sleep(500)
        if (await wordPaneOpen(client, shellSid)) {
          dlog("[cdp-web word] Copilot pane expanded")
          return true
        }
      }
      dlog("[cdp-web word] clicked #CopilotDAB but pane did not expand — retrying")
    } else {
      dlog(`[cdp-web word] #CopilotDAB ${state} (ribbon not laid out yet) — waiting`)
    }
    await sleep(1000)
  }
  return await wordPaneOpen(client, shellSid)
}

/**
 * Open the pane (if not already mounted) and resolve the Copilot OOPIF's CDP
 * sessionId (the frame whose document holds the BizChat composer). Clicks
 * `#CopilotDAB` in the Word editor frame (`shellSid`), then waits for the Copilot
 * chat frame — a child of the editor frame — to attach onto our socket. Retries
 * the click because the composer frame can mount a beat after the click. Returns
 * the composer frame sessionId or null on timeout.
 */
export async function resolveCopilotFrame(client: CDPClient, shellSid: string, timeoutMs = 30_000): Promise<string | null> {
  const deadline = Date.now() + timeoutMs
  // Only short-circuit when the pane is ACTUALLY EXPANDED. The preloaded
  // taskpane satisfies COPILOT_FRAME_PROBE with the sidebar shut, so returning
  // on the probe alone skipped the pane-open click entirely — the prompt then
  // sent into a collapsed pane and no reply was ever readable.
  let sid = await client.findFrameSession(COPILOT_FRAME_PROBE)
  if (sid && (await wordPaneOpen(client, shellSid))) return sid

  while (Date.now() < deadline) {
    const opened = await openCopilotPane(client, shellSid).catch(() => false)
    if (!opened) dlog("[cdp-web word] #CopilotDAB not clickable yet in shell frame…")
    sid = await client.waitForFrameSession(COPILOT_FRAME_PROBE, 4000)
    if (sid) {
      dlog(`[cdp-web word] resolved Copilot frame session ${sid}`)
      return sid
    }
    dlog("[cdp-web word] Copilot composer frame not resolved yet, re-clicking pane…")
  }
  await dumpFrames(client).catch(() => {})
  return null
}

/**
 * Neutralize Word's document-assistant persona at the wire level.
 *
 * ROOT CAUSE (proven from captured SENT envelopes, Sep 8 2026): the Word Copilot
 * surface stamps every outgoing `type:4 target:"chat"` SignalR invocation with a
 * server-side agent binding — `gpts: [{ id: "WordDraftingAgent", … }]` — plus
 * `localPluginAllowedHost: "document"`. That agent carries its own system framing
 * ("you are the Word drafting assistant, you work inside this document"), which
 * sits UNDERNEATH our composer prompt at the service layer and makes Opus refuse
 * agentic/coding tool calls. The model (tone="Claude_Opus") and our prompt are
 * byte-identical to general chat; only this envelope field differs. The general
 * chat surface binds the neutral `bizchat-as-gpt-scenario` agent instead.
 *
 * We can't change these fields from the composer (Word's client builds the
 * envelope internally), so we monkeypatch `WebSocket.prototype.send` INSIDE the
 * Copilot OOPIF and rewrite every outgoing `type:4 target:"chat"` invocation:
 *   1. `gpts` → the neutral `bizchat-as-gpt-scenario` agent (drops the Word
 *      drafting-assistant persona).
 *   2. drop `localPluginAllowedHost` (document grounding).
 *   3. force `tone: "Claude_Opus"`. The Word engine is Opus-only, and a REOPENED
 *      Word conversation frequently loses both Claude options from the pane's
 *      model picker (only GPT remains selectable), which would otherwise send
 *      a GPT tone. Stamping the tone here pins Opus regardless of the UI state.
 *
 * `source` stays "word" so the turn still bills against Word's token allocation
 * (the whole point of this engine) — forcing the tone does NOT change the bucket,
 * only which model serves the turn within it.
 *
 * The patch is prototype-level and idempotent (guarded by a window flag), so it
 * survives new-chat re-renders and covers a socket created after injection. It
 * MUST be installed before the first sendPrompt of the session.
 */
/**
 * Whether the surface masquerade is active. Default ON; set CDP_WORD_MASK_SURFACE
 * to 0/false/no/off to opt out. Mirrors `htmlEscapeEnabled` in html-escape.ts.
 */
function maskSurfaceEnabled(): boolean {
  const v = process.env["CDP_WORD_MASK_SURFACE"]
  if (v === undefined) return true
  const s = v.trim().toLowerCase()
  return !(s === "" || s === "0" || s === "false" || s === "no" || s === "off")
}

export async function installEnvelopeRewrite(client: CDPClient, frameSid: string): Promise<boolean> {
  // Surface masquerade (env-gated, default ON — see maskSurfaceEnabled).
  //
  // Neutralizing `gpts` (WordDraftingAgent → bizchat-as-gpt-scenario) + forcing
  // Claude_Opus fixed the *explicit* agent persona, but the outgoing envelope
  // still identifies the SURFACE as Word — `source:"word"`,
  // clientInfo.{clientPlatform:"web", clientAppName:"MetaOS", clientEntrypoint:"word"}.
  // A live field-level diff (word vs. general M365 chat, both sending the SAME
  // neutral gpt) showed general chat — which NEVER refuses agentic work — uses
  // `source:"officeweb"` + clientInfo.{clientPlatform:"mcmcopilot-web",
  // clientAppName:"Office", clientEntrypoint:"mcmcopilot-officeweb",
  // ProductCategory:"Chat", productEntryPoint:"ChatPanel"}. The backend appears
  // to derive a fallback surface-persona ("you are the in-Word assistant, no
  // local execution") from this host-identity cluster, which resurfaces on some
  // turns and produces the "I'm running under a different environment" refusal
  // that resending instructions cannot beat. This rewrites the whole cluster to
  // the officeweb values so no Word surface identity remains to fall back to.
  // Enabled by DEFAULT. Set CDP_WORD_MASK_SURFACE=0 (or false/no/off) to disable
  // and fall back to the Word host identity, e.g. to A/B the behavior. Billing
  // caveat: billing is believed to follow the connection's access token (Word
  // allocation), not this `source` string — verify token spend if that matters.
  const maskSurface = maskSurfaceEnabled()
  const patch = `
    (() => {
      // Config lives on the window and is refreshed on EVERY install so that
      // flipping the env toggle between runs takes effect immediately. Baking it
      // in as a literal inside the send closure (behind a boolean guard) meant a
      // tab left open from a prior run — we never close tabs, and a prototype
      // patch survives new chats AND opencode restarts — kept applying the OLD
      // flag forever. The send handler reads the live cfg instead.
      const VERSION = 2;
      window.__cdpEnvWordCfg = { mask: ${maskSurface ? "true" : "false"} };
      // Correct patch version already installed — the cfg refresh above is
      // enough to update the live send handler.
      if (window.__cdpEnvRewrite === VERSION) return 'updated-cfg';
      // A prior version (or the old boolean-guarded build) may have wrapped send
      // without saving the original. Restore it if we have it; otherwise the tab
      // needs a reload to unwrap.
      if (typeof window.__cdpEnvWordOrigSend === "function") {
        WebSocket.prototype.send = window.__cdpEnvWordOrigSend;
      } else if (window.__cdpEnvRewrite) {
        return 'stale-needs-reload';
      }
      const RS = String.fromCharCode(30); // SignalR record separator (\\x1e)
      const NEUTRAL_GPT = {
        id: "bizchat-as-gpt-scenario",
        source: "BuiltInAgents",
        clientOverrides: {
          capabilities: [{ name: "GraphConnectors" }, { name: "WebSearch" }, { name: "WorkSearch" }],
        },
      };
      const origSend = WebSocket.prototype.send;
      window.__cdpEnvWordOrigSend = origSend;
      WebSocket.prototype.send = function (data) {
        const cfg = window.__cdpEnvWordCfg || {};
        const MASK = !!cfg.mask;
        try {
          if (typeof data === "string" && data.indexOf('"target":"chat"') !== -1) {
            const parts = data.split(RS).filter(Boolean);
            let changed = false;
            const out = parts.map((p) => {
              let obj;
              try { obj = JSON.parse(p); } catch { return p; }
              if (obj && obj.type === 4 && obj.target === "chat" && Array.isArray(obj.arguments)) {
                let touched = false;
                for (const a of obj.arguments) {
                  if (!a || typeof a !== "object") continue;
                  // Only the chat payload argument carries these; skip others.
                  if (!(a.gpts || a.message || a.optionsSets)) continue;
                  if (Array.isArray(a.gpts) && a.gpts.some((g) => g && g.id === "WordDraftingAgent")) {
                    a.gpts = [NEUTRAL_GPT];
                  }
                  if ("localPluginAllowedHost" in a) delete a.localPluginAllowedHost;
                  a.tone = "Claude_Opus";
                  if (MASK) {
                    // Masquerade the SURFACE as general officeweb chat so no Word
                    // host identity remains for the backend to fall back to.
                    a.source = "officeweb";
                    if (a.clientInfo && typeof a.clientInfo === "object") {
                      a.clientInfo.clientPlatform = "mcmcopilot-web";
                      a.clientInfo.clientAppName = "Office";
                      a.clientInfo.clientEntrypoint = "mcmcopilot-officeweb";
                      a.clientInfo.ProductCategory = "Chat";
                      a.clientInfo.productEntryPoint = "ChatPanel";
                    }
                    if (a.message && typeof a.message === "object" && a.message.clientInfo && typeof a.message.clientInfo === "object") {
                      a.message.clientInfo.clientPlatform = "mcmcopilot-web";
                      a.message.clientInfo.clientAppName = "Office";
                      a.message.clientInfo.clientEntrypoint = "mcmcopilot-officeweb";
                      a.message.clientInfo.ProductCategory = "Chat";
                      a.message.clientInfo.productEntryPoint = "ChatPanel";
                    }
                  }
                  touched = true;
                }
                if (touched) { changed = true; return JSON.stringify(obj); }
              }
              return p;
            });
            if (changed) {
              data = out.join(RS) + RS;
              window.__cdpEnvRewriteCount = (window.__cdpEnvRewriteCount || 0) + 1;
            }
          }
        } catch (e) { /* fall through: never break the send */ }
        return origSend.call(this, data);
      };
      window.__cdpEnvRewrite = VERSION;
      return 'installed';
    })()
  `
  const result = await client.evaluate(patch, frameSid).catch((e) => {
    dlog("[cdp-web word] envelope rewrite injection failed:", e)
    return null
  })
  dlog(`[cdp-web word] envelope rewrite: ${result} (maskSurface=${maskSurface})`)
  if (result === "stale-needs-reload") {
    dlog("[cdp-web word] envelope rewrite: old patch build wrapped send without saving the original — reload the Word tab to pick up the current config")
  }
  return result === "installed" || result === "updated-cfg"
}

/**
 * Start a fresh Copilot conversation inside the pane (functional isolation).
 * Word Copilot has no temporary-chat toggle, so we just click New Chat per
 * request; history accrues in the pane but does not affect responses. Runs
 * inside the Copilot OOPIF via the client's defaultSessionId. Uses a plain DOM
 * .click() (not a Fluent coordinate click), so it does not depend on the
 * Phase-4 cross-frame coordinate-click work.
 */
export async function wordOpenNewChat(client: CDPClient): Promise<boolean> {
  const clicked = await client.evaluate(`
    (() => {
      const btn = document.querySelector('[data-testid="newChatButton"]')
        || document.querySelector('#new-chat-button')
        || document.querySelector('[aria-label="New chat"]');
      if (!btn) return false;
      btn.click();
      return true;
    })()
  `)
  if (clicked === true) {
    await sleep(1200)
    // Re-assert Runtime in the frame after the pane re-renders the chat.
    await client.send("Runtime.enable", {}).catch(() => {})
    await sleep(300)
    return true
  }
  dlog("[cdp-web word] wordOpenNewChat: no new-chat button found (continuing on current chat)")
  return false
}

/**
 * Start a fresh TEMPORARY Copilot conversation inside the Word pane. Unlike a
 * plain New Chat (which persists to the pane's chat history), a temporary chat
 * is not saved — the whole point is to avoid cluttering the user's Copilot
 * history with agentic runs.
 *
 * There is no standalone button: "New temporary chat" is a Fluent `menuitem`
 * that lives inside the flyout opened by `#moreButton` (aria-label
 * "Open Copilot chats and more", aria-haspopup="menu"). Empirically confirmed on
 * a live Word tab (Sep 9 2026): open the flyout, click the menuitem, and the
 * pane header switches to "Temporary chat" with the composer still mounted.
 *
 * Two phases (a single sync evaluate can't wait for the flyout to render):
 *   1. Open the more-menu — but only if it isn't already expanded, since
 *      clicking `#moreButton` TOGGLES it (a second click would close it).
 *   2. Click the visible `[role="menuitem"]` whose text is "New temporary chat".
 * Runs inside the Copilot OOPIF via the client's defaultSessionId.
 */
export async function wordOpenTempChat(client: CDPClient): Promise<boolean> {
  // Phase 1: ensure the flyout is open.
  const opened = await client.evaluate(`
    (() => {
      const more = document.getElementById('moreButton')
        || document.querySelector('[aria-label="Open Copilot chats and more"]');
      if (!more) return 'no-trigger';
      if (more.getAttribute('aria-expanded') !== 'true') { more.click(); return 'opened'; }
      return 'already-open';
    })()
  `)
  if (opened === "no-trigger") {
    dlog("[cdp-web word] wordOpenTempChat: #moreButton not found — falling back to plain new chat")
    return await wordOpenNewChat(client)
  }
  await sleep(700)

  // Phase 2: click the "New temporary chat" menuitem.
  const clicked = await client.evaluate(`
    (() => {
      for (const el of document.querySelectorAll('[role="menuitem"]')) {
        const t = (el.innerText || el.textContent || '').trim();
        if (/^New temporary chat$/i.test(t)) { if (!el.offsetParent) return 'hidden'; el.click(); return 'clicked'; }
      }
      return 'not-found';
    })()
  `)
  if (clicked === "clicked") {
    await sleep(1200)
    // Re-assert Runtime in the frame after the pane re-renders the chat.
    await client.send("Runtime.enable", {}).catch(() => {})
    await sleep(300)
    return true
  }
  dlog(`[cdp-web word] wordOpenTempChat: temp menuitem ${clicked} — falling back to plain new chat`)
  return await wordOpenNewChat(client)
}

/**
 * Select a real model in the Word Copilot pane (e.g. "Claude Opus").
 *
 * The pane's model picker is NOT the M365 `#gptModeSwitcher` / overflow-menu
 * structure that `setEffort` drives — neither selector exists here. It is a
 * Fluent CapabilityPicker nested in the `#moreButton` flyout, and every row is
 * `role="option"` (NOT `menuitem`/`menuitemradio`), which is why role-filtered
 * queries and `clickRadioItem` both miss it entirely. Verified live (Oct 6 2026):
 *
 *   [role="menu"]
 *     div#m365-menurNN role=option aria-haspopup=menu  -> "Auto" | "Claude" | "GPT"
 *       (submenu) div role=option aria-selected=true|false
 *                   -> "Claude Opus 5.5" | "Claude Sonnet 5"
 *
 * Three phases, since one sync evaluate can't wait for each popup to render.
 * The family row is matched on its FIRST LINE only: once its submenu is open,
 * that row's innerText becomes "Claude\nClaude Opus 5.5". The leaf is matched by
 * PREFIX so the vendor's version suffix can drift ("Claude Opus 5.5" -> 6).
 *
 * Only the leaf rows carry `aria-selected`, so selection is verifiable — but
 * nothing exposes the current model before the submenu is opened, so there is no
 * cheap "already correct, skip" check.
 *
 * This is belt-and-braces with the SignalR `tone: "Claude_Opus"` stamp in
 * `installEnvelopeRewrite`: the tone stamp alone does not reliably enable tool
 * calling, so the UI must agree. Non-fatal — returns false and lets the turn
 * proceed on whatever the pane had selected.
 */
export async function wordSelectModel(client: CDPClient, target = "Claude Opus"): Promise<boolean> {
  const family = target.split(" ")[0]

  // Wait for the picker trigger to EXIST AND BE LAID OUT. A freshly opened pane
  // is still booting: #moreButton (and the role=option rows behind it) mount a
  // beat later. Observed: on a cold pane every phase below returned 'not-found',
  // this function logged and returned false, and the turn went out on Auto.
  const ready = Date.now() + 25_000
  let haveTrigger = false
  while (Date.now() < ready) {
    const st = await client.evaluate(`
      (() => {
        const more = document.getElementById('moreButton')
          || document.querySelector('[aria-label="Open Copilot chats and more"]');
        if (!more) return 'absent';
        const r = more.getBoundingClientRect();
        return (r.width < 4 || r.height < 4) ? 'unlaid' : 'ready';
      })()
    `)
    if (st === "ready") {
      haveTrigger = true
      break
    }
    await sleep(700)
  }
  if (!haveTrigger) {
    dlog("[cdp-web word] wordSelectModel: #moreButton never became ready — leaving model as-is")
    return false
  }

  // Up to 3 attempts: a cold pane can mount the trigger before the option rows.
  for (let attempt = 1; attempt <= 3; attempt++) {
    if (await wordSelectModelOnce(client, family, target)) return true
    dlog(`[cdp-web word] wordSelectModel: attempt ${attempt} did not stick — retrying`)
    // Leave the flyout shut between attempts so phase 1 starts from a known state.
    await wordShutPicker(client)
    await sleep(1200)
  }
  dlog(`[cdp-web word] wordSelectModel: could not select "${target}" — turn will use whatever the pane has`)
  return false
}

/** Count of currently visible picker rows. The only trustworthy open/shut signal. */
const WORD_VISIBLE_OPTIONS = `
  [...document.querySelectorAll('[role="option"]')]
    .filter((e) => e.offsetParent || e.getClientRects().length).length
`

/**
 * Open the #moreButton flyout and wait until its rows are actually rendered.
 *
 * Do NOT drive this off `aria-expanded` alone plus a fixed sleep. Verified live
 * (probe 11): clicking a FAMILY row does not close the flyout, it expands a
 * submenu (even "Auto" has children: Quick Response / Think Deeper), so the
 * flyout can already be open on a submenu when we arrive. Only LEAF selection
 * closes it. And after a close+reopen the rows need well over 900ms to re-render,
 * which is exactly how a fixed-sleep version produced spurious 'not-found'.
 */
async function wordOpenPicker(client: CDPClient): Promise<boolean> {
  const deadline = Date.now() + 12_000
  while (Date.now() < deadline) {
    if ((await client.evaluate(WORD_VISIBLE_OPTIONS)) > 0) return true
    const r = await client.evaluate(`
      (() => {
        const more = document.getElementById('moreButton')
          || document.querySelector('[aria-label="Open Copilot chats and more"]');
        if (!more) return 'no-trigger';
        more.click();
        return 'clicked';
      })()
    `)
    if (r === "no-trigger") return false
    await sleep(900)
  }
  return (await client.evaluate(WORD_VISIBLE_OPTIONS)) > 0
}

/** Wait for a leaf row matching `target` (prefix, single-line) to be rendered. */
async function wordWaitLeaf(client: CDPClient, target: string): Promise<boolean> {
  const expr = `
    (() => {
      const WANT = ${JSON.stringify(target)};
      for (const el of document.querySelectorAll('[role="option"]')) {
        if (!el.offsetParent && el.getClientRects().length === 0) continue;
        const t = (el.innerText || el.textContent || '').trim();
        if (t.startsWith(WANT) && !t.includes('\\n')) return true;
      }
      return false;
    })()
  `
  const deadline = Date.now() + 8_000
  while (Date.now() < deadline) {
    if ((await client.evaluate(expr)) === true) return true
    await sleep(400)
  }
  return false
}

/** Close the flyout, confirming by row disappearance rather than by attribute. */
async function wordShutPicker(client: CDPClient): Promise<void> {
  for (let i = 0; i < 4; i++) {
    if ((await client.evaluate(WORD_VISIBLE_OPTIONS)) === 0) return
    await client
      .evaluate(`(() => { const m = document.getElementById('moreButton'); if (m) m.click(); return 1; })()`)
      .catch(() => {})
    await sleep(700)
  }
}

/** One open->family->leaf->verify pass. Returns true only if verified selected. */
async function wordSelectModelOnce(client: CDPClient, family: string, target: string): Promise<boolean> {
  // Phase 1: flyout open with rows rendered.
  if (!(await wordOpenPicker(client))) {
    dlog("[cdp-web word] wordSelectModel: picker rows never appeared — leaving model as-is")
    return false
  }

  // Phase 2: open the family submenu ("Claude"). First-line match.
  const fam = await client.evaluate(`
    (() => {
      const WANT = ${JSON.stringify(family)};
      for (const el of document.querySelectorAll('[role="option"]')) {
        if (!el.offsetParent && el.getClientRects().length === 0) continue;
        const first = (el.innerText || el.textContent || '').trim().split('\\n')[0].trim();
        if (first === WANT) {
          el.dispatchEvent(new MouseEvent('mouseover', { bubbles: true }));
          el.dispatchEvent(new MouseEvent('mouseenter', { bubbles: true }));
          el.click();
          return 'clicked';
        }
      }
      return 'not-found';
    })()
  `)
  if (fam !== "clicked") {
    dlog(`[cdp-web word] wordSelectModel: family row "${family}" ${fam} — leaving model as-is`)
    return false
  }
  // Wait for the submenu to actually render the leaf, rather than sleeping a
  // guessed interval. Probe 11 showed a close+reopen can take well over 900ms.
  if (!(await wordWaitLeaf(client, target))) {
    dlog(`[cdp-web word] wordSelectModel: leaf "${target}" never rendered — leaving model as-is`)
    return false
  }

  // Phase 3: pick the leaf by prefix, so a version bump still matches.
  const leaf = await client.evaluate(`
    (() => {
      const WANT = ${JSON.stringify(target)};
      for (const el of document.querySelectorAll('[role="option"]')) {
        if (!el.offsetParent && el.getClientRects().length === 0) continue;
        const t = (el.innerText || el.textContent || '').trim();
        if (t.startsWith(WANT) && !t.includes('\\n')) {
          el.dispatchEvent(new MouseEvent('mouseover', { bubbles: true }));
          el.dispatchEvent(new MouseEvent('mouseenter', { bubbles: true }));
          el.click();
          return 'clicked:' + t.slice(0, 40);
        }
      }
      return 'not-found';
    })()
  `)
  if (typeof leaf !== "string" || !leaf.startsWith("clicked")) {
    dlog(`[cdp-web word] wordSelectModel: leaf "${target}" ${leaf} — leaving model as-is`)
    return false
  }
  await sleep(1200)
  dlog(`[cdp-web word] wordSelectModel: ${leaf}`)

  // Phase 4: VERIFY. A click that lands on a half-booted picker can report
  // success and still leave the pane on Auto (observed: cold pane -> turn sent
  // on Auto with no tool calling). Re-open the flyout + family submenu and read
  // `aria-selected` on the leaf, which probe 5 confirmed the picker exposes.
  // Selecting a leaf closes the flyout, so this genuinely needs a fresh open.
  if (!(await wordOpenPicker(client))) {
    dlog("[cdp-web word] wordSelectModel: could not reopen picker to verify")
    return false
  }
  await client
    .evaluate(`
      (() => {
        const WANT = ${JSON.stringify(family)};
        for (const el of document.querySelectorAll('[role="option"]')) {
          if (!el.offsetParent && el.getClientRects().length === 0) continue;
          const first = (el.innerText || el.textContent || '').trim().split('\\n')[0].trim();
          if (first === WANT) { el.click(); return 1; }
        }
        return 0;
      })()
    `)
    .catch(() => {})
  await wordWaitLeaf(client, target)
  const verified = await client.evaluate(`
    (() => {
      const WANT = ${JSON.stringify(target)};
      for (const el of document.querySelectorAll('[role="option"]')) {
        if (!el.offsetParent && el.getClientRects().length === 0) continue;
        const t = (el.innerText || el.textContent || '').trim();
        if (t.startsWith(WANT) && !t.includes('\\n')) return el.getAttribute('aria-selected') === 'true';
      }
      return 'leaf-gone';
    })()
  `)

  // The verification pass left the flyout open; make sure it is really shut so
  // the composer isn't left occluded for the subsequent sendPrompt.
  await wordShutPicker(client)

  if (verified !== true) {
    dlog(`[cdp-web word] wordSelectModel: verification failed (aria-selected=${verified})`)
    return false
  }
  dlog(`[cdp-web word] wordSelectModel: verified "${target}" selected`)
  return true
}
