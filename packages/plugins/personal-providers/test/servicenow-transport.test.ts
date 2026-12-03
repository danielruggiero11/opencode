import { afterEach, describe, expect, jest, test } from "bun:test"
import { createServiceNow } from "../src/servicenow/index"

const CAPABILITY = "cap1"
const success = () =>
  new Response(
    JSON.stringify({ result: { capabilities: { [CAPABILITY]: { status: "success", response: "done" } } } }),
    { status: 200 },
  )

// Never settles on its own; rejects only when its signal aborts, like a hung Controller.
const hang = (init?: RequestInit) =>
  new Promise<Response>((_, reject) => {
    init?.signal?.addEventListener("abort", () => reject(init.signal?.reason), { once: true })
  })

const model = (fetch: (url: unknown, init?: RequestInit) => Promise<Response>, requestTimeoutMs?: number) =>
  createServiceNow({
    instanceURL: "https://example.test",
    username: "u",
    password: "p",
    capabilityId: CAPABILITY,
    requestTimeoutMs,
    fetch,
  }).languageModel("claude")

const prompt = (abortSignal?: AbortSignal) => ({
  prompt: [{ role: "user" as const, content: [{ type: "text" as const, text: "hi" }] }],
  abortSignal,
})

describe("servicenow request timeout", () => {
  afterEach(() => {
    jest.useRealTimers()
  })

  test("a hung attempt is resent through the retry ladder", async () => {
    jest.useFakeTimers()
    const calls: number[] = []
    const fetch = (_url: unknown, init?: RequestInit) => {
      calls.push(calls.length)
      return calls.length === 1 ? hang(init) : Promise.resolve(success())
    }
    const result = model(fetch, 1_000).doGenerate(prompt())
    let settled = false
    result.then(
      () => (settled = true),
      () => (settled = true),
    )
    // Fake timers freeze every real-time wait, so flush microtasks and then step
    // timer by timer: the hang cutoff, then the timeout backoff.
    for (let step = 0; step < 20 && !settled; step++) {
      for (let i = 0; i < 50; i++) await Promise.resolve()
      jest.advanceTimersToNextTimer()
    }

    const generated = await result
    expect(calls.length).toBe(2)
    expect(generated.content).toEqual([{ type: "text", text: "done" }])
  })

  test("a user abort is not retried", async () => {
    const controller = new AbortController()
    const calls: number[] = []
    const fetch = (_url: unknown, init?: RequestInit) => {
      calls.push(calls.length)
      queueMicrotask(() => controller.abort(new Error("stopped")))
      return hang(init)
    }
    await expect(model(fetch).doGenerate(prompt(controller.signal))).rejects.toThrow("stopped")
    expect(calls.length).toBe(1)
  })
})
