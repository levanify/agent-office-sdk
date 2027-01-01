import { Effect } from 'effect'
import { afterEach, expect, it, vi } from 'vitest'
import { engineOfSlot, isolatedSockets } from './surroundings.ts'

afterEach(() => {
  vi.unstubAllEnvs()
})
it('V11 never leaves the isolated workers out because their setting is blank [cap:WORK-H1]', () => {
  for (const [said, sockets] of [
    [undefined, undefined],
    ['', 2],
    ['required', 2],
  ] as const) {
    vi.stubEnv('OFFICE_ISOLATED_WORKERS', said)
    expect(Effect.runSync(isolatedSockets)?.length).toBe(sockets)
  }
})
it('V01 reads the engine of a worker, and takes a blank one as not set [cap:WORK-H1]', () => {
  for (const [said, engine] of [
    [undefined, undefined],
    [' ', undefined],
    ['off', false],
    [' /engine.wasm ', '/engine.wasm'],
  ] as const) {
    vi.stubEnv('OFFICE_RUST_ENGINE', said)
    expect(Effect.runSync(engineOfSlot)).toBe(engine)
  }
})
