import { Effect } from 'effect'
import { fileURLToPath } from 'node:url'
import { expect, it } from 'bun:test'
import { CannotStart } from './cannot-start.ts'
import { rustEngineAt } from './rust-engine.ts'

const here = (name: string): URL => new URL(name, import.meta.url)
it('V01 calculates with the usual engine when it is chosen or the package has no other', async () => {
  expect(await Effect.runPromise(rustEngineAt(false))).toBeUndefined()
  expect(await Effect.runPromise(rustEngineAt(undefined, here('./no-such-engine.wasm')))).toBeUndefined()
})
it('V01 does not start with a broken engine in the package', async () => {
  await expect(Effect.runPromise(rustEngineAt(undefined, here('./rust-engine.ts')))).rejects.toBeInstanceOf(CannotStart)
})
it.each(['./no-such-engine.wasm', './rust-engine.ts'])(
  'V01 does not start with an engine that cannot be used: %s',
  async (name) => {
    const path = fileURLToPath(here(name))
    await expect(Effect.runPromise(rustEngineAt(path))).rejects.toBeInstanceOf(CannotStart)
  },
)
