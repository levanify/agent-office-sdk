import { fileURLToPath } from 'node:url'
import { expect, it } from 'bun:test'
import { CannotStart } from './cannot-start.ts'
import { rustEngineAt } from './rust-engine.ts'

it('V01 calculates with the usual engine when no other engine is named', async () => {
  expect(await rustEngineAt(undefined)).toBeUndefined()
})
it.each(['./no-such-engine.wasm', './rust-engine.ts'])(
  'V01 does not start with an engine that cannot be used: %s',
  async (name) => {
    const path = fileURLToPath(new URL(name, import.meta.url))
    expect(await rustEngineAt(path).catch((error: unknown) => error)).toBeInstanceOf(CannotStart)
  },
)
